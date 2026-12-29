# -*- coding: utf-8 -*-
"""
docx_edit.py —— docx 就地编辑工具（核稿意见落地用）

设计要点：
1. 按「段落文字片段」定位，不用易变的段落序号。
2. 所有写操作均保留原段落的字体、字号、首行缩进、行距等格式：
   - 替换/追加：把新文字写入该段落第一个 run，删除其余 run（保留首 run 的 rPr 与段落 pPr）；
   - 插入段落：deepcopy 参照段落，清空其中文字，从而继承其 pPr 与 rPr（含中文宋体/西文 Times New Roman 设定）。
3. 定位不到、或匹配数量不足时拒绝执行并报错，不做任何猜测性修改。
4. 仅依赖 python-docx。

用法：
  # 1) 导出段落结构（序号 / 样式 / 字号 / 首行缩进 / 字数 / 全文），用于摸清文档、确定插入点
  python docx_edit.py dump <file.docx> [-o dump.txt] [--limit 400]

  # 2) 按 JSON 指令就地编辑（默认先备份为 <file>.bak.docx）
  python docx_edit.py apply <file.docx> <ops.json> [--backup <备份路径>] [--dry-run]

ops.json 格式（数组，按顺序执行）：
[
  {"op": "replace",      "find": "旧文字片段",           "with": "新文字",        "n": 1},
  {"op": "append",       "find": "定位段落的文字片段",   "text": "追加到段末的文字", "n": 1},
  {"op": "insert_after", "find": "定位段落的文字片段",   "text": "新段落全文",     "n": 1},
  {"op": "delete",       "find": "待删除段落的文字片段", "n": 1}
]
n：匹配到多个段落时取第 n 个（默认 1）。可只给 find 的前若干字符，便于避开改稿后的文字差异。
"""
import copy
import io
import json
import os
import shutil
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# ---------- 基础操作 ----------

def set_para_text(par, text):
    """整体改写段落文字，保留第一个 run 的格式；无 run 时新建。"""
    runs = par.runs
    if not runs:
        par.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def insert_paragraph_after(par, text):
    """在 par 之后插入一个新段落，格式（pPr + rPr）继承自 par。"""
    newp = copy.deepcopy(par._p)
    rs = newp.findall(qn('w:r'))
    for r in rs[1:]:
        newp.remove(r)
    first = rs[0] if rs else None
    if first is not None:
        for t in first.findall(qn('w:t')):
            first.remove(t)
        t = OxmlElement('w:t')
        t.set(qn('xml:space'), 'preserve')
        t.text = text
        first.append(t)
    else:
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.set(qn('xml:space'), 'preserve')
        t.text = text
        r.append(t)
        newp.append(r)
    par._p.addnext(newp)


def locate(doc, find, n=1):
    """按文字片段定位第 n 个匹配段落，返回 (段落, 匹配总数)。"""
    hits = [p for p in doc.paragraphs if find in p.text]
    if not hits:
        raise SystemExit('定位失败：文档中找不到含 %r 的段落' % find)
    if len(hits) < n:
        raise SystemExit('定位失败：含 %r 的段落仅 %d 个，请求第 %d 个' % (find, len(hits), n))
    return hits[n - 1], len(hits)


# ---------- 子命令 ----------

def cmd_dump(args):
    path = args[0]
    out_path = None
    limit = 0
    if '-o' in args:
        out_path = args[args.index('-o') + 1]
    if '--limit' in args:
        limit = int(args[args.index('--limit') + 1])
    doc = Document(path)
    lines = ['段落总数：%d  表格数：%d' % (len(doc.paragraphs), len(doc.tables))]
    for i, p in enumerate(doc.paragraphs):
        pf = p.paragraph_format
        size = None
        font = None
        for r in p.runs:
            if r.font.size is not None and size is None:
                size = r.font.size.pt
            if r.font.name and font is None:
                font = r.font.name
        t = p.text
        shown = t if (limit <= 0 or len(t) <= limit) else t[:limit] + ' ……'
        lines.append('#%d | %s | %d字 | %spt | %s | 缩进%s\n    %s' % (
            i, p.style.name, len(t), size, font, pf.first_line_indent, shown))
    text = '\n'.join(lines)
    if out_path:
        io.open(out_path, 'w', encoding='utf-8').write(text)
        print('已写出 %s' % out_path)
    else:
        sys.stdout.write(text)


def cmd_apply(args):
    path = args[0]
    ops_path = args[1]
    backup = None
    dry = '--dry-run' in args
    if '--backup' in args:
        backup = args[args.index('--backup') + 1]
    elif not dry:
        root, ext = os.path.splitext(path)
        backup = root + '.bak' + ext

    ops = json.loads(io.open(ops_path, 'r', encoding='utf-8').read())
    if not dry and backup:
        shutil.copy2(path, backup)
        print('已备份 → %s' % backup)

    doc = Document(path)
    log = []
    for k, op in enumerate(ops, 1):
        kind = op.get('op')
        find = op.get('find', '')
        n = op.get('n', 1)
        # 先全部定位，再执行，避免前序插入影响后续定位
        par, total = locate(doc, find, n)
        if kind == 'replace':
            new = par.text.replace(find, op['with'])
            set_para_text(par, new)
            log.append('%2d replace     命中%d处取第%d | %s -> %s' % (k, total, n, find[:24], op['with'][:24]))
        elif kind == 'append':
            set_para_text(par, par.text + op['text'])
            log.append('%2d append      命中%d处取第%d | 追加%d字' % (k, total, n, len(op['text'])))
        elif kind == 'insert_after':
            insert_paragraph_after(par, op['text'])
            log.append('%2d insert_after 命中%d处取第%d | 新段%d字' % (k, total, n, len(op['text'])))
        elif kind == 'delete':
            par._p.getparent().remove(par._p)
            log.append('%2d delete      命中%d处取第%d' % (k, total, n))
        else:
            raise SystemExit('未知操作：%r' % kind)

    if not dry:
        doc.save(path)
    log.append('段落数：%d' % len(doc.paragraphs))
    log.append('已保存：%s' % path if not dry else '（dry-run，未保存）')
    print('\n'.join(log))


if __name__ == '__main__':
    argv = sys.argv[1:]
    if not argv:
        raise SystemExit(__doc__)
    if argv[0] == 'dump':
        cmd_dump(argv[1:])
    elif argv[0] == 'apply':
        cmd_apply(argv[1:])
    else:
        raise SystemExit(__doc__)
