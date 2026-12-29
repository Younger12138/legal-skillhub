#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
data_scan.py - 申请文件数值扫描脚本

对已转为 Markdown/纯文本的申请文件做机械数值统计，供核稿流程中
checking-standards.md 第3.5节E条（实验数据文本内一致性核查）判读使用。

仅依赖 Python 标准库。.docx 文件请先用 docx_to_text.py 转换为 .md。

扫描项：
  1. 字数检查：发明名称（一般≤25字，化学领域≤40字）、摘要（≤300字）
  2. 百分数求和：表格行内/列内求和是否=100%；段落内百分数求和（需人工判读）
  3. 数值分类计数与小数位数分布
  4. 尾数分布：非整数、非温度条件、非编号上下文、非年份的数据类数值末位0-9频次
  5. 重复值检测：实测类数值出现≥2次（非整数，或≥3位整数）
  6. 表格等差/等比/恒定值列检测（连续整数编号列自动跳过）

用法：
    python data_scan.py <input.md> [-o <报告.md>]

省略 -o 时输出到 stdout（Windows 下建议始终使用 -o 写文件，避免控制台编码问题）。

口径说明：本脚本只做机械统计，不判定数据真伪。设计值/理论值与实测值的区分、
样本量门槛（E-2要求n≥5）、星级判定，均按 checking-standards.md 第3.5节E条
由核稿流程完成，本报告仅为输入材料。
"""
import argparse
import re
import sys
from collections import Counter

# 数值主正则：不从长数字串中截断
NUM_RE = re.compile(r'(?<![\d.])(\d{1,6}(?:\.\d{1,8})?)(?!\d)')
# 百分数：数值后跟 wt%/vol%/at%/%
PCT_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(?:wt\.?\s*%|vol\.?\s*%|at\.?\s*%|%)', re.I)
# 编号上下文（中文前缀，数值紧随其后 → 视为编号而非数据）
REF_PREFIX_CN = re.compile(
    r'(?:实施例|对比例|表格|表|图|权利要求|权项|权|步骤|序号|方案|试样|样品|编号|第)\s*$')
# 编号上下文（英文前缀，区分词边界，避免误伤 parts/cores 等复数词后的数字）
REF_PREFIX_EN = re.compile(r'(?<![A-Za-z])(?:No\.?|S|T|D|GB)\s*$', re.I)
# 温度条件：数值后紧邻 ℃/°C/度 → 视为条件参数而非效果数据
TEMP_SUFFIX_RE = re.compile(r'^\s*(?:℃|°C|度)')


def classify_num(text, start, end):
    """按上下文给数值分类：ref编号 / temp温度 / year年份 / data数据。"""
    val = float(text[start:end])
    ctx_before = text[max(0, start - 12):start]
    ctx_after = text[end:end + 4]
    # 括号内的纯数字为附图标记（如 基体（10）），归编号类
    if ctx_before.endswith(('(', '（')) and re.match(r'^\s*[)）]', ctx_after):
        return 'ref'
    if REF_PREFIX_CN.search(ctx_before) or REF_PREFIX_EN.search(ctx_before):
        return 'ref'
    if TEMP_SUFFIX_RE.match(ctx_after):
        return 'temp'
    if '.' not in text[start:end] and 1900 <= val <= 2100:
        return 'year'
    return 'data'


def split_cells(line):
    """按未转义的 | 切分表格行，返回单元格列表。"""
    body = line.strip()
    if body.startswith('|'):
        body = body[1:]
    if body.endswith('|'):
        body = body[:-1]
    return [c.replace('\\|', '|').strip() for c in re.split(r'(?<!\\)\|', body)]


def is_sep_row(cells):
    """是否为 Markdown 表格分隔行（---）。"""
    filled = [c for c in cells if c != '']
    return bool(filled) and all(re.fullmatch(r':?-{2,}:?', c) for c in filled)


def parse_tables(lines):
    """解析 Markdown 表格。

    返回 (tables, table_lines)：
      tables     —— [(起始行号, rows)]，rows 为去除分隔行后的单元格列表
      table_lines — 全部表格行（含分隔行）的行号集合，供段落扫描时跳过
    """
    tables, cur = [], []
    for i, line in enumerate(lines):
        s = line.strip()
        if s.startswith('|') and s.endswith('|') and len(s) > 2:
            cur.append((i, s))
        else:
            if cur:
                tables.append(cur)
                cur = []
    if cur:
        tables.append(cur)
    result = []
    table_lines = set()
    for tbl in tables:
        rows = []
        for ln, s in tbl:
            table_lines.add(ln)
            cells = split_cells(s)
            if cells and not is_sep_row(cells):
                rows.append(cells)
        if rows:
            result.append((tbl[0][0], rows))
    return result, table_lines


def cell_pcts(cell):
    """提取单元格内全部百分数值。"""
    return [float(m.group(1)) for m in PCT_RE.finditer(cell)]


def cell_nums_excl_pct(cell):
    """提取单元格内除百分数之外的裸数值（供表头标注%的列使用）。"""
    pct_spans_local = [(m.start(1), m.end(1)) for m in PCT_RE.finditer(cell)]
    out = []
    for m in NUM_RE.finditer(cell):
        if any(m.start(1) >= s and m.end(1) <= e for s, e in pct_spans_local):
            continue
        out.append(float(m.group(1)))
    return out


def scan(text):
    lines = text.split('\n')
    report = []

    # ---------- 1. 字数检查 ----------
    title, abstract = extract_title_abstract(lines)
    report.append('## 一、字数检查')
    report.append('')
    report.append('| 检查项 | 内容 | 字符数（去空白） | 限值 | 判定 |')
    report.append('|---|---|---|---|---|')
    if title:
        n = len(re.sub(r'\s', '', title))
        judge = '符合' if n <= 25 else ('化学领域符合' if n <= 40 else '超限')
        report.append('| 发明名称 | %s | %d | 一般≤25；化学领域≤40 | %s |' % (title[:40], n, judge))
    else:
        report.append('| 发明名称 | （未识别） | — | 一般≤25；化学领域≤40 | 请人工检查 |')
    if abstract:
        n = len(re.sub(r'\s', '', abstract))
        judge = '符合' if n <= 300 else '超限'
        report.append('| 摘要 | %s… | %d | ≤300 | %s |' % (abstract[:30], n, judge))
    else:
        report.append('| 摘要 | （未识别） | — | ≤300 | 请人工检查 |')
    report.append('')

    # ---------- 2. 百分数求和 ----------
    report.append('## 二、百分数求和')
    report.append('')
    report.append('| 位置 | 百分数序列 | 总和 | 提示 |')
    report.append('|---|---|---|---|')
    found_pct = False
    tables, table_line_set = parse_tables(lines)
    for tno, (_, rows) in enumerate(tables, 1):
        # 行内求和（表头行一般不含百分数，全部行参与）
        for r in rows:
            pcts = []
            for cell in r:
                pcts.extend(cell_pcts(cell))
            if len(pcts) >= 2:
                s = sum(pcts)
                tip = '≈100' if abs(s - 100) <= 0.5 else ('⚠ 偏离100' if len(pcts) >= 3 else '需人工判读')
                report.append('| 表%d 行[%s] | %s | %s | %s |' % (
                    tno, '/'.join(r)[:20], ', '.join('%g' % p for p in pcts), '%g' % s, tip))
                found_pct = True
        # 列内求和（≥3个百分数的列；表头标注%的列，裸数值也按百分数计）
        width = max(len(r) for r in rows)
        for c in range(width):
            header = rows[0][c] if c < len(rows[0]) else ''
            header_is_pct = '%' in header
            pcts = []
            for r in rows:
                if c < len(r):
                    pcts.extend(cell_pcts(r[c]))
                    if header_is_pct:
                        pcts.extend(cell_nums_excl_pct(r[c]))
            if len(pcts) >= 3:
                s = sum(pcts)
                tip = '≈100' if abs(s - 100) <= 0.5 else '⚠ 偏离100'
                report.append('| 表%d 列「%s」 | %s | %s | %s |' % (
                    tno, header[:15], ', '.join('%g' % p for p in pcts), '%g' % s, tip))
                found_pct = True
    # 段落内求和（非表格行，限50~150区间以过滤叙述性百分比）
    for i, line in enumerate(lines):
        if i in table_line_set or not line.strip():
            continue
        pcts = [float(m.group(1)) for m in PCT_RE.finditer(line)]
        if len(pcts) >= 2 and 50 <= sum(pcts) <= 150:
            report.append('| 第%d行段落 | %s | %s | 需人工判读（可能为配方/占比列举） |' % (
                i + 1, ', '.join('%g' % p for p in pcts), '%g' % sum(pcts)))
            found_pct = True
    if not found_pct:
        report.append('| — | — | — | 未发现需检查的百分数组 |')
    report.append('')

    # ---------- 3. 数值分类计数与位数分布 ----------
    pct_spans = set()
    for m in PCT_RE.finditer(text):
        pct_spans.add((m.start(1), m.end(1)))
    nums = []  # (kind, has_dot, has_pct, raw_str)
    for m in NUM_RE.finditer(text):
        start, end = m.start(1), m.end(1)
        raw = m.group(1)
        kind = classify_num(text, start, end)
        nums.append((kind, '.' in raw, (start, end) in pct_spans, raw))
    data_nums = [n for n in nums if n[0] == 'data']
    n_pct = sum(1 for n in data_nums if n[2])

    report.append('## 三、数值分类计数与位数分布')
    report.append('')
    report.append('全文提取数值共 %d 个：数据类 %d（其中百分数 %d）、编号类 %d、温度条件类 %d、年份类 %d。' % (
        len(nums), len(data_nums), n_pct,
        sum(1 for n in nums if n[0] == 'ref'),
        sum(1 for n in nums if n[0] == 'temp'),
        sum(1 for n in nums if n[0] == 'year')))
    report.append('')
    report.append('数据类数值的小数位数分布（按原始书写位数）：')
    report.append('')
    report.append('| 小数位数 | 个数 | 占比 |')
    report.append('|---|---|---|')
    dec_counter = Counter(len(n[3].split('.')[1]) if n[1] else 0 for n in data_nums)
    total = len(data_nums) if data_nums else 1
    for k in sorted(dec_counter):
        report.append('| %d 位 | %d | %.1f%% |' % (k, dec_counter[k], 100.0 * dec_counter[k] / total))
    report.append('')

    # ---------- 4. 尾数分布 ----------
    tail_nums = [n for n in data_nums if n[1]]  # 仅非整数
    report.append('## 四、尾数分布（供3.5节E-2初筛）')
    report.append('')
    report.append('统计口径：非整数、非温度条件、非编号上下文、非年份的数据类数值，共 %d 个。' % len(tail_nums))
    report.append('')
    if 0 < len(tail_nums) < 20:
        report.append('⚠ 样本量不足20个，按E-2纪律第2条仅做记录、不做分布判定。')
        report.append('')
    report.append('| 末位数字 | 频次 | 占比 |')
    report.append('|---|---|---|')
    tail_counter = Counter(int(n[3][-1]) for n in tail_nums)
    for d in range(10):
        c = tail_counter.get(d, 0)
        report.append('| %d | %d | %.1f%% |' % (d, c, 100.0 * c / max(len(tail_nums), 1)))
    if tail_nums:
        p05 = sum(tail_counter.get(d, 0) for d in (0, 5))
        ratio = 100.0 * p05 / len(tail_nums)
        if ratio >= 40:
            note = '⚠ 末位0/5占比%.1f%%，超出随机预期（约20%%），存在整数化痕迹倾向，按E-2判读' % ratio
        else:
            note = '末位0/5占比%.1f%%' % ratio
        report.append('')
        report.append('%s。' % note)
    report.append('')

    # ---------- 5. 重复值 ----------
    report.append('## 五、重复值检测')
    report.append('')
    report.append('口径：数据类数值，非整数或≥3位整数；出现≥2次即列出（上限20条）。')
    report.append('')
    val_counter = Counter(float(n[3]) for n in data_nums if n[1] or abs(float(n[3])) >= 100)
    reps = [(v, c) for v, c in val_counter.most_common() if c >= 2][:20]
    if reps:
        report.append('| 数值 | 出现次数 |')
        report.append('|---|---|')
        for v, c in reps:
            report.append('| %g | %d |' % (v, c))
        report.append('')
        report.append('提示：不同实施例/不同测试条件下同一数值反复出现，按E-1「重复值异常」判读。')
    else:
        report.append('未发现重复出现的实测类数值。')
    report.append('')

    # ---------- 6. 表格等差/等比/恒定值列 ----------
    report.append('## 六、表格等差/等比列检测')
    report.append('')
    found_arith = False
    for tno, (_, rows) in enumerate(tables, 1):
        body = rows[1:]  # 跳过表头行
        width = max(len(r) for r in rows)
        for c in range(width):
            col = []
            ok = True
            for r in body:
                cell = r[c] if c < len(r) else ''
                if cell == '':
                    continue
                if re.fullmatch(r'-?\d+(?:\.\d+)?', cell):
                    col.append(float(cell))
                else:
                    ok = False
                    break
            if not ok or len(col) < 4:
                continue
            # 连续整数列视为编号列（实施例1/2/3…），跳过
            if all(v == int(v) for v in col) and all(col[k + 1] - col[k] == 1 for k in range(len(col) - 1)):
                continue
            diffs = [round(col[k + 1] - col[k], 6) for k in range(len(col) - 1)]
            header = rows[0][c] if c < len(rows[0]) else ('列%d' % (c + 1))
            seq = ', '.join('%g' % v for v in col)
            if len(set(diffs)) == 1 and diffs[0] == 0:
                report.append('- 表%d 列「%s」：全部为 %g（⚠ 恒定值，按E-1「重复值异常」判读）' % (tno, header[:15], col[0]))
                found_arith = True
            elif len(set(diffs)) == 1:
                report.append('- 表%d 列「%s」：序列 %s，恒定差值 %g（⚠ 等差递进，按E-2「差值规律性」判读）' % (
                    tno, header[:15], seq, diffs[0]))
                found_arith = True
            else:
                ratios = [round(col[k + 1] / col[k], 6) for k in range(len(col) - 1) if col[k] != 0]
                if len(ratios) == len(col) - 1 and len(set(ratios)) == 1 and ratios[0] != 1:
                    report.append('- 表%d 列「%s」：序列 %s，恒定倍数 %g（⚠ 等比递进，按E-2「差值规律性」判读）' % (
                        tno, header[:15], seq, ratios[0]))
                    found_arith = True
    if not found_arith:
        report.append('未发现等差/等比/恒定值列。')
    report.append('')

    report.append('---')
    report.append('口径说明：本报告为机械统计结果，不构成数据真伪结论。百分数求和的「需人工判读」项、'
                  '尾数分布、重复值、等差/等比列的星级判定与措辞，均按 checking-standards.md 第3.5节E条执行；'
                  '设计值/理论值与实测值的区分须由核稿流程人工完成。')
    return '\n'.join(report)


def extract_title_abstract(lines):
    """提取发明名称与摘要文本。"""
    title = None
    abstract = None
    # 发明名称：标签行 > 首个 # 标题 > 首个非空行
    for line in lines:
        m = re.match(r'^(?:发明名称|专利名称|名称)\s*[:：]\s*(.+)$', line.strip())
        if m:
            title = m.group(1).strip()
            break
    if not title:
        for line in lines:
            if line.startswith('#'):
                title = line.lstrip('#').strip()
                break
    if not title:
        for line in lines:
            s = line.strip()
            if s:
                title = s
                break
    # 摘要：标题式（# 摘要 / 摘要）后的正文段（跳过标题后空行）；或「摘要：」冒号式
    for i, line in enumerate(lines):
        s = line.strip()
        if re.fullmatch(r'#{0,4}\s*(?:说明书)?摘要\s*', s):
            buf = []
            j = i + 1
            while j < len(lines) and not lines[j].strip():
                j += 1
            while j < len(lines):
                s2 = lines[j].strip()
                if not s2 or s2.startswith('#'):
                    break
                buf.append(s2)
                j += 1
            abstract = ' '.join(buf)
            break
        m = re.match(r'^摘要\s*[:：]\s*(.+)$', s)
        if m:
            abstract = m.group(1).strip()
            break
    return title, abstract


def main():
    ap = argparse.ArgumentParser(description='申请文件数值扫描脚本（供核稿3.5节E条判读）')
    ap.add_argument('input', help='输入 .md/.txt 文件路径（.docx 请先用 docx_to_text.py 转换）')
    ap.add_argument('-o', '--output', help='输出报告 .md 文件路径（省略则打印到 stdout）')
    args = ap.parse_args()

    if args.input.lower().endswith('.docx'):
        print('错误：请先用 docx_to_text.py 将 .docx 转换为 .md 后再扫描。')
        sys.exit(1)

    with open(args.input, 'r', encoding='utf-8') as f:
        text = f.read()

    report = scan(text)
    out = '# 数值扫描报告\n\n输入文件：%s\n\n' % args.input + report + '\n'
    if args.output:
        with open(args.output, 'w', encoding='utf-8') as f:
            f.write(out)
        print('已写出: %s' % args.output)
    else:
        sys.stdout.write(out)


if __name__ == '__main__':
    main()
