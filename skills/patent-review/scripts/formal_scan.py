#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
formal_scan.py - 申请文件形式与结构机械扫描

把「编号、引用关系、禁止用语、摘要字数、附图标记双向一致性、章节完整性、
术语候选、全角/标点」等纯机械项从人眼里挪走，作为三阶段核稿的前置输入。
实质判断（必要技术特征、因果关系、充分公开、概括支持度）仍由核稿流程完成。

只读输入、不联网、不依赖第三方库。.docx 按「接受修订后正文」口径读取
（仅取 w:t，忽略 w:delText；与 checking-standards.md 的正文口径一致）。

依据版本：《专利法实施细则（2023年修订，2024-01-20施行）》
  第20条 说明书五部分与按序撰写、禁止引用语与宣传语
  第21条 附图编号、图文双向一致、标记一致
  第22条 权项编号与科技术语一致、除绝对必要外不得引用说明书/附图
  第23条 独权与从权定义
  第25条 从权引用部分含编号及主题名称、只能引用在前权项、多项从属不得作为
         另一项多项从属的基础
  《专利审查指南》第二部分第二章2.4：摘要文字部分（含标点）不超过300字

用法：
    python formal_scan.py <申请文件.docx/.md/.txt> [-o <报告.md>]
"""
import argparse
import html
import re
import sys
import zipfile
from pathlib import Path

SECTION_HEADS = [
    "发明名称", "发明创造名称", "技术领域", "背景技术", "发明内容", "实用新型内容",
    "附图说明", "具体实施方式", "实施例", "具体实施例", "说明书摘要", "摘要",
    "权利要求书", "权利要求", "说明书", "摘要附图", "说明书附图",
]
SPEC_ORDER = ["技术领域", "背景技术", "发明内容", "附图说明", "具体实施方式"]
ALIAS = {"实用新型内容": "发明内容"}
CLAIM_HEAD_NAMES = ["权利要求书", "权利要求"]

PROMO_WORDS = [
    "市场前景", "经济效益", "革命性", "填补空白", "国内首创", "独一无二",
    "值得推广", "深受欢迎", "重磅", "领先水平", "国际领先", "效果极佳",
]
FUZZY_WORDS = [
    "大约", "约为", "左右", "近似", "少量", "适量", "大量", "许多", "若干",
    "必要时", "适当", "合适", "较佳", "优选", "最好", "最佳", "最优", "等等",
    "类似", "之类", "较厚", "较薄", "足够", "充分", "尽量", "必须",
]
TYPO_MAP = {
    "权力要求": "权利要求", "实用新形": "实用新型", "技木": "技术",
    "所书": "所述", "本专利申清": "本专利申请",
}
NOUN_TAIL = (
    "齿轮|部件|组件|元件|单元|机构|装置|模块|系统|壳体|基板|基片|衬底|支架|电机|"
    "传感器|控制器|处理器|存储器|电路|接口|阀门|弹簧|螺栓|法兰|"
    "部|件|板|体|层|管|杆|轴|孔|槽|面|环|套|筒|块|臂|爪|口|线|圈|盘|轮|柱|条|带|"
    "腔|室|座|架|壳|盖|膜|齿|镜|片|销|键|凸起|凹槽|翻边"
)
CLASS_TAILS = [
    "单元", "机构", "装置", "模块", "组件", "元件", "系统", "部件", "齿轮", "支架",
    "部", "件", "板", "体", "层", "管", "杆", "轴", "孔", "槽", "座", "架", "壳",
    "盖", "膜", "片", "环", "套", "筒", "块",
]
STOPWORDS = {
    "权利要求", "说明书", "技术领域", "背景技术", "发明内容", "实用新型内容",
    "附图说明", "具体实施方式", "有益效果", "现有技术", "技术人员", "技术方案",
    "技术问题", "技术特征", "发明创造", "所属领域", "本申请", "本发明", "实用新型",
    "摘要", "实施例", "权利要求书", "一种", "该方法", "该装置", "工作原理", "上述",
    "以下", "如下", "所述", "其中", "进一步", "第一", "第二", "第三", "步骤",
}
PREFIX_CUT = re.compile(
    r".*?(?:间隔设置有多个|间隔设置有|设置于|设置有|设有|设置|包括|包含|具有|位于|安装|连接|"
    r"所述|该|和|与|及|或|且|并|在|沿|向|对|为|是|使|让|当|将|把|被|由|从|到|述|的)"
)
CLAIM_START = re.compile(r"^\s*(\d{1,3})\s*[.、．)）]\s*(.*)$")
CN_CLAIM_START = re.compile(r"^\s*([一二三四五六七八九十]+)\s*[、.．)）]\s*\S")
METHOD_TOPIC_WORDS = ("方法", "工艺", "流程", "用途", "使用方法", "制造方法")


def esc(s):
    return str(s).replace("|", "\\|").replace("\n", " ").strip()


class Report:
    def __init__(self):
        self.buf = []
        self.count = {"硬伤": 0, "疑点": 0, "提示": 0}

    def h(self, title):
        self.buf.append("## " + title)
        self.buf.append("")

    def w(self, line=""):
        self.buf.append(line)

    def add(self, level, where, msg):
        self.count[level] += 1
        self.w(f"- **{level}**｜{where}｜{msg}")

    def table(self, headers, rows):
        if self.buf and self.buf[-1].strip():
            self.buf.append("")
        self.buf.append("| " + " | ".join(esc(h) for h in headers) + " |")
        self.buf.append("|" + "---|" * len(headers))
        for r in rows:
            self.buf.append("| " + " | ".join(esc(c) for c in r) + " |")
        self.buf.append("")

    def text(self):
        return "\n".join(self.buf).rstrip() + "\n"


def read_input(path):
    if path.suffix.lower() == ".docx":
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="replace")
        paras = []
        for pm in re.finditer(r"<w:p[ >].*?</w:p>", xml, re.S):
            p = pm.group(0)
            # 只取 w:t（接受修订后正文），跳过 w:delText
            line = "".join(html.unescape(t) for t in re.findall(r"<w:t(?: [^>]*)?>(.*?)</w:t>", p, re.S))
            line = line.strip()
            if not line:
                continue
            style = re.search(r'<w:pStyle w:val="([^"]+)"', p)
            if style and (style.group(1).lower().startswith("heading")
                          or style.group(1).startswith("标题")):
                line = "## " + line
            paras.append(line)
        return "\n".join(paras)
    if path.suffix.lower() == ".doc":
        return None
    return path.read_text(encoding="utf-8", errors="replace")


def norm_title(line):
    s = line.strip()
    s = re.sub(r"^#{1,6}\s*", "", s)
    s = re.sub(r"^[（(【\[]?\s*[一二三四五六七八九十\d]{1,3}\s*[、.．)）】\]]\s*", "", s)
    return s.strip(" 　:：*`")


def find_sections(text):
    lines = text.splitlines()
    found = {}
    for i, l in enumerate(lines):
        t = norm_title(l)
        if t in SECTION_HEADS and t not in found:
            found[t] = [i, i]
    for k in found:
        st = found[k][0]
        end = len(lines)
        for j in range(st + 1, len(lines)):
            t = norm_title(lines[j])
            if t in SECTION_HEADS and t != k:
                end = j
                break
        found[k][1] = end
    return found


def section_text(text, secs, names):
    lines = text.splitlines()
    for n in names:
        if n in secs:
            s, e = secs[n]
            return "\n".join(lines[s + 1:e])
    return ""


def split_claims(block):
    claims, cur = [], None
    for line in block.splitlines():
        if not line.strip():
            continue
        m = CLAIM_START.match(line)
        if m:
            if cur:
                claims.append(cur)
            cur = {"no": int(m.group(1)), "parts": [m.group(2).strip()]}
            continue
        if CN_CLAIM_START.match(line):
            if cur:
                claims.append(cur)
            cur = {"no": -1, "cn_num": True,
                   "parts": [re.sub(r"^\s*[一二三四五六七八九十]+\s*[、.．)）]\s*", "", line)]}
            continue
        if cur is not None:
            cur["parts"].append(line.strip())
    if cur:
        claims.append(cur)
    for c in claims:
        c["text"] = re.sub(r"\s+", " ", " ".join(c["parts"])).strip()
    return claims


def parse_ref_specs(text):
    specs = []
    for m in re.finditer(r"权利要求", text):
        tail = text[m.end(): m.end() + 30]
        stop = re.search(r"(所述|所记载|中任|任[一意]项|中所述|之一|[，,。；;:：])", tail)
        specs.append((tail[: stop.start()] if stop else tail).strip())
    return specs


def spec_numbers(spec):
    nums = set()
    for m in re.finditer(r"(\d{1,3})(?:\s*[-~～－—至到]\s*(\d{1,3}))?", spec):
        a = int(m.group(1))
        b = int(m.group(2)) if m.group(2) else a
        if b < a or b - a > 30:
            b = a
        nums.update(range(a, b + 1))
    return sorted(nums)


def dep_topic(text):
    m = re.search(
        r"权利要求[^，,。；;]{0,24}?(?:中任[一意]项|任[一意]项|中所述|之一)?\s*所(?:述|记载)的?\s*([^，,。；;：:]{1,24})",
        text)
    if m:
        t = re.sub(r"^(装置|方法|系统|产品|结构|组件)\s*$", "", m.group(1).strip())
        return t or None
    return None


def sole_topic(text):
    head = re.split(r"[，,。；;]|包括|包含|其特征", text, maxsplit=1)[0]
    head = re.sub(r"^(一种|一类|一款|一项)\s*", "", head.strip())
    head = re.sub(r"[（(].*?[）)]", "", head).strip()
    return head or None


def said_nouns(text):
    """抽「所述 X」中的部件名 X；X 中不得夹动词、方位词、助词。"""
    pat = re.compile(
        r"所述(?!的)([\u4e00-\u9fa5A-Za-z0-9]{1,12}?)"
        r"(?=[，,。；;、：:（）()\s]|的|为|是|和|与|及|以及|包括|$)")
    bad = re.compile(r"[时处中内外上下前后侧以而并且使让能可对向沿靠近远离避让越过进入退回推动带动驱动]")
    out = []
    for m in pat.finditer(text):
        n = m.group(1)
        if len(n) >= 2 and re.search("(?:" + NOUN_TAIL + ")$", n) and not bad.search(n):
            out.append(n)
    return out


def clean_noun(name):
    """剥离动词/引导词前缀，保留完整部件名；「电动驱动机构」不再被切成「机构」。"""
    s = name.strip()
    s = PREFIX_CUT.split(s)[-1].strip("的")
    if 2 <= len(s) <= 10 and re.search("(?:" + NOUN_TAIL + ")$", s):
        return s
    return ""


def class_stem(word):
    for t in sorted(CLASS_TAILS, key=len, reverse=True):
        if word.endswith(t) and len(word) > len(t) + 1:
            return word[: -len(t)]
    return None


def edit_distance_1(a, b):
    if abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(1 for x, y in zip(a, b) if x != y) == 1
    if len(a) > len(b):
        a, b = b, a
    i = j = diff = 0
    while i < len(a) and j < len(b):
        if a[i] != b[j]:
            diff += 1
            if diff > 1:
                return False
            j += 1
        else:
            i += 1
            j += 1
    return True


def run(path):
    R = Report()
    raw = read_input(path)
    if raw is None:
        return "[提示] 老式 .doc 为二进制格式，请先另存为 .docx 后重跑。\n"
    lines = raw.splitlines()
    secs = find_sections(raw)
    claims_txt = section_text(raw, secs, CLAIM_HEAD_NAMES)
    claims_scope = "已定位「权利要求书」章节"
    if not claims_txt.strip():
        claims_txt = raw
        claims_scope = "未定位「权利要求书」标题，已把整篇当权项区解析"
    # 说明书正文：从「说明书」标题（或技术领域/背景技术）起，到附图/摘要区止
    spec_start = None
    for nm in ("说明书", "技术领域", "背景技术"):
        if nm in secs:
            spec_start = secs[nm][0]
            break
    spec_end = len(lines)
    for nm in ("说明书附图", "摘要附图", "说明书摘要", "摘要", "权利要求书"):
        if nm in secs and secs[nm][0] > (spec_start if spec_start is not None else -1):
            spec_end = min(spec_end, secs[nm][0])
    spec_txt = "\n".join(lines[spec_start:spec_end]) if spec_start is not None else ""
    abs_txt = section_text(raw, secs, ["说明书摘要", "摘要"])
    if not abs_txt:
        m = re.search(r"(?:说明书)?摘要\s*[:：]?\s*\n+(.{20,1200}?)(?:\n#{1,6}\s|\n\s*权利要求书|\Z)", raw, re.S)
        abs_txt = m.group(1) if m else ""

    claims = split_claims(claims_txt)
    prev = 0
    for c in claims:
        if c.get("cn_num"):
            prev += 1
            c["no"] = prev
        else:
            prev = max(prev, c["no"])
    idx = {c["no"]: c for c in claims if c["no"] > 0}

    # ---------- 1 权项编号
    R.h("1. 权项编号（细则第22条第2款）")
    R.w(f"> {claims_scope}；解析权项 {len(claims)} 项。")
    cn_bad = [c for c in claims if c.get("cn_num")]
    nums = [c["no"] for c in claims if c["no"] > 0]
    if cn_bad:
        R.add("硬伤", "权利要求书", "存在中文数字编号的权项，应当用阿拉伯数字顺序编号。")
    if nums and nums[0] != 1:
        R.add("疑点", f"权{nums[0]}", f"权项从第 {nums[0]} 项开始，通常应从 1 开始。")
    dup = sorted({n for n in nums if nums.count(n) > 1})
    if dup:
        R.add("硬伤", "权" + "、".join(map(str, dup)), "权项编号重复。")
    missing = [n for n in range(1, max(nums) + 1) if n not in nums] if nums else []
    if missing:
        R.add("硬伤", "权" + "、".join(map(str, missing)), "权项编号跳号（缺号）。")
    if not (cn_bad or dup or missing or (nums and nums[0] != 1)):
        R.w("- 编号连续、从 1 开始、均为阿拉伯数字。")

    # ---------- 2 引用关系
    R.h("2. 引用关系（细则第25条）")
    info = {}
    for c in claims:
        specs = parse_ref_specs(c["text"])
        refs = spec_numbers(" ".join(specs))
        multi = len(refs) > 1 or any("任" in sp for sp in specs)
        info[c["no"]] = {"refs": refs, "multi": multi, "specs": specs}
    for c in claims:
        no = c["no"]
        if no <= 0:
            continue
        d = info[no]
        refs = d["refs"]
        if not refs:
            continue
        tag = f"权{no}"
        miss = [r for r in refs if r not in idx]
        if miss:
            R.add("硬伤", tag, f"引用的权项不存在：{'、'.join(map(str, miss))}。")
        later = [r for r in refs if r >= no]
        if later:
            R.add("硬伤", tag, f"引用了在后或自身权项：{'、'.join(map(str, later))}（只能引用在前权项）。")
        sp = " ".join(d["specs"])
        if d["multi"] and not re.search(r"任[一意]项|任一|其中一项", sp) and ("和" in sp or "及" in sp or "、" in sp):
            R.add("硬伤", tag, "多项从属未以择一方式引用（出现「和/及/、」连接），应改为「或」或「中任一项」。")
        # 细则第25条第2款：多项从属不得作为「另一项多项从属」的基础
        if d["multi"]:
            for r in refs:
                if r in info and info[r]["multi"] and r < no:
                    R.add("硬伤", tag, f"以多项从属权项（第 {r} 项）为引用基础，本项亦为多项从属，违反细则第25条第2款。")
        if not dep_topic(c["text"]):
            R.add("疑点", tag, "引用部分疑似缺主题名称（细则第25条第1款要求写明编号及其主题名称）。")
        stripped = re.sub(
            r"^.*?权利要求[^，,。；;]{0,24}?(?:中任[一意]项|任[一意]项|中所述|之一)?\s*所(?:述|记载)(?:的)?[^，,。；;]{0,24}[，,。；;]",
            "", c["text"], count=1)
        if len(stripped.strip()) < 8:
            R.add("疑点", tag, "剥掉引用部分后几乎无实质限定内容（细则第23条第3款）。")
    sole = {c["no"]: sole_topic(c["text"]) for c in claims if c["no"] > 0 and not info[c["no"]]["refs"]}
    if not sole and claims:
        R.add("硬伤", "权利要求书", "未解析到独立权利要求。")
    if sole and nums:
        earliest_dep = min([n for n in nums if n not in sole], default=None)
        if earliest_dep is not None and min(sole) > earliest_dep:
            R.add("硬伤", f"权{min(sole)}", f"独立权利要求排在了从属权利要求（第 {earliest_dep} 项）之后（细则第24条第3款）。")
    if "实用新型" in raw[:400]:
        for no, tp in sorted(sole.items()):
            if tp and any(w in tp for w in METHOD_TOPIC_WORDS):
                R.add("硬伤", f"权{no}", f"主题名称「{tp}」为方法/用途类主题，实用新型只保护产品形状、构造或其结合（专利法第2条第3款）。")
        if "附图说明" not in secs and "说明书附图" not in secs:
            R.add("硬伤", "全文", "实用新型必须有附图（细则第20条末款）。")

    # ---------- 3 禁止性用语与模糊用语
    R.h("3. 禁止性用语与模糊用语（细则第20、22条；专利法第26条第4款）")
    for c in claims:
        tag = f"权{c['no']}"
        t = c["text"]
        if re.search(r"如说明书[^。；]{0,20}所述", t) or re.search(r"如图\s*\d*\s*所示", t) or re.search(r"见(?:说明书|附图)", t):
            R.add("硬伤", tag, "权项引用了说明书或附图（细则第22条第3款：除绝对必要外不得使用）。")
    bad_ref = re.findall(r"如权利要求[^。；]{0,30}所述", spec_txt)
    if bad_ref:
        R.add("硬伤", "说明书", f"出现「如权利要求……所述」引用语 {len(bad_ref)} 处（细则第20条第3款）：{'；'.join(s.strip() for s in bad_ref[:5])}")
    promo = [w for w in PROMO_WORDS if w in spec_txt or w in abs_txt or any(w in c["text"] for c in claims)]
    if promo:
        R.add("疑点", "全文", f"出现商业性宣传用语：{'、'.join(promo)}（细则第20条第3款、第26条禁止）。")
    fz_rows = []
    for c in claims:
        for w in FUZZY_WORDS:
            if w in c["text"]:
                fz_rows.append([f"权{c['no']}", w, "独立" if not info[c["no"]]["refs"] else "从属"])
    if fz_rows:
        R.w(f"- **提示**｜全文｜命中模糊/不确定用语 {len(fz_rows)} 处，独权中优先处理（不必然违规，逐条判断）：")
        R.table(["权项", "用语", "类型"], sorted(fz_rows, key=lambda x: (x[2] != "独立", int(x[0][1:]) if x[0][1:].isdigit() else 999)))

    # ---------- 4 前向引用候选
    R.h("4. 「所述X」前向引用候选（自动判定，允许人工推翻）")
    chain_text = {}
    for c in claims:
        no = c["no"]
        if no <= 0:
            continue
        seen, stack, guard = [], [no], 0
        while stack and guard < 50:
            guard += 1
            k = stack.pop()
            if k in seen or k not in idx:
                continue
            seen.append(k)
            stack.extend(info[k]["refs"])
        chain_text[no] = " ".join(idx[k]["text"] for k in seen)
    fwd = []
    for c in claims:
        no = c["no"]
        if no <= 0:
            continue
        body = chain_text[no]
        for n in sorted(set(said_nouns(c["text"]))):
            if body.count(n) <= len(re.findall(r"所述\s*" + re.escape(n), body)):
                fwd.append([f"权{no}", "从属" if info[no]["refs"] else "独立", n])
    if fwd:
        R.w(f"- **疑点**｜全文｜「所述 X」中的 X 在该权项及其引用链上均未以非「所述」形式出现，共 {len(fwd)} 处：")
        R.table(["权项", "类型", "疑似未定义的特征"], fwd)
    else:
        R.w("- 未发现明显前向引用候选。")

    # ---------- 5 说明书结构与摘要
    R.h("5. 说明书结构与摘要（细则第20、26条；审查指南第二部分第二章2.4）")
    canon_present = {ALIAS.get(k, k) for k in secs}
    present, missing, seen = [], [], set()
    for name in SPEC_ORDER:
        canon = ALIAS.get(name, name)
        if canon in seen:
            continue
        seen.add(canon)
        (present if canon in canon_present else missing).append(canon)
    if missing:
        R.add("硬伤", "说明书", f"缺少章节：{'、'.join(missing)}（细则第20条要求五部分齐全并按序撰写）。")
    else:
        idxpos = {}
        for k in secs:
            canon = ALIAS.get(k, k)
            if canon in SPEC_ORDER and canon not in idxpos:
                idxpos[canon] = secs[k][0]
        order = [k for k, _ in sorted(idxpos.items(), key=lambda x: x[1])]
        if order != SPEC_ORDER:
            R.add("疑点", "说明书", f"章节顺序为 {' → '.join(order)}，与细则第20条顺序不一致。")
    if "发明名称" in secs:
        l0, e = secs["发明名称"]
        nm = "\n".join(lines[l0 + 1:e]).strip().splitlines()
        nm = nm[0].strip() if nm else ""
        nchar = len(re.sub(r"\s", "", nm))
        if nchar > 25:
            R.add("提示", "发明名称", f"名称 {nchar} 字，一般不超过 25 字。")
    if abs_txt.strip():
        n = len(re.sub(r"\s+", "", abs_txt))
        if n > 300:
            R.add("硬伤", "摘要", f"文字部分（含标点）{n} 字，超出 300 字上限 {n - 300} 字。")
        elif n < 50:
            R.add("提示", "摘要", f"文字部分仅 {n} 字，偏短。")
        if re.search(r"\d{1,3}", abs_txt) and not re.search(r"[（(]\s*\d{1,3}\s*[）)]", abs_txt):
            R.add("提示", "摘要", "出现数字但未见加括号的附图标记，摘要中标记应加括号。")
        R.w(f"- 摘要文字部分（含标点）：{n} 字；须另核「摘要与权1技术方案一致」及「是否已指定摘要附图」。")
    else:
        R.add("疑点", "摘要", "未定位到摘要文本。")

    # ---------- 6 附图标记与图号互指
    R.h("6. 附图标记与图号互指（细则第21条）")
    pair_re = re.compile(r"([\u4e00-\u9fa5A-Za-z]{1,14})\s*[（(]\s*(\d{1,4})\s*[）)]")
    zones = {"权利要求书": claims_txt, "说明书": spec_txt, "摘要": abs_txt}
    mapping = {}
    for zt in zones.values():
        if not zt:
            continue
        for m in pair_re.finditer(zt):
            nm = clean_noun(m.group(1))
            if nm:
                mapping.setdefault(m.group(2), set()).add(nm)
    # 名称集合只取括号形式「名称（标记）」，避免无括号长串粘连造成误报；
    # 无括号形式仅用于统计已确认名称的出现次数（见下 num_pos）。
    num_pos = {n: {} for n in mapping}
    for num, names in mapping.items():
        for nm in names:
            pat = re.compile(re.escape(nm) + r"\s*[（(]?\s*" + re.escape(num) + r"(?![\d])\s*[）)]?")
            for z, zt in zones.items():
                if zt and pat.search(zt):
                    num_pos[num][z] = num_pos[num].get(z, 0) + 1
    if mapping:
        R.table(["标记", "出现的名称", "权项", "说明书", "摘要"],
                [[k, " / ".join(sorted(v)), num_pos[k].get("权利要求书", 0),
                  num_pos[k].get("说明书", 0), num_pos[k].get("摘要", 0)]
                 for k, v in sorted(mapping.items(), key=lambda x: int(x[0]))])
        multi = {k: v for k, v in mapping.items() if len(v) > 1}
        if multi:
            R.add("疑点", "附图标记", f"同一标记对应多个名称（{'；'.join(k + ':' + '/'.join(sorted(v)) for k, v in multi.items())}），核对是否改过名未改全。")
        byname = {}
        for k, v in mapping.items():
            for nm in v:
                byname.setdefault(nm, set()).add(k)
        dupname = {k: v for k, v in byname.items() if len(v) > 1}
        if dupname:
            R.add("疑点", "附图标记", f"同一名称对应多个标记（{'；'.join(k + ':' + '/'.join(sorted(v, key=int)) for k, v in dupname.items())}）。")
        only_claim = [k for k, v in num_pos.items() if v.get("权利要求书") and not v.get("说明书")]
        if claims_txt.strip() and spec_txt.strip() and only_claim:
            R.add("疑点", "附图标记", f"权项出现的标记在说明书文字部分未找到：{'、'.join(sorted(only_claim, key=int))}。")
    else:
        R.add("提示", "附图标记", "未检出「名称（标记）」形式的附图标记，若本申请有附图须人工核对。")
    figdecl = section_text(raw, secs, ["附图说明"])
    declared = sorted({int(x) for x in re.findall(r"图\s*(\d{1,3})", figdecl)}, key=int)
    body_txt = spec_txt.replace(figdecl, "") if figdecl else spec_txt
    mentioned = sorted({int(x) for x in re.findall(r"图\s*(\d{1,3})", body_txt)}, key=int)
    if declared or mentioned:
        if not declared and mentioned:
            R.add("硬伤", "附图说明", f"正文引用了图号（{'、'.join(map(str, mentioned))}）但无「附图说明」章节。")
        ghost = [n for n in mentioned if n not in declared] if declared else []
        unused = [n for n in declared if n not in mentioned] if declared else []
        if ghost:
            R.add("硬伤", "说明书", f"正文引用了附图说明未列的图号：图 {'、图 '.join(map(str, ghost))}。")
        if unused:
            R.add("疑点", "附图说明", f"列出但正文未引用的图号：图 {'、图 '.join(map(str, unused))}。")
        gaps = [n for n in range(1, max(declared or mentioned) + 1) if n not in (declared or mentioned)]
        if gaps:
            R.add("疑点", "附图说明", f"图号不连续，缺图 {'、图 '.join(map(str, gaps))}。")

    # ---------- 7 术语候选与书写规范
    R.h("7. 术语候选与书写规范（细则第22条第3款）")
    cand_cnt = {}
    for zt in (claims_txt, spec_txt):
        if not zt:
            continue
        for m in re.finditer(r"[\u4e00-\u9fa5]{2,12}", zt):
            w = clean_noun(m.group(0))
            if w and w not in STOPWORDS:
                cand_cnt[w] = cand_cnt.get(w, 0) + 1
    cands = [w for w, c in cand_cnt.items() if c >= 2 and len(w) >= 2]
    stem_map = {}
    for w in cands:
        st = class_stem(w)
        if st and len(st) >= 2:
            stem_map.setdefault(st, set()).add(w)
    same_stem = {k: sorted(v) for k, v in stem_map.items() if len(v) > 1}
    if same_stem:
        R.add("疑点", "术语", f"同词干异类词候选（人工判断是否同物）：{'；'.join(k + ':' + '/'.join(v) for k, v in same_stem.items())}")
    def only_ordinal_diff(a, b):
        """仅序号不同（第一/第二…）的同类命名不属同义异名候选。"""
        pa = re.sub(r"第[一二三四五六七八九十]+", "第#", a)
        pb = re.sub(r"第[一二三四五六七八九十]+", "第#", b)
        return pa == pb

    near = []
    for i, a in enumerate(cands):
        for b in cands[i + 1:]:
            if only_ordinal_diff(a, b):
                continue
            # 同属通用部位后缀（部/杆/端）且词干仅一字之差，多为不同部件而非同义异名
            if len(a) < 3 or len(b) < 3 or (a[-1] == b[-1] and a[-1] in "部杆端"):
                continue
            if abs(len(a) - len(b)) <= 1 and edit_distance_1(a, b):
                near.append((a, b))
    if near:
        R.w("- **提示**｜术语｜形近候选对（人工判断是否同义异名）："
           + "；".join(f"{a}/{b}" for a, b in near[:20]))

    fv_digits = re.findall(r"[０１２３４５６７８９]", raw)
    if fv_digits:
        R.add("硬伤", "全文", f"出现全角数字 {len(fv_digits)} 处，应改半角。")
    if re.search(r"\d\s*[~～]\s*\d", raw) and re.search(r"\d\s*[-－]\s*\d", raw):
        R.add("疑点", "全文", "数值范围符号混用（~ 与 - 并存），应全文统一并写明端点是否含入。")
    half = re.findall(r"[\u4e00-\u9fa5][;,?!]", spec_txt)
    if half:
        R.add("提示", "说明书", f"中文语境出现半角标点 {len(half)} 处。")
    for wrong, right in TYPO_MAP.items():
        n = raw.count(wrong)
        if n:
            R.add("硬伤", "全文", f"疑似错别字「{wrong}」×{n}，应为「{right}」。")
    if "本发明" in raw and "本实用新型" in raw:
        R.add("疑点", "全文", "「本发明」与「本实用新型」并存，核对是否改漏或混入两件案子。")
    bg = section_text(raw, secs, ["背景技术"])
    if bg and any(w in bg for w in ("本发明", "本申请", "本实用新型")):
        R.add("疑点", "背景技术", "出现自我指代，核对是否把本申请的区别技术特征写进背景技术（自认风险）。")

    # ---------- 汇总
    R.h("汇总")
    R.w(f"- 硬伤 {R.count['硬伤']} / 疑点 {R.count['疑点']} / 提示 {R.count['提示']}。")
    R.w("- 本报告只覆盖**形式与结构**，不代替三阶段实质核稿。脚本报出的「疑点」「提示」"
        "须结合上下文人工判定；未报出不代表不存在实质缺陷（如效果无支撑、动作链断裂、概括支持度不足）。")
    return R.text()


def main():
    ap = argparse.ArgumentParser(description="专利核稿：形式与结构机械扫描（三阶段前置）")
    ap.add_argument("input", help="申请文件路径（.docx/.md/.txt）")
    ap.add_argument("-o", "--out", help="报告输出路径（.md）")
    args = ap.parse_args()
    p = Path(args.input)
    if not p.exists():
        print(f"[读不到文件] {args.input}", file=sys.stderr)
        return 2
    try:
        out = run(p)
    except Exception as e:
        print(f"[扫描失败] {type(e).__name__}: {e}", file=sys.stderr)
        return 1
    if args.out:
        Path(args.out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.out).write_text(out, encoding="utf-8")
        print(f"报告已写入 {args.out}")
    else:
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
        print(out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
