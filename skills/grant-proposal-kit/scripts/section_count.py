#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""按标题分节统计申报书字数（只读）。

支持 .docx、.md、.txt。只用 Python 标准库，不修改任何文件，不访问网络。

字数按 Word 的习惯近似计算：汉字和中文标点各算 1 个字，英文单词、连续数字各算 1 个字；
另给出不含空格的字符数。表格里的文字计入所在的节；文本框、脚注、页眉页脚不计入（和 Word 默认一致）；
Word 自动编号（如自动生成的“一、”）不计入字数，只用来识别标题。

用法:
    python3 section_count.py <文件> [--limit "立项依据=8000"] [--limit "研究基础=1000-3000"]
                            [--heading-regex REGEX] [--no-auto-number] [--table-headings]
                            [--limit-by words|chars] [--json]
    （Windows 上用 python 或 py 代替 python3）

兼容 macOS、Linux、Windows：输出统一为 UTF-8。
"""
import argparse
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

MAX_TEXT_BYTES = 50 * 1024 * 1024       # .md / .txt 读取上限
MAX_XML_BYTES = 200 * 1024 * 1024       # .docx 里单个 XML 解压后的上限

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


class UserError(Exception):
    """可以直接告诉用户的错误：文件读不了、参数写错等。"""


# ---------------------------------------------------------------- 字数统计

# 按 1 个字计的“东亚字符”：汉字（含扩展区）、假名、全角字母数字，以及中文标点
EAST_ASIAN = (
    "\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u3040-\u30ff\u31f0-\u31ff"   # 汉字、假名
    "\U00020000-\U0003134f"                                                   # 汉字扩展 B 区及以后
    "\uff10-\uff19\uff21-\uff3a\uff41-\uff5a"                                # 全角数字和字母
    "\u3001-\u303f\uff01-\uff0f\uff1a-\uff20\uff3b-\uff40\uff5b-\uff65"      # 中文标点、全角符号
    "\u2018\u2019\u201c\u201d\u2014\u2026\u00b7\ufe10-\ufe19\ufe30-\ufe4f"  # 引号、破折号、省略号等
)
EAST_ASIAN_RE = re.compile("[" + EAST_ASIAN + "]")
ZERO_WIDTH_RE = re.compile("[\u200b-\u200f\u2060\ufeff\u00ad]")
SPACE_RE = re.compile(r"\s+")


def count_text(s):
    """返回 [汉字和中文标点, 英文单词, 数字串, 不含空格的字符数]。"""
    s = ZERO_WIDTH_RE.sub("", s)
    ea = len(EAST_ASIAN_RE.findall(s))
    words = nums = 0
    for tok in EAST_ASIAN_RE.sub(" ", s).split():
        if any(c.isalpha() for c in tok):
            words += 1
        elif any(c.isdigit() for c in tok):
            nums += 1
    return [ea, words, nums, len(SPACE_RE.sub("", s))]


def add(a, b):
    return [x + y for x, y in zip(a, b)]


def words_of(c):
    return c[0] + c[1] + c[2]


ZERO = [0, 0, 0, 0]


# ---------------------------------------------------------------- 段落

class Para:
    __slots__ = ("text", "loc", "in_table", "explicit", "prefix", "is_toc", "list_item", "code")

    def __init__(self, text, loc, in_table=False):
        self.text = text
        self.loc = loc                # 在原文件里的位置：第 N 行 / 第 N 段
        self.in_table = in_table
        self.explicit = None          # 明确的标题：(类别, 级别, 识别依据)
        self.prefix = ""              # Word 自动编号生成的前缀，只用于识别和显示
        self.is_toc = False           # 目录行，不当标题
        self.list_item = False        # Markdown 列表项，不按编号当标题
        self.code = False             # Markdown 代码块


def read_text_file(path):
    """读取 .md / .txt：依次尝试 UTF-16（有 BOM 时）、UTF-8、GB18030（兼容 GBK）。"""
    with open(path, "rb") as f:
        data = f.read(MAX_TEXT_BYTES + 1)
    if len(data) > MAX_TEXT_BYTES:
        raise UserError("文件超过 50MB，不像是申报书正文，请确认选对了文件")
    if data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff"):
        return data.decode("utf-16", errors="replace"), "UTF-16"
    try:
        return data.decode("utf-8-sig"), "UTF-8"
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("gb18030"), "GBK/GB18030"
    except UnicodeDecodeError:
        return data.decode("utf-8", errors="replace"), "无法识别（按 UTF-8 读取，个别字符已替换，统计可能不准）"


MD_ATX = re.compile(r"^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$")
MD_FENCE = re.compile(r"^\s{0,3}(```|~~~)")
MD_LIST = re.compile(r"^\s*(?:[-*+]|\d+[.)])\s+")
MD_TABLE_SEP = re.compile(r"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$")
MD_RULE = re.compile(r"^\s*([-*_])(\s*\1){2,}\s*$")


def md_plain(line, strip_list=True):
    """去掉常见的 Markdown 标记，只留下显示出来的文字。"""
    s = re.sub(r"!\[([^\]]*)\]\([^)]*\)", r"\1", line)
    s = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", s)
    s = re.sub(r"<!--.*?-->", "", s)
    s = re.sub(r"</?[A-Za-z][^<>]*>", "", s)
    s = re.sub(r"^\s{0,3}>\s?", "", s)
    if strip_list:
        s = MD_LIST.sub("", s, count=1)      # 列表标记和 Word 自动编号一样，不计入字数
    s = s.replace("**", "").replace("__", "").replace("~~", "").replace("*", "").replace("`", "")
    return s.replace("|", " ")


def parse_markdown(text):
    paras, in_code = [], False
    for i, raw in enumerate(text.split("\n"), 1):
        line = raw.rstrip()
        if MD_FENCE.match(line):
            in_code = not in_code
            continue
        if in_code:
            if line.strip():
                p = Para(line, f"第 {i} 行")
                p.code = True
                paras.append(p)
            continue
        if not line.strip() or MD_TABLE_SEP.match(line) or MD_RULE.match(line):
            continue
        m = MD_ATX.match(line)
        if m:
            p = Para(md_plain(m.group(2), strip_list=False), f"第 {i} 行")
            p.explicit = ("md", len(m.group(1)), "Markdown " + "#" * len(m.group(1)))
            paras.append(p)
            continue
        is_table = line.lstrip().startswith("|")
        p = Para(md_plain(line), f"第 {i} 行", in_table=is_table)
        p.list_item = bool(MD_LIST.match(line))
        paras.append(p)
    return paras


def parse_plain(text):
    return [Para(line.rstrip(), f"第 {i} 行") for i, line in enumerate(text.split("\n"), 1) if line.strip()]


# ---------------------------------------------------------------- .docx

HEADING_STYLE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.I)
TOC_STYLE = re.compile(r"^(?:toc|目录)", re.I)
FULLWIDTH_DIGITS = str.maketrans("0123456789", "０１２３４５６７８９")


def to_int(v, default=None):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def attr(el, name):
    return None if el is None else el.get(W + name)


def read_numpr(el):
    if el is None:
        return None
    num_id = attr(el.find(W + "numId"), "val")
    if num_id is None:
        return None
    return num_id, to_int(attr(el.find(W + "ilvl"), "val"), 0)


def parse_styles(xml_bytes):
    styles, default = {}, None
    if not xml_bytes:
        return styles, default
    root = ET.fromstring(xml_bytes)
    for st in root.iter(W + "style"):
        if st.get(W + "type") not in (None, "paragraph"):
            continue
        sid = st.get(W + "styleId")
        if not sid:
            continue
        ppr = st.find(W + "pPr")
        styles[sid] = {
            "name": attr(st.find(W + "name"), "val") or sid,
            "based": attr(st.find(W + "basedOn"), "val"),
            "outline": to_int(attr(ppr.find(W + "outlineLvl"), "val")) if ppr is not None else None,
            "num": read_numpr(ppr.find(W + "numPr")) if ppr is not None else None,
        }
        if st.get(W + "default") in ("1", "true"):
            default = sid
    return styles, default


def style_chain(styles, sid):
    chain = []
    while sid and sid in styles and sid not in chain and len(chain) < 20:
        chain.append(sid)
        sid = styles[sid]["based"]
    return [styles[s] for s in chain]


def zh_numeral(n, legal=False):
    if n <= 0 or n >= 10000:
        return str(n)
    digits = "零壹贰叁肆伍陆柒捌玖" if legal else "零一二三四五六七八九"
    units = ["", "拾", "佰", "仟"] if legal else ["", "十", "百", "千"]
    out, zero, ds = "", False, [int(x) for x in str(n)]
    for i, d in enumerate(ds):
        if d == 0:
            zero = True
            continue
        if zero and out:
            out += digits[0]
        zero = False
        out += digits[d] + units[len(ds) - 1 - i]
    return out[1:] if not legal and out.startswith("一十") else out


def roman(n):
    vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
            (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = ""
    for v, s in vals:
        while n >= v:
            out, n = out + s, n - v
    return out or str(n)


def fmt_number(n, fmt):
    if fmt == "decimalZero":
        return "%02d" % n
    if fmt in ("chineseCounting", "chineseCountingThousand", "japaneseCounting",
               "taiwaneseCounting", "taiwaneseCountingThousand"):
        return zh_numeral(n)
    if fmt in ("chineseLegalSimplified", "ideographLegalTraditional", "japaneseLegal"):
        return zh_numeral(n, legal=True)
    if fmt == "ideographTraditional" and n > 0:
        return "甲乙丙丁戊己庚辛壬癸"[(n - 1) % 10]
    if fmt == "ideographZodiac" and n > 0:
        return "子丑寅卯辰巳午未申酉戌亥"[(n - 1) % 12]
    if fmt in ("decimalFullWidth", "decimalFullWidth2"):
        return str(n).translate(FULLWIDTH_DIGITS)
    if fmt in ("decimalEnclosedCircle", "decimalEnclosedCircleChinese") and 1 <= n <= 20:
        return chr(0x2460 + n - 1)
    if fmt == "decimalEnclosedParen" and 1 <= n <= 20:
        return chr(0x2474 + n - 1)
    if fmt == "decimalEnclosedFullstop" and 1 <= n <= 20:
        return chr(0x2488 + n - 1)
    if fmt == "ideographEnclosedCircle" and 1 <= n <= 10:
        return chr(0x3280 + n - 1)
    if fmt in ("upperLetter", "lowerLetter") and n > 0:
        s = chr(ord("A") + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s if fmt == "upperLetter" else s.lower()
    if fmt in ("upperRoman", "lowerRoman") and n > 0:
        return roman(n) if fmt == "upperRoman" else roman(n).lower()
    return str(n)


class Numberer:
    """按 numbering.xml 还原 Word 自动编号的文字（如“一、”“（一）”“1.1”），只用于识别标题。"""

    def __init__(self, xml_bytes):
        self.abstract, self.nums, self.counters, self.started = {}, {}, {}, set()
        if not xml_bytes:
            return
        root = ET.fromstring(xml_bytes)
        for an in root.iter(W + "abstractNum"):
            lvls = {}
            for lvl in an.findall(W + "lvl"):
                text = attr(lvl.find(W + "lvlText"), "val")
                lvls[to_int(lvl.get(W + "ilvl"), 0)] = (
                    attr(lvl.find(W + "numFmt"), "val") or "decimal",
                    "" if text is None else text,
                    to_int(attr(lvl.find(W + "start"), "val"), 1),
                )
            self.abstract[an.get(W + "abstractNumId")] = lvls
        for n in root.iter(W + "num"):
            overrides = {}
            for ov in n.findall(W + "lvlOverride"):
                so = ov.find(W + "startOverride")
                if so is not None:
                    overrides[to_int(ov.get(W + "ilvl"), 0)] = to_int(so.get(W + "val"), 1)
            self.nums[n.get(W + "numId")] = (attr(n.find(W + "abstractNumId"), "val"), overrides)

    def next(self, numpr):
        if not numpr or numpr[0] == "0" or numpr[0] not in self.nums:
            return ""
        num_id, ilvl = numpr
        aid, overrides = self.nums[num_id]
        lvls = self.abstract.get(aid) or {}
        if ilvl not in lvls:
            return ""
        c = self.counters.setdefault(aid, {})
        if num_id not in self.started:          # 同一套编号的新实例：按 startOverride 重新起编
            self.started.add(num_id)
            for il, st in overrides.items():
                c[il] = st - 1
                for deeper in [k for k in c if k > il]:
                    del c[deeper]
        fmt, text, start = lvls[ilvl]
        c[ilvl] = c.get(ilvl, start - 1) + 1
        for deeper in [k for k in c if k > ilvl]:
            del c[deeper]
        if fmt in ("bullet", "none"):
            return ""

        def rep(m):
            k = int(m.group(1)) - 1
            f, _, s = lvls.get(k, ("decimal", "", 1))
            return fmt_number(c.get(k, s), f)

        return re.sub(r"%([1-9])", rep, text)


class DocxContext:
    def __init__(self, styles, default_style, numberer):
        self.styles, self.default_style, self.numberer = styles, default_style, numberer
        self.revisions = False
        self.textboxes = 0


def para_text(p, ctx):
    """段落里显示出来的文字：跳过已删除的修订、域代码、文本框（Word 默认不计入）。"""
    out = []

    def walk(el):
        for ch in el:
            tag = ch.tag
            if tag == W + "t":
                out.append(ch.text or "")
            elif tag in (W + "tab", W + "ptab"):
                out.append("\t")
            elif tag in (W + "br", W + "cr"):
                out.append("\n")
            elif tag == W + "noBreakHyphen":
                out.append("-")
            elif tag == W + "sym":
                out.append("□")
            elif tag in (W + "del", W + "moveFrom"):
                ctx.revisions = True
            elif tag in (W + "ins", W + "moveTo"):
                ctx.revisions = True
                walk(ch)
            elif tag == W + "txbxContent":
                ctx.textboxes += 1
            elif tag == MC_FALLBACK or tag in (W + "pPr", W + "rPr", W + "delText", W + "instrText",
                                                W + "delInstrText", W + "fldData"):
                continue
            else:
                walk(ch)

    walk(p)
    return "".join(out)


def make_para(p, in_table, index, ctx):
    ppr = p.find(W + "pPr")
    sid = attr(ppr.find(W + "pStyle"), "val") if ppr is not None else None
    direct_outline = to_int(attr(ppr.find(W + "outlineLvl"), "val")) if ppr is not None else None
    numpr = read_numpr(ppr.find(W + "numPr")) if ppr is not None else None
    chain = style_chain(ctx.styles, sid or ctx.default_style)
    name = chain[0]["name"] if chain else (sid or "")
    if numpr is None:
        numpr = next((s["num"] for s in chain if s["num"]), None)

    para = Para(para_text(p, ctx), f"第 {index} 段", in_table=in_table)
    para.prefix = ctx.numberer.next(numpr)
    if TOC_STYLE.match(name):
        para.is_toc = True
        return para
    style_outline = next((s["outline"] for s in chain if s["outline"] is not None), None)
    if direct_outline is not None:
        if direct_outline < 9:
            para.explicit = ("style", direct_outline + 1, f"大纲级别 {direct_outline + 1}")
    elif style_outline is not None:
        if style_outline < 9:
            para.explicit = ("style", style_outline + 1, f"样式“{name}”")
    else:
        m = next((HEADING_STYLE.match(s["name"]) for s in chain if HEADING_STYLE.match(s["name"])), None)
        if m:
            para.explicit = ("style", int(m.group(1)), f"样式“{name}”")
    return para


def walk_body(el, in_table, paras, ctx):
    for ch in el:
        tag = ch.tag
        if tag == W + "p":
            paras.append(make_para(ch, in_table, len(paras) + 1, ctx))
        elif tag == W + "tbl":
            walk_body(ch, True, paras, ctx)
        elif tag in (W + "del", W + "moveFrom"):
            ctx.revisions = True
        elif tag == MC_FALLBACK or tag in (W + "sectPr", W + "tblPr", W + "tblGrid", W + "trPr",
                                            W + "tcPr", W + "sdtPr", W + "sdtEndPr"):
            continue
        else:
            walk_body(ch, in_table, paras, ctx)


def read_zip_member(z, name, required=False):
    try:
        info = z.getinfo(name)
    except KeyError:
        if required:
            raise UserError(f"这个 .docx 里没有 {name}，文件可能已损坏，或者不是 Word 文档")
        return None
    if info.file_size > MAX_XML_BYTES:
        raise UserError(f"{name} 解压后超过 200MB，文件异常，不做统计")
    return z.read(name)          # 用 read()，一次读出字节，不用逐行读取


def parse_docx(path):
    notes = []
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise UserError("不是有效的 .docx 文件（可能是旧版 .doc、设置了打开密码，或文件已损坏）。"
                        "请用 Word / WPS 另存为 .docx，或导出为 .txt 后再统计")
    with z:
        doc_xml = read_zip_member(z, "word/document.xml", required=True)
        styles_xml = read_zip_member(z, "word/styles.xml")
        numbering_xml = read_zip_member(z, "word/numbering.xml")
        comments_xml = read_zip_member(z, "word/comments.xml")
        footnotes_xml = read_zip_member(z, "word/footnotes.xml")
    try:
        styles, default_style = parse_styles(styles_xml)
        numberer = Numberer(numbering_xml)
    except ET.ParseError as e:
        styles, default_style, numberer = {}, None, Numberer(None)
        notes.append(f"样式或编号定义解析失败（{e}），只按文字开头的编号识别标题")
    ctx = DocxContext(styles, default_style, numberer)
    try:
        root = ET.fromstring(doc_xml)
    except ET.ParseError as e:
        raise UserError(f"word/document.xml 解析失败：{e}。文件可能已损坏，请用 Word / WPS 打开后另存一份再试")
    body = root.find(W + "body")
    paras = []
    walk_body(body if body is not None else root, False, paras, ctx)

    if ctx.revisions:
        notes.append("文档里有修订痕迹（插入或删除），统计按“接受全部修订”后的文字计算；提交前记得接受或拒绝全部修订")
    if comments_xml and b"<w:comment " in comments_xml:
        notes.append("文档里有批注，提交前记得删除")
    if ctx.textboxes:
        notes.append(f"有 {ctx.textboxes} 个文本框里的文字没有计入（Word 默认也不计入），技术路线图等图里的文字一般不算正文")
    if footnotes_xml and re.search(rb"<w:footnote\s(?![^>]*w:type=)[^>]*>", footnotes_xml):
        notes.append("脚注、尾注没有计入（和 Word 默认一致）")
    return paras, notes


# ---------------------------------------------------------------- 标题识别

CN = "一二三四五六七八九十百零〇两"
# (显示名, 层级顺序, 规则)。层级顺序按公文习惯：第一章 → 第一节 → 一、 → （一） → 1. → 1.1 → 1.1.1 → （1）
NUM_PATTERNS = [
    ("第X章", 0, re.compile(r"^第\s*[" + CN + r"\d]+\s*(?:章|篇|部分|部)")),
    ("第X节", 1, re.compile(r"^第\s*[" + CN + r"\d]+\s*节")),
    ("一、", 2, re.compile(r"^[" + CN + r"]+\s*[、．.]")),
    ("（一）", 3, re.compile(r"^[（(]\s*[" + CN + r"]+\s*[）)]")),
    ("1.1.1", 6, re.compile(r"^\d+\s*[.．]\s*\d+\s*[.．]\s*\d+(?![\d.．])")),
    ("1.1", 5, re.compile(r"^\d+\s*[.．]\s*\d+(?![\d.．%])")),
    ("1.", 4, re.compile(r"^\d+\s*(?:、|[.．](?!\d))")),
    ("（1）", 7, re.compile(r"^[（(]\s*\d+\s*[）)]")),
]
REFS = re.compile(r"^(?:主要)?参考文献\s*[:：]?$|^references\s*:?$", re.I)
TOC_LINE = re.compile(r"(?:\.{4,}|…{2,}|·{4,}|-{4,}|\t)\s*\d+\s*$")
TRAIL_PUNCT = re.compile(r"[；;：:。.，,、\s]+$")
TRAIL_PAREN = re.compile(r"\s*[（(][^（）()]*[）)]$")
FAMILY_NAMES = {"style": "标题样式或大纲级别", "md": "Markdown 标题", "num": "编号开头",
                "re": "自定义规则", "refs": "参考文献"}


def heading_like(text):
    """编号开头的段落是不是标题：去掉末尾的括号说明后不超过 40 个字，而且不是完整的句子。"""
    core = TRAIL_PUNCT.sub("", text.strip())
    for _ in range(3):
        stripped = TRAIL_PUNCT.sub("", TRAIL_PAREN.sub("", core))
        if stripped == core or not stripped:
            break
        core = stripped
    if len(core) > 40 or re.search(r"[。！？!?；;]", core):
        return False
    return not TOC_LINE.search(text)


def classify(p, opts):
    """返回 (类别, 层级顺序, 识别依据)，不是标题返回 None。"""
    if p.code or p.is_toc or not p.text.strip():
        return None
    if p.explicit:
        return p.explicit
    if p.in_table and not opts.table_headings:
        return None
    cand = (p.prefix + p.text).strip()
    if TOC_LINE.search(cand):           # 手打的目录行（“……12”）不是标题
        return None
    if opts.regexes:
        for i, rx in enumerate(opts.regexes):
            if rx.search(cand):
                return ("re", i, f"自定义规则 {i + 1}")
        return None
    if not opts.auto_number or p.list_item:
        return None
    for label, rank, rx in NUM_PATTERNS:
        m = rx.match(cand)
        if m:
            if cand[m.end():].strip() and heading_like(cand):
                return ("num", rank, ("Word 自动编号" if p.prefix else "编号") + f"“{label}”")
            return None
    if REFS.match(cand):
        return ("refs", None, "参考文献")
    return None


def number_key(text):
    """标题文字开头的编号类型，比如“一、立项依据”→ ("num", 2)。"""
    t = text.strip()
    for _, rank, rx in NUM_PATTERNS:
        if rx.match(t):
            return ("num", rank)
    return None


def assign_levels(heads):
    """推断层级：同类标题再次出现就回到它所在的层级；编号类、样式类标题按各自的顺序比较高低。
    样式标题的文字如果以“一、”“（一）”等开头，这个编号也算它的标识，
    这样“标题 1 样式的一、……”和后面手打的“二、……”会被放在同一层。"""
    stack = []          # 每层一组标识
    for h in heads:
        key = (h["family"], h["rank"])
        keys = {key}
        nk = number_key(h["title"]) if h["family"] in ("style", "md") else None
        if nk:
            keys.add(nk)
        pos = next((i for i, ks in enumerate(stack) if keys & ks), None)
        if pos is not None:
            del stack[pos + 1:]
            stack[pos] = stack[pos] | keys
            h["level"] = pos + 1
            continue
        while stack and key[1] is not None and any(
                k[0] == key[0] and k[1] is not None and k[1] >= key[1] for k in stack[-1]):
            stack.pop()
        stack.append(keys)
        h["level"] = len(stack)


def build_sections(paras, opts):
    pre = {"title": "（第一个标题之前）", "loc": paras[0].loc if paras else "", "level": 0, "source": "-",
           "family": None, "own": ZERO, "head": ZERO, "table": ZERO, "is_pre": True, "in_table": False}
    sections, heads = [pre], []
    total = table_total = ZERO
    for p in paras:
        c = count_text(p.text)
        total = add(total, c)
        if p.in_table:
            table_total = add(table_total, c)
        h = classify(p, opts)
        if h:
            sec = {"title": re.sub(r"\s+", " ", (p.prefix + p.text).strip()), "loc": p.loc,
                   "family": h[0], "rank": h[1], "source": h[2], "own": ZERO, "head": c,
                   "table": ZERO, "is_pre": False, "in_table": p.in_table}
            sections.append(sec)
            heads.append(sec)
        else:
            sections[-1]["own"] = add(sections[-1]["own"], c)
            if p.in_table:
                sections[-1]["table"] = add(sections[-1]["table"], c)
    assign_levels(heads)
    for i, s in enumerate(sections):
        sub = s["own"]
        if not s["is_pre"]:
            for d in sections[i + 1:]:
                if d["level"] <= s["level"]:
                    break
                sub = add(add(sub, d["own"]), d["head"])
        s["sub"] = sub
    return sections, heads, total, table_total


# ---------------------------------------------------------------- 字数要求

LIMIT_RE = re.compile(r"^\s*(.+?)\s*[=＝]\s*(.+?)\s*$")
WHOLE_DOC = {"全文", "全书", "合计", "全部", "total"}


def parse_limit(s):
    m = LIMIT_RE.match(s)
    usage = '正确写法："立项依据=8000"（上限）、"研究基础=1000-3000"（下限-上限）、"摘要=>=300"（下限）'
    if not m:
        raise UserError(f"--limit 的写法不对：{s}。{usage}")
    name = m.group(1)
    spec = re.sub(r"[\s,，]", "", m.group(2))
    spec = re.sub(r"(字|个字|字符)$", "", spec)
    lo = hi = None
    r = re.match(r"^(\d+)[-~～—–至到](\d+)$", spec)
    if r:
        lo, hi = int(r.group(1)), int(r.group(2))
    elif re.match(r"^(?:>=|≥|不少于)\d+$", spec):
        lo = int(re.sub(r"\D", "", spec))
    elif re.match(r"^(?:<=|≤|不超过|不多于)?\d+$", spec):
        hi = int(re.sub(r"\D", "", spec))
    else:
        raise UserError(f"--limit 的写法不对：{s}。{usage}")
    if lo is not None and hi is not None and lo > hi:
        raise UserError(f"--limit 的下限大于上限：{s}")
    return name, lo, hi


def norm_title(s):
    s = re.sub(r"\s+", "", s)
    for _, _, rx in NUM_PATTERNS:
        m = rx.match(s)
        if m:
            s = s[m.end():]
            break
    s = re.sub(r"[（(][^（）()]*[）)]", "", s)
    s = re.sub(r"[#＃：:；;。.，,、【】\[\]“”\"']", "", s)
    return s.lower()


def check_limits(limits, sections, total, by):
    def value(c):
        return c[3] if by == "chars" else words_of(c)

    results = []
    for name, lo, hi in limits:
        key = norm_title(name)
        if key in WHOLE_DOC:
            targets = [{"title": "全文", "loc": "", "sub": total}]
        else:
            cands = [s for s in sections if not s["is_pre"] and key and key in norm_title(s["title"])]
            targets = [s for s in cands if norm_title(s["title"]) == key] or cands
        matches = []
        for s in targets:
            v = value(s["sub"])
            if hi is not None and v > hi:
                status, diff = "over", v - hi
            elif lo is not None and v < lo:
                status, diff = "under", lo - v
            else:
                status, diff = "ok", (hi - v if hi is not None else v - lo)
            matches.append({"title": s["title"], "loc": s["loc"], "value": v, "status": status, "diff": diff})
        results.append({"name": name, "min": lo, "max": hi, "by": by, "matches": matches})
    return results


# ---------------------------------------------------------------- 输出

def stats(c):
    return {"words": words_of(c), "east_asian": c[0], "latin_words": c[1], "numbers": c[2], "chars_no_space": c[3]}


def short(t, n=36):
    t = re.sub(r"\s+", " ", t).replace("|", "｜")
    return t if len(t) <= n else t[:n - 1] + "…"


def bounds_text(lo, hi, unit):
    if lo is not None and hi is not None:
        return f"要求 {lo:,}–{hi:,} {unit}"
    return f"上限 {hi:,} {unit}" if hi is not None else f"下限 {lo:,} {unit}"


def to_markdown(r):
    t = r["total"]
    L = [f"# 分节字数统计：{r['name']}", "",
         f"- 文件：`{r['path']}`（{r['format']}" + (f"，编码 {r['encoding']}" if r.get("encoding") else "") + "）",
         f"- 全文合计：**{t['words']:,} 字**（汉字和中文标点 {t['east_asian']:,}，英文单词 {t['latin_words']:,}，"
         f"数字串 {t['numbers']:,}）；字符数（不含空格）{t['chars_no_space']:,}"]
    if r["table_total"]["words"]:
        L.append(f"- 表格里的文字：{r['table_total']['words']:,} 字，已计入所在的节")
    counts = r["heading_counts"]
    L.append(f"- 识别到 {sum(counts.values())} 个标题" +
             ("：" + "，".join(f"{k} {v} 个" for k, v in counts.items()) if counts else ""))
    L += ["", "## 各节字数", "",
          "| 位置 | 层级 | 标题 | 本节字数 | 含子节字数 | 含子节字符数（不含空格） | 识别依据 |",
          "|---|---|---|---|---|---|---|"]
    for s in r["sections"]:
        if s["is_preamble"] and not s["subtotal"]["chars_no_space"]:
            continue
        indent = "　" * (s["level"] - 1) if s["level"] > 1 else ""
        L.append(f"| {s['location']} | {s['level'] or '-'} | {indent}{short(s['title'])} | {s['own']['words']:,} | "
                 f"{s['subtotal']['words']:,} | {s['subtotal']['chars_no_space']:,} | {s['source']} |")
    if r["limits"]:
        L += ["", "## 字数要求检查", ""]
        for lim in r["limits"]:
            unit = "字符" if lim["by"] == "chars" else "字"
            b = bounds_text(lim["min"], lim["max"], unit)
            if not lim["matches"]:
                L.append(f"- ❓ {lim['name']}：没有找到标题包含“{lim['name']}”的节（{b}）。检查标题写法，"
                         f"或用 --heading-regex 指定标题格式")
                continue
            if len(lim["matches"]) > 1:
                L.append(f"- {lim['name']}：匹配到 {len(lim['matches'])} 个节，逐个列出，请按申报要求判断用哪一个")
            for m in lim["matches"]:
                where = f"（{m['loc']}“{short(m['title'], 24)}”）" if m["loc"] else ""
                if m["status"] == "over":
                    L.append(f"- ❌ {lim['name']}：{m['value']:,} {unit}，{b}，**超出 {m['diff']:,} {unit}**{where}")
                elif m["status"] == "under":
                    L.append(f"- ⚠️ {lim['name']}：{m['value']:,} {unit}，{b}，**还差 {m['diff']:,} {unit}**{where}")
                else:
                    room = ""
                    if lim["max"] is not None:
                        room = "，正好到上限" if m["diff"] == 0 else f"，还可以写 {m['diff']:,} {unit}"
                    L.append(f"- ✅ {lim['name']}：{m['value']:,} {unit}，{b}{room}{where}")
    if r["notes"]:
        L += ["", "## 提示", ""] + [f"- {n}" for n in r["notes"]]
    L += ["", "说明：字数按 Word 的习惯近似计算（汉字和中文标点各算 1，英文单词、连续数字各算 1），和 Word "
              "显示的数可能有少量出入，贴近上限时以 Word 或申报系统显示的为准。“本节字数”不含标题行和下级各节；"
              "“含子节字数”是这个标题下面的全部文字（含下级标题），字数要求按它比较。"]
    return "\n".join(L) + "\n"


class Options:
    def __init__(self, regexes, auto_number, table_headings):
        self.regexes, self.auto_number, self.table_headings = regexes, auto_number, table_headings


def run(a):
    path = a.file
    if not os.path.exists(path):
        raise UserError(f"找不到文件：{path}（路径里有空格要加双引号；Windows 路径请用正斜杠，如 C:/path/to/申报书.docx）")
    if os.path.isdir(path):
        raise UserError(f"这是一个文件夹，不是文件：{path}")
    regexes = []
    for i, pat in enumerate(a.heading_regex, 1):
        try:
            regexes.append(re.compile(pat))
        except re.error as e:
            raise UserError(f"第 {i} 个 --heading-regex 不是合法的正则表达式：{e}")
    limits = [parse_limit(x) for x in a.limit]
    opts = Options(regexes, not a.no_auto_number, a.table_headings)
    ext = os.path.splitext(path)[1].lower()
    encoding, notes = None, []
    try:
        if ext in (".docx", ".docm"):
            paras, notes = parse_docx(path)
            fmt = "Word 文档"
        elif ext in (".md", ".markdown", ".txt", ".text"):
            text, encoding = read_text_file(path)
            text = text.replace("\r\n", "\n").replace("\r", "\n")
            if ext in (".md", ".markdown"):
                paras, fmt = parse_markdown(text), "Markdown"
            else:
                paras, fmt = parse_plain(text), "纯文本"
        elif ext in (".doc", ".wps", ".wpt", ".pdf", ".rtf", ".odt", ".pages"):
            raise UserError(f"暂不支持 {ext} 文件。请用 Word / WPS 另存为 .docx，或导出为 .txt 后再统计")
        else:
            raise UserError(f"不支持的文件类型：{ext or '（没有扩展名）'}。支持 .docx、.md、.txt")
    except OSError as e:
        raise UserError(f"读取文件失败：{e}")
    for p in paras:
        if p.in_table and ext in (".docx", ".docm"):
            p.loc += "（表格内）"

    sections, heads, total, table_total = build_sections(paras, opts)
    tw, total_w = words_of(table_total), words_of(total)
    if not heads:
        notes.append("没有识别到标题：检查标题是否用了标题样式，或以“第一章”“一、”“（一）”“1.”开头；"
                     "也可以用 --heading-regex 指定标题格式")
    if total_w and tw > total_w * 0.5 and not opts.table_headings:
        notes.append("正文大部分写在表格里（常见于表格式申报书），表格里的编号段落没有当标题；"
                     "加 --table-headings 重新统计，可以按表格里的标题分节")
    if any(h["family"] == "num" for h in heads):
        notes.append("以“一、”“（一）”“1.”等编号开头的短段落按标题处理；如果把正文里的编号段落误认成了标题，"
                     "用 --heading-regex 指定标题格式，或加 --no-auto-number 只认标题样式")
    if encoding and not encoding.startswith("UTF-8"):
        notes.append(f"文件编码是 {encoding}，已自动识别")

    counts = {}
    for h in heads:
        k = FAMILY_NAMES.get(h["family"], h["family"])
        counts[k] = counts.get(k, 0) + 1
    return {
        "name": os.path.basename(path),
        "path": os.path.abspath(path).replace(os.sep, "/"),
        "format": fmt,
        "encoding": encoding,
        "approximate": True,
        "total": stats(total),
        "table_total": stats(table_total),
        "heading_counts": counts,
        "sections": [{
            "title": s["title"], "location": s["loc"], "level": s["level"], "source": s["source"],
            "is_preamble": s["is_pre"], "own": stats(s["own"]), "subtotal": stats(s["sub"]),
            "table_words": words_of(s["table"]),
        } for s in sections],
        "limits": check_limits(limits, sections, total, a.limit_by),
        "notes": notes,
    }


def utf_stdout():
    enc = (getattr(sys.stdout, "encoding", "") or "").lower().replace("-", "").replace("_", "")
    return enc.startswith("utf")


def main():
    # Windows 控制台默认是 GBK 等本地编码，遇到它编不了的字符会直接报错，统一改成 UTF-8
    # 调用方已经通过环境变量指定了编码时，沿用调用方的编码；无论哪种编码，遇到编不了的字符都替换掉而不是报错
    keep = os.environ.get("PYTHONIOENCODING") or os.environ.get("PYTHONUTF8")
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace") if keep else stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description="按标题分节统计申报书字数（只读，支持 .docx / .md / .txt）")
    ap.add_argument("file", help="申报书文件（.docx、.md、.txt）")
    ap.add_argument("--limit", action="append", default=[], metavar="节名=要求",
                    help='字数要求，可写多个：上限 "立项依据=8000"，范围 "研究基础=1000-3000"，全文 "全文=30000"')
    ap.add_argument("--limit-by", choices=["words", "chars"], default="words",
                    help="按字数（words，默认）还是按不含空格的字符数（chars）比较")
    ap.add_argument("--heading-regex", action="append", default=[], metavar="正则",
                    help="自定义标题格式，可写多个，按层级从高到低；指定后不再用内置的编号识别")
    ap.add_argument("--no-auto-number", action="store_true",
                    help="不按“一、”“（一）”“1.”等编号识别标题，只认标题样式、大纲级别和 Markdown 标题")
    ap.add_argument("--table-headings", action="store_true", help="表格里的段落也参与标题识别（表格式申报书用）")
    ap.add_argument("--json", action="store_true", help="输出 JSON 而不是 Markdown")
    a = ap.parse_args()
    try:
        r = run(a)
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(2)
    if a.json:
        print(json.dumps(r, ensure_ascii=not utf_stdout(), indent=2))
    else:
        print(to_markdown(r), end="")


if __name__ == "__main__":
    main()
