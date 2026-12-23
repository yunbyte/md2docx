#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build.py — md2docx 第一步(构建)。

把文档目录中的 Markdown 分篇注入目标模板,生成草稿 docx:封面字段替换、前置节
(元数据 + 标签行)、目录域占位、分篇正文(标题编号由模板 numbering 渲染)、表格
(三线表)、图片、公式(LaTeX 子集 → OMML)、引用上标、后置节。

内容与模板由调用方给定;模板结构常量来自档案(profile),本模块不含任何具体模板
的内容。
"""

import re
import struct
import zipfile
from pathlib import Path

from .mdparse import esc, parse_blocks, parse_meta
from .omml import LatexError, latex_to_omml

DOC_DIR = None          # 内容文档目录(build() 传入)
TEMPLATE_PATH = None    # 目标模板路径(build() 传入)
OUT_PATH = None         # 输出 docx 路径(build() 传入)

CONTENT_W = 8959  # 版心宽(twips);由 build() 按档案覆盖
TABLE_W = 8738    # 全宽表格总宽(twips);由 build() 按档案覆盖
HEAD_STY = {1: "2", 2: "3", 3: "4", 4: "5"}
CAP_STY = "43"
REF_STY = "42"
TBL_STY = "28"
EQ_STY = "44"
TOC_STY = {1: "22", 2: "25", 3: "16"}
TOC_TITLE_STY = "49"
FIG_MAX_W_EMU = int(5.8 * 914400)
FIG_DPI = 96
# ---------------------------------------------------------------- XML 工具

def esc(t: str) -> str:
    return (t.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))


def top_level_elements(body: str):
    """按文档顺序切分 body 顶层元素(w:p / w:tbl / 尾部残余 raw)。

    匹配用 <w:p[ />] 精确边界,避免误配 <w:pgSz/> 等标签;
    末尾 body 级 sectPr 不属于任何段落,以 ("raw", xml) 返回。
    """
    elems = []
    pos = 0
    while pos < len(body):
        mp = re.search(r"<w:p[ />]", body[pos:])
        mt = re.search(r"<w:tbl[ >]", body[pos:])
        mp = mp.start() + pos if mp else -1
        mt = mt.start() + pos if mt else -1
        if mp == -1 and mt == -1:
            break
        if mt != -1 and (mp == -1 or mt < mp):
            end = body.index("</w:tbl>", mt) + len("</w:tbl>")
            elems.append(("tbl", body[mt:end]))
            pos = end
        elif body.startswith("<w:p/>", mp):
            elems.append(("p", "<w:p/>"))
            pos = mp + len("<w:p/>")
        else:
            end = body.index("</w:p>", mp) + len("</w:p>")
            elems.append(("p", body[mp:end]))
            pos = end
    if pos < len(body):
        elems.append(("raw", body[pos:]))
    return elems


def sect_prs(xml: str):
    return re.findall(r"<w:sectPr.*?</w:sectPr>", xml, re.S)


def para_of_sect(elems):
    return [i for i, (tag, x) in enumerate(elems) if tag == "p" and "<w:sectPr" in x]


def wrap_sect(sect_xml: str) -> str:
    return f"<w:p><w:pPr>{sect_xml}</w:pPr></w:p>"


def replace_para_containing(xml: str, marker: str, new_para: str) -> str:
    """整段替换: 定位含 marker 的段落,整段换成 new_para。

    段首匹配用 <w:p[ />] 精确边界,避免误配 <w:pPr 等前缀标签。
    """
    i = xml.index(marker)
    starts = [m.start() for m in re.finditer(r"<w:p[ />]", xml[:i])]
    assert starts, f"未找到段落起点: {marker}"
    start = starts[-1]
    end = xml.index("</w:p>", i) + len("</w:p>")
    return xml[:start] + new_para + xml[end:]


# ---------------------------------------------------------------- run 与段落构建

RPR_EAST = '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
CITATION = re.compile(r"\[(\d+(?:[-–,]\d+)*)\]")

TOC_REG: list[tuple[int, str, str]] = []   # (level, text, bookmark)
BM_IDS: dict[str, int] = {}
_bm_next = [900]
DOC_PR_ID = [100]


def _bm(name: str) -> str:
    if name not in BM_IDS:
        BM_IDS[name] = _bm_next[0]
        _bm_next[0] += 1
    return name


def new_bm(prefix: str) -> str:
    name = f"{prefix}{_bm_next[0]}"
    _bm(name)
    return name


def runs_inline(text: str) -> str:
    """**加粗** 与 [n] 引文上标 → run 序列。"""
    out = []
    for part in re.split(r"(\*\*.+?\*\*)", text):
        if not part:
            continue
        bold = part.startswith("**") and part.endswith("**")
        if bold:
            part = part[2:-2]
        pieces = []
        last = 0
        for m in CITATION.finditer(part):
            pieces.append(("text", part[last:m.start()]))
            pieces.append(("cite", m.group(0)))
            last = m.end()
        pieces.append(("text", part[last:]))
        for kind, seg in pieces:
            if not seg:
                continue
            props = []
            if bold:
                props.append("<w:b/><w:bCs/>")
            if kind == "cite":
                props.append('<w:vertAlign w:val="superscript"/>')
            rpr = f"<w:rPr>{''.join(props)}</w:rPr>" if props else RPR_EAST
            out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{esc(seg)}</w:t></w:r>')
    return "".join(out)


def p_body(text: str, first_line=480) -> str:
    return (f'<w:p><w:pPr><w:wordWrap w:val="0"/><w:ind w:firstLine="{first_line}"/></w:pPr>'
            f"{runs_inline(text)}</w:p>")


def p_heading(level: int, text: str, *, bookmark=None, suppress_num=False, extra_ppr="") -> str:
    style = HEAD_STY[level]
    numpr = ""
    if suppress_num:
        numpr = f'<w:numPr><w:ilvl w:val="{level-1}"/><w:numId w:val="0"/></w:numPr>'
    bm_s = bm_e = ""
    if bookmark:
        _bm(bookmark)
        bm_s = f'<w:bookmarkStart w:id="{BM_IDS[bookmark]}" w:name="{bookmark}"/>'
        bm_e = f'<w:bookmarkEnd w:id="{BM_IDS[bookmark]}"/>'
        if level <= 3:
            TOC_REG.append((level, text, bookmark))
    return (f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{numpr}<w:wordWrap w:val="0"/>{extra_ppr}</w:pPr>'
            f"{bm_s}<w:r>{RPR_EAST}<w:t>{esc(text)}</w:t></w:r>{bm_e}</w:p>")


def p_caption(kind: str, num: str, title: str) -> str:
    label = f"{kind}{num}  {title}"
    return (f'<w:p><w:pPr><w:pStyle w:val="{CAP_STY}"/><w:wordWrap w:val="0"/></w:pPr>'
            f"<w:r>{RPR_EAST}<w:t>{esc(label)}</w:t></w:r></w:p>")


def tbl_three_line(rows: list[list[str]]) -> str:
    """三线表: 顶线/底线 sz12, 栏目线 sz6, 整体居中。"""
    ncol = max(len(r) for r in rows)
    total_w = TABLE_W
    col_w = total_w // ncol
    borders = ('<w:tblBorders>'
               '<w:top w:val="single" w:color="auto" w:sz="12" w:space="0"/>'
               '<w:left w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
               '<w:bottom w:val="single" w:color="auto" w:sz="12" w:space="0"/>'
               '<w:right w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
               '<w:insideH w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
               '<w:insideV w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
               '</w:tblBorders>')
    xml = [f'<w:tbl><w:tblPr><w:tblStyle w:val="{TBL_STY}"/><w:tblW w:w="{total_w}" w:type="dxa"/>'
           f'<w:jc w:val="center"/>{borders}<w:tblLayout w:type="fixed"/>'
           '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
           '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>',
           "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{col_w}"/>' for _ in range(ncol)) + "</w:tblGrid>"]
    for ri, row in enumerate(rows):
        xml.append("<w:tr>")
        for cell in row:
            hdr = ('<w:tcBorders><w:bottom w:val="single" w:color="auto" w:sz="6" w:space="0"/></w:tcBorders>'
                   if ri == 0 else "")
            rpr = "<w:rPr><w:b/><w:bCs/></w:rPr>" if ri == 0 else ""
            xml.append(f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/><w:vAlign w:val="center"/>{hdr}</w:tcPr>'
                       f'<w:p><w:pPr><w:wordWrap w:val="0"/><w:ind w:firstLine="0" w:firstLineChars="0"/>'
                       f'<w:jc w:val="center"/></w:pPr>'
                       f'<w:r>{rpr}<w:t xml:space="preserve">{esc(cell)}</w:t></w:r></w:p></w:tc>')
        xml.append("</w:tr>")
    xml.append("</w:tbl>")
    return "".join(xml)


# ---------------------------------------------------------------- LaTeX → OMML(子集)

GREEK = {"alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "theta": "θ",
         "lambda": "λ", "mu": "μ", "rho": "ρ", "sigma": "σ", "tau": "τ", "phi": "φ",
         "omega": "ω", "pi": "π", "eta": "η", "xi": "ξ"}
OPS = {"times": "×", "cdot": "·", "pm": "±", "leq": "≤", "geq": "≥", "neq": "≠",
       "approx": "≈", "infty": "∞", "sim": "~", "propto": "∝"}


class LatexError(Exception):
    pass


class OMML:
    def __init__(self, src: str):
        self.s = src.strip()
        self.i = 0

    def peek(self):
        return self.s[self.i] if self.i < len(self.s) else ""

    def take(self, n=1):
        c = self.s[self.i:self.i + n]
        self.i += n
        return c

    def take_cmd(self):
        m = re.match(r"\\([A-Za-z]+)", self.s[self.i:])
        if not m:
            return None
        self.i += m.end()
        return m.group(1)

    def take_group(self):
        if self.peek() == "{":
            depth = 0
            start = self.i
            while self.i < len(self.s):
                c = self.take()
                if c == "{":
                    depth += 1
                elif c == "}":
                    depth -= 1
                    if depth == 0:
                        return self.s[start + 1:self.i - 1]
            raise LatexError("unclosed {")
        return self.take()

    def skip_ws(self):
        while self.i < len(self.s) and self.s[self.i] == " ":
            self.i += 1

    def mr(self, text: str) -> str:
        return ('<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
                f"<m:t>{esc(text)}</m:t></m:r>")

    def parse(self) -> str:
        out = self.parse_rel()
        self.skip_ws()
        if self.i < len(self.s):
            raise LatexError(f"trailing input near {self.s[self.i:]!r}")
        return out

    def parse_rel(self) -> str:
        left = self.parse_term()
        while True:
            self.skip_ws()
            c = self.peek()
            cmd = self.take_cmd() if c == "\\" else None
            if cmd in ("leq", "geq", "neq", "approx", "sim", "propto"):
                left += self.mr(OPS[cmd])
            elif c in "<>=":
                self.take()
                left += self.mr(c)
            else:
                if cmd:
                    raise LatexError(f"unexpected \\{cmd}")
                return left

    def parse_term(self) -> str:
        left = self.parse_unary()
        while True:
            self.skip_ws()
            c = self.peek()
            cmd = self.take_cmd() if c == "\\" else None
            if cmd in ("times", "cdot", "pm"):
                left += self.mr(OPS[cmd])
            elif c in "+-":
                self.take()
                left += self.mr(c)
            elif cmd == "frac":
                num = self.parse_brace_arg()
                den = self.parse_brace_arg()
                left += f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"
            else:
                if cmd:
                    raise LatexError(f"unexpected \\{cmd} in term")
                return left

    def parse_brace_arg(self) -> str:
        self.skip_ws()
        if self.peek() == "{":
            g = self.take_group()
            return OMML(g).parse_rel()
        return self.parse_unary()

    def parse_unary(self) -> str:
        base = self.parse_atom()
        while self.peek() in "_^":
            kind = self.take()
            arg = self.parse_brace_arg()
            if self.peek() in "_^":
                kind2 = self.take()
                arg2 = self.parse_brace_arg()
                a, b = (arg, arg2) if (kind, kind2) == ("_", "^") else (arg2, arg)
                base = f"<m:sSubSup><m:e>{base}</m:e><m:sub>{a}</m:sub><m:sup>{b}</m:sup></m:sSubSup>"
            elif kind == "_":
                base = f"<m:sSub><m:e>{base}</m:e><m:sub>{arg}</m:sub></m:sSub>"
            else:
                base = f"<m:sSup><m:e>{base}</m:e><m:sup>{arg}</m:sup></m:sSup>"
        return base

    def parse_atom(self) -> str:
        self.skip_ws()
        c = self.peek()
        if c == "\\":
            cmd = self.take_cmd()
            if cmd in GREEK:
                return self.mr(GREEK[cmd])
            if cmd in OPS:
                return self.mr(OPS[cmd])
            if cmd == "sqrt":
                arg = self.parse_brace_arg()
                return (f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
                        f"<m:e>{arg}</m:e></m:rad>")
            if cmd == "sum":
                sub = self.parse_brace_arg()
                sup = self.parse_brace_arg()
                body = self.parse_brace_arg()
                return ('<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>'
                        f"<m:sub>{sub}</m:sub><m:sup>{sup}</m:sup><m:e>{body}</m:e></m:nary>")
            if cmd == "text":
                return self.mr(self.take_group())
            if cmd in ("left", "right"):
                return self.mr(self.take())
            raise LatexError(f"unsupported \\{cmd}")
        if c == "(":
            self.take()
            inner = self.parse_rel()
            self.skip_ws()
            if self.peek() == ")":
                self.take()
            return self.mr("(") + inner + self.mr(")")
        if c.isdigit() or c == ".":
            num = re.match(r"[\d.]+", self.s[self.i:]).group(0)
            self.take(len(num))
            return self.mr(num)
        if c.isalpha():
            return self.mr(self.take())
        if c == "":
            raise LatexError("unexpected end")
        self.take()
        return self.mr(c)


def latex_to_omml(src: str) -> str:
    body = OMML(src).parse()
    return ('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            f"{body}</m:oMath>")


def p_formula(latex: str, num: str) -> str:
    try:
        omml = latex_to_omml(latex)
    except LatexError as e:
        print(f"  [warn] 公式({num}) LaTeX 转换失败({e}),以文本占位: {latex[:40]}")
        omml = ('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
                f"<m:r><m:t>{esc(latex)}</m:t></m:r></m:oMath>")
    return (f'<w:p><w:pPr><w:pStyle w:val="{EQ_STY}"/><w:wordWrap w:val="0"/>'
            f'<w:tabs><w:tab w:val="right" w:pos="{CONTENT_W}"/></w:tabs></w:pPr>'
            f"{omml}<w:r><w:tab/></w:r><w:r><w:t>（{num}）</w:t></w:r></w:p>")


# ---------------------------------------------------------------- 图片

def image_size(path: Path):
    data = path.read_bytes()
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", data[16:24])
    if data[:2] == b"\xff\xd8":
        i = 2
        while i < len(data) - 9:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return w, h
            seg_len = struct.unpack(">H", data[i + 2:i + 4])[0]
            i += 2 + seg_len
    raise LatexError(f"无法识别图片尺寸: {path}")


def drawing_xml(rid: str, w_px: int, h_px: int) -> str:
    dpi = FIG_DPI
    max_w = FIG_MAX_W_EMU
    cx = int(w_px / dpi * 914400)
    cy = int(h_px / dpi * 914400)
    if cx > max_w:
        cy = int(cy * max_w / cx)
        cx = max_w
    pid = DOC_PR_ID[0]
    DOC_PR_ID[0] += 1
    return (f'<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" '
            f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{pid}" name="Picture{pid}"/><wp:cNvGraphicFramePr/>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:nvPicPr><pic:cNvPr id="{pid}" name="Picture{pid}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            f"</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>")


# ---------------------------------------------------------------- Markdown 解析

def parse_blocks(md: str):
    """→ [('h', level, text) | ('p', text) | ('table', rows) | ('img', caption, path)
          | ('formula', latex) | ('li', text)]"""
    blocks = []
    lines = md.split("\n")
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if not stripped or stripped.startswith("<!--"):
            if stripped.startswith("<!--"):
                while "-->" not in lines[i] and i < len(lines) - 1:
                    i += 1
            i += 1
            continue
        if stripped.startswith("```"):
            buf = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", buf))
            continue
        m = re.match(r"(#{1,4})\s+(.*)", stripped)
        if m:
            blocks.append(("h", len(m.group(1)), m.group(2).strip()))
            i += 1
            continue
        if stripped.startswith("$$"):
            if stripped.endswith("$$") and len(stripped) > 4:
                blocks.append(("formula", stripped[2:-2].strip()))
                i += 1
                continue
            buf = [stripped[2:]]
            i += 1
            while i < len(lines) and "$$" not in lines[i]:
                buf.append(lines[i])
                i += 1
            if i < len(lines):
                buf.append(lines[i].split("$$")[0])
                i += 1
            blocks.append(("formula", " ".join(buf).strip()))
            continue
        if stripped.startswith("|") and i + 1 < len(lines) \
                and re.match(r"^\s*\|[\s:|-]+\|?\s*$", lines[i + 1]):
            rows = [[c.strip() for c in stripped.strip("|").split("|")]]
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            blocks.append(("table", rows))
            continue
        m = re.match(r"!\[(.*?)\]\((.+?)\)\s*$", stripped)
        if m:
            blocks.append(("img", m.group(1).strip(), m.group(2).strip()))
            i += 1
            continue
        if stripped.startswith("- "):
            blocks.append(("li", stripped[2:].strip()))
            i += 1
            continue
        buf = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "![", "$$", "- ", "<!--", "```", "表: ")):
                break
            buf.append(nxt)
            i += 1
        blocks.append(("p", "".join(buf)))
    return blocks


def parse_meta(md: str):
    meta = {}
    lines = md.split("\n")
    idx = 0
    for idx, line in enumerate(lines):
        if line.startswith("#"):
            break
        m = re.match(r"([\w_]+)\s*:\s*(.+)", line.strip())
        if m:
            meta[m.group(1)] = m.group(2).strip()
    abstract = [b[1] for b in parse_blocks("\n".join(lines[idx:])) if b[0] == "p"]
    return meta, abstract


# ---------------------------------------------------------------- 装配

def read_optional(name):
    p = DOC_DIR / name
    return parse_blocks(p.read_text(encoding="utf-8")) if p.exists() else []


class Builder:
    def __init__(self):
        self.fig = self.tbl = self.eq = 0
        self.chapter = 0
        self.rels_to_add = []
        self.media = {}
        self.next_rid = 1000

    def reset_chapter(self, n):
        self.chapter = n
        self.fig = self.tbl = self.eq = 0

    def caption_num(self, kind):
        if kind == "图":
            self.fig += 1
            return f"{self.chapter}-{self.fig}"
        self.tbl += 1
        return f"{self.chapter}-{self.tbl}"

    def render_blocks(self, blocks, *, in_chapter=True):
        buf = []
        for j, b in enumerate(blocks):
            kind = b[0]
            if kind == "h":
                level, text = b[1], b[2]
                if level == 1 and in_chapter:
                    self.reset_chapter(self.chapter + 1)
                    buf.append(p_heading(1, text, bookmark=new_bm("_TocC")))
                else:
                    suppress = level == 1 and not in_chapter
                    bm = new_bm("_TocC") if level <= 3 else None
                    buf.append(p_heading(level, text, bookmark=bm, suppress_num=suppress))
            elif kind == "p":
                if b[1].startswith("表:") and j + 1 < len(blocks) and blocks[j + 1][0] == "table":
                    continue  # 表题注行,由表格块处理
                buf.append(p_body(b[1]))
            elif kind == "table":
                title = None
                if j > 0 and blocks[j - 1][0] == "p" and blocks[j - 1][1].startswith("表:"):
                    title = blocks[j - 1][1][2:].strip()
                if title:
                    buf.append(p_caption("表", self.caption_num("表"), title))
                buf.append(tbl_three_line(b[1]))
            elif kind == "img":
                _, caption, rel = b
                path = (DOC_DIR / rel).resolve()
                if not path.exists():
                    print(f"  [warn] 缺少图片: {rel}(以占位框代替,补图后重跑即可)")
                    buf.append('<w:p><w:pPr><w:wordWrap w:val="0"/><w:jc w:val="center"/></w:pPr>'
                               f'<w:r><w:rPr><w:b/><w:bCs/></w:rPr>'
                               f'<w:t>（图待补：{esc(path.name)}）</w:t></w:r></w:p>')
                    buf.append(p_caption("图", self.caption_num("图"), caption))
                    continue
                w, h = image_size(path)
                rid = f"rId{self.next_rid}"
                self.next_rid += 1
                target = f"media/thesis-{path.name}"
                self.rels_to_add.append(
                    f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/'
                    f'officeDocument/2006/relationships/image" Target="{target}"/>')
                self.media[f"word/{target}"] = path.read_bytes()
                buf.append(f'<w:p><w:pPr><w:wordWrap w:val="0"/><w:jc w:val="center"/></w:pPr>'
                           f"<w:r>{drawing_xml(rid, w, h)}</w:r></w:p>")
                buf.append(p_caption("图", self.caption_num("图"), caption))
            elif kind == "formula":
                self.eq += 1
                buf.append(p_formula(b[1], f"{self.chapter}-{self.eq}"))
            elif kind == "li":
                buf.append(p_body("- " + b[1]))
            elif kind == "code":
                # 代码块: 等宽字体段落,行间 <w:br/>,无首行缩进
                runs = []
                for k, ln in enumerate(b[1]):
                    if k:
                        runs.append("<w:r><w:br/></w:r>")
                    runs.append(f'<w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>'
                                f"<w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/></w:rPr>"
                                f'<w:t xml:space="preserve">{esc(ln)}</w:t></w:r>')
                buf.append('<w:p><w:pPr><w:wordWrap w:val="0"/>'
                           '<w:ind w:firstLine="0" w:firstLineChars="0" w:left="480"/></w:pPr>'
                           + "".join(runs) + "</w:p>")
        return "".join(buf)


def build(doc_dir: Path, template: Path, out_path: Path, prof, cfg):
    global DOC_DIR, TEMPLATE_PATH, OUT_PATH, CONTENT_W, TABLE_W
    global HEAD_STY, CAP_STY, REF_STY, TBL_STY, EQ_STY, TOC_STY, TOC_TITLE_STY
    global FIG_MAX_W_EMU, FIG_DPI
    DOC_DIR, TEMPLATE_PATH, OUT_PATH = doc_dir, template, out_path
    lay = prof.layout
    CONTENT_W = lay['content_width_twips']
    TABLE_W = lay['table_width_twips']
    FIG_MAX_W_EMU = int(lay['max_figure_width_inch'] * 914400)
    FIG_DPI = lay['assumed_dpi']
    st = prof.styles
    HEAD_STY = {1: st['heading']['h1'], 2: st['heading']['h2'], 3: st['heading']['h3'], 4: st['heading']['h4']}
    CAP_STY = st['caption']
    REF_STY = st['refs']
    TBL_STY = st['table']
    EQ_STY = st['formula']
    TOC_STY = {1: st['toc_entries'][0], 2: st['toc_entries'][1], 3: st['toc_entries'][2]}
    TOC_TITLE_STY = st['toc_title']

    zin = zipfile.ZipFile(template)
    parts = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    doc = parts["word/document.xml"].decode("utf-8")
    body = doc[doc.index("<w:body>") + 8:doc.index("</w:body>")]
    elems = top_level_elements(body)
    sects = sect_prs(doc)
    assert len(sects) == prof.sections['template_total_sects'], \
        f"期望 {prof.sections['template_total_sects']} 个 sectPr,得到 {len(sects)}"
    sect_marks = para_of_sect(elems)
    assert len(sect_marks) == prof.sections['template_para_sects'], \
        f"期望 {prof.sections['template_para_sects']} 个段落级 sectPr,得到 {len(sect_marks)}"

    (sect_cover, sect_abs, sect_toc, _sect_sym, sect_ch1, _s2, sect_chN, _s4, _s5,
     sect_thanks, sect_ref, sect_appx, sect_achv) = sects[:13]
    # 模板笔误修正: 正文/附录节默认页眉 → 通用正文页眉(档案 rels.body_header)
    rel = prof.rels
    sect_ch1 = sect_ch1.replace(f'r:id="{rel["chapter_header"]}"', f'r:id="{rel["body_header"]}"')
    sect_appx = sect_appx.replace(f'r:id="{rel["annex_header"]}"', f'r:id="{rel["body_header"]}"')

    # 声明附件块(模板原样,含 body 级末尾 sectPr)
    decl_xml = "".join(x for _, x in elems[sect_marks[12] + 1:])
    assert "<w:sectPr" in decl_xml

    # ---- meta 与章节内容
    meta, abstract = parse_meta((doc_dir / cfg.meta).read_text(encoding="utf-8"))
    # 文档若在摘要中手写了与 front_matter 相同的标签行则丢弃,构建器会按元数据自动生成,避免重复
    abstract = [t for t in abstract
                if not any(t.startswith(pfx) for pfx in cfg.abstract_skip_prefixes)]
    chapters = []
    for name in cfg.content_files:
        p = doc_dir / name
        chapters.append(parse_blocks(p.read_text(encoding="utf-8")) if p.exists() else [])
    refs = [ln.strip() for ln in (doc_dir / cfg.refs).read_text(encoding="utf-8").split("\n")
            if ln.strip()]


    b = Builder()
    back_files = {bs['key']: bs['file'] for bs in prof.back_sections}
    back_blocks = {bs['key']: read_optional(doc_dir / back_files[bs['key']]) for bs in prof.back_sections}

    # ---- 封面(整段替换题目/日期,信息表 XXXX 顺序替换)
    cover = "".join(x for _, x in elems[:sect_marks[0] + 1])
    title_lines = (meta.get("title_lines", "").split("|")
                   if meta.get("title_lines") else [meta.get("title", cfg.cover_title_marker)])
    cvf = prof.cover.get('font', '宋体')
    tsz = prof.cover.get('title_size', 36)
    trpr = (f'<w:rPr><w:rFonts w:hint="eastAsia" w:ascii="{cvf}" w:hAnsi="{cvf}" w:cs="{cvf}"/>'
            f'<w:b/><w:bCs/><w:sz w:val="{tsz}"/><w:szCs w:val="{tsz}"/></w:rPr>')
    runs = []
    for k, ln in enumerate(title_lines):
        if k:
            runs.append("<w:r><w:br/></w:r>")
        runs.append(f"<w:r>{trpr}<w:t>{esc(ln)}</w:t></w:r>")
    title_para = ('<w:p><w:pPr><w:wordWrap w:val="0"/>'
                  '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                  + "".join(runs) + "</w:p>")
    cover = replace_para_containing(cover, f"<w:t>{esc(cfg.cover_title_marker)}</w:t>", title_para)

    for f in cfg.cover_fields:
        cover = cover.replace(f"<w:t>{f['find']}</w:t>", f"<w:t>{esc(meta.get(f.get('from', ''), ''))}</w:t>", 1)

    if cfg.cover_date_pattern:
        cvr = prof.cover
        date_para = ('<w:p><w:pPr><w:wordWrap w:val="0"/>'
                     '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                     f'<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="{cvr["font"]}" w:hAnsi="{cvr["font"]}" w:cs="{cvr["font"]}"/>'
                     f'<w:sz w:val="{cvr["date_size"]}"/><w:szCs w:val="{cvr["date_size"]}"/></w:rPr>'
                     f"<w:t>{esc(meta.get('date', ''))}</w:t></w:r></w:p>")
        # 日期段在模板中被拆为多个 run,按文档配置给出的模式整段定位替换
        m_date = re.search(cfg.cover_date_pattern, cover, re.S)
        assert m_date, "模板封面未找到日期段"
        cover = cover[:m_date.start()] + date_para + cover[m_date.end():]

    # ---- 摘要节(标题登记进目录,故最先渲染)
    abs_buf = [p_heading(1, prof.landmarks['abstract'], suppress_num=True, bookmark=new_bm("_TocC"),
                         extra_ppr='<w:spacing w:before="480" w:after="240"/>')]
    abs_buf += [p_body(t) for t in abstract]
    for k, item in enumerate(cfg.front_matter):
        if k:
            abs_buf.append("<w:p/>")
        pres = ' xml:space="preserve"' if item.get('preserve') else ''
        abs_buf.append(
            '<w:p><w:pPr><w:wordWrap w:val="0"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
            f'<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t{pres}>{esc(item["label"])}</w:t></w:r>'
            f"<w:r>{RPR_EAST}<w:t>{esc(meta.get(item['key'], ''))}</w:t></w:r></w:p>")
    abs_buf.append(wrap_sect(sect_abs))

    # ---- 章节正文与后置部分(渲染即登记目录,须在目录构建前完成)
    b.reset_chapter(0)
    chapter_xml = []
    for n, blocks in enumerate(chapters, 1):
        xml = b.render_blocks(blocks)
        sect = sect_ch1 if n == 1 else sect_chN
        chapter_xml.append(xml + wrap_sect(sect))

    thanks_xml = (p_heading(1, prof.landmarks['thanks'], suppress_num=True, bookmark=new_bm("_TocC"))
                  + b.render_blocks(back_blocks['thanks'], in_chapter=False) + wrap_sect(sect_thanks))
    ref_xml = (p_heading(1, prof.landmarks['refs'], suppress_num=True, bookmark=new_bm("_TocC")) + "".join(
        f'<w:p><w:pPr><w:pStyle w:val="42"/><w:wordWrap w:val="0"/></w:pPr>'
        f"<w:r>{RPR_EAST}<w:t>{esc(r)}</w:t></w:r></w:p>" for r in refs) + wrap_sect(sect_ref))
    appx_xml = (p_heading(1, prof.landmarks['appendix'], suppress_num=True, bookmark=new_bm("_TocC"))
                + b.render_blocks(back_blocks['appendix'], in_chapter=False) + wrap_sect(sect_appx))
    achv_xml = (p_heading(1, prof.landmarks['achv'], suppress_num=True, bookmark=new_bm("_TocC"))
                + b.render_blocks(back_blocks['achv'], in_chapter=False) + wrap_sect(sect_achv))

    # ---- 目录节(外层 TOC 域 + 静态缓存;TOC_REG 此时已按文档顺序登记完毕)
    toc_buf = [f'<w:p><w:pPr><w:pStyle w:val="49"/><w:wordWrap w:val="0"/>'
               f'<w:spacing w:before="480" w:beforeLines="200" w:after="240" w:afterLines="100"/></w:pPr>'
               f'<w:r>{RPR_EAST}<w:t>目  录</w:t></w:r></w:p>']
    toc_buf.append('<w:p><w:pPr><w:wordWrap w:val="0"/></w:pPr>'
                   '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                   '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
                   '<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>')
    toc_buf.append('<w:p><w:pPr><w:wordWrap w:val="0"/></w:pPr>'
                   '<w:r><w:rPr><w:b/></w:rPr><w:t>（在 Word 中右键此处选择“更新域”以刷新目录页码）</w:t></w:r></w:p>')
    for level, text, bm in TOC_REG:
        st = {1: "22", 2: "25", 3: "16"}[level]
        toc_buf.append(
            f'<w:p><w:pPr><w:pStyle w:val="{st}"/>'
            f'<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{CONTENT_W}"/></w:tabs></w:pPr>'
            f'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve"> PAGEREF {bm} \\h </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            f"<w:r>{RPR_EAST}<w:t>{esc(text)}</w:t></w:r><w:r><w:tab/></w:r>"
            '<w:r><w:t>0</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    toc_buf.append('<w:p><w:pPr><w:wordWrap w:val="0"/></w:pPr>'
                   '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    toc_buf.append(wrap_sect(sect_toc))

    # ---- 装配
    head = doc[:doc.index("<w:body>") + 8]
    new_doc = (head + cover + "".join(abs_buf) + "".join(toc_buf)
               + "".join(chapter_xml) + thanks_xml + ref_xml + appx_xml + achv_xml
               + decl_xml + "</w:body></w:document>")
    n_ch = sum(1 for c in chapters if c)
    n_sect = new_doc.count("<w:sectPr")
    expected_sects = prof.sections['base_doc_sects'] + n_ch
    assert n_sect == expected_sects, f"sectPr 数量异常: {n_sect} != {expected_sects}"

    # ---- settings: 打开时更新域
    settings = parts["word/settings.xml"].decode("utf-8")
    if "updateFields" not in settings:
        if "<w:compat>" in settings:
            settings = settings.replace("<w:compat>", '<w:updateFields w:val="true"/><w:compat>', 1)
        else:
            settings = settings.replace("</w:settings>", '<w:updateFields w:val="true"/></w:settings>')

    # ---- relationships / content types / media
    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    if b.rels_to_add:
        rels = rels.replace("</Relationships>", "".join(b.rels_to_add) + "</Relationships>")
    ct = parts["[Content_Types].xml"].decode("utf-8")
    for ext, mime in (("png", "image/png"), ("jpeg", "image/jpeg"), ("jpg", "image/jpeg")):
        if f'Extension="{ext}"' not in ct:
            ct = ct.replace("<Default Extension=",
                            f'<Default Extension="{ext}" ContentType="{mime}"/><Default Extension=', 1)

    parts["word/document.xml"] = new_doc.encode("utf-8")
    parts["word/settings.xml"] = settings.encode("utf-8")
    parts["word/_rels/document.xml.rels"] = rels.encode("utf-8")
    parts["[Content_Types].xml"] = ct.encode("utf-8")
    parts.update(b.media)

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)

    print(f"生成完成: {out_path}")
    print(f"  内容分篇: {n_ch}/{len(chapters)}, 目录条目: {len(TOC_REG)}, 引用条目: {len(refs)}, 新增图片: {len(b.media)}")


if __name__ == "__main__":
    build()

