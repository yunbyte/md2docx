"""generic.py — General-purpose Markdown -> DOCX builder.

Builds a clean OOXML ``.docx`` package from a standalone Markdown file or a
directory of Markdown files. Works in two seamless ways:

* **No template** — synthesizes a clean, self-contained OOXML document from
  scratch using built-in presets (``article``, ``tech-doc``, ``report``) and
  per-document overrides in ``doc.toml``.
* **With a reference ``.docx``** (``--reference-doc``) — inherits the
  template's styles, theme, page geometry, headers/footers, and logos directly
  without requiring a fixed multi-section thesis skeleton.
"""

import fnmatch
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from .build import enhance_figure_bytes, image_size
from .highlight import TOKEN_STYLES, tokenize_line
from .mdparse import esc, parse_blocks, parse_frontmatter, parse_meta
from .omml import LatexError, latex_to_omml

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'

_CITATION_RE = re.compile(r'\[(\d+(?:[-–,]\d+)*)\]')
_INLINE_RE = re.compile(
    r'(`[^`\n]+`)'                                      # inline code (highest priority)
    r'|(?<!\\)(\$(?!\s)(?:[^$\n]|\\\$)+?(?<!\s)\$)'     # inline LaTeX math $...$
    r'|(\[[^\]\n]+\]\((?:https?://|mailto:)[^)\s]+\))'  # external hyperlink
    r'|(\*\*[^*\n]+?\*\*)'                              # bold
    r'|(~~[^~\n]+?~~)'                                  # strikethrough
    r'|(\*(?!\s)[^*\n]+?(?<!\s)\*)'                     # italic
)

_BULLET_GLYPHS = ('•', '◦', '▪')


def render_inline_runs(text: str, *, code_font='Consolas', accent_color='2563EB',
                       cite_superscript=False, add_hyperlink=None, base_bold=False) -> str:
    """Convert inline Markdown (`code`, $math$, [link](url), **bold**, *italic*,
    ~~strike~~, [n]) into OOXML run / math / hyperlink XML."""
    out = []

    def _emit_plain(seg: str, *, bold=False, italic=False, strike=False):
        if not seg:
            return
        seg = seg.replace(r'\$', '$')
        parts = []
        if cite_superscript:
            last = 0
            for m in _CITATION_RE.finditer(seg):
                parts.append(('text', seg[last:m.start()]))
                parts.append(('cite', m.group(0)))
                last = m.end()
            parts.append(('text', seg[last:]))
        else:
            parts.append(('text', seg))
        for kind, s in parts:
            if not s:
                continue
            props = ['<w:rFonts w:hint="eastAsia"/>']
            if bold or base_bold:
                props.append('<w:b/><w:bCs/>')
            if italic:
                props.append('<w:i/><w:iCs/>')
            if strike:
                props.append('<w:strike/>')
            if kind == 'cite':
                props.append('<w:vertAlign w:val="superscript"/>')
            out.append(f'<w:r><w:rPr>{"".join(props)}</w:rPr>'
                       f'<w:t xml:space="preserve">{esc(s)}</w:t></w:r>')

    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            _emit_plain(text[pos:m.start()])
        g_code, g_math, g_link, g_bold, g_strike, g_italic = m.groups()
        if g_code:
            code_txt = g_code[1:-1]
            rpr = (f'<w:rPr><w:rFonts w:ascii="{esc(code_font)}" w:hAnsi="{esc(code_font)}" '
                   f'w:cs="{esc(code_font)}"/>'
                   '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/></w:rPr>')
            out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{esc(code_txt)}</w:t></w:r>')
        elif g_math:
            latex = g_math[1:-1].replace(r'\$', '$').strip()
            try:
                out.append(latex_to_omml(latex))
            except LatexError:
                out.append(
                    '<w:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr>'
                    f'<w:t xml:space="preserve">{esc(latex)}</w:t></w:r>'
                )
        elif g_link:
            lm = re.match(r'^\[([^\]]+)\]\(([^)]+)\)$', g_link)
            label, url = lm.group(1), lm.group(2)
            rpr = (f'<w:rPr><w:rFonts w:hint="eastAsia"/>'
                   f'<w:color w:val="{esc(accent_color)}"/><w:u w:val="single"/></w:rPr>')
            run = f'<w:r>{rpr}<w:t xml:space="preserve">{esc(label)}</w:t></w:r>'
            if add_hyperlink is not None:
                rid = add_hyperlink(url)
                out.append(f'<w:hyperlink r:id="{rid}" w:history="1">{run}</w:hyperlink>')
            else:
                out.append(run)
        elif g_bold:
            _emit_plain(g_bold[2:-2], bold=True)
        elif g_strike:
            _emit_plain(g_strike[2:-2], strike=True)
        elif g_italic:
            _emit_plain(g_italic[1:-1], italic=True)
        pos = m.end()
    if pos < len(text):
        _emit_plain(text[pos:])
    return ''.join(out)


def _build_styles_xml(cfg) -> str:
    ea = esc(cfg.font_east_asia)
    asc = esc(cfg.font_ascii)
    hea = esc(cfg.heading_font_east_asia)
    hasc = esc(cfg.heading_font_ascii)
    hcol = esc(cfg.heading_color)
    sz = int(cfg.font_size)
    ls = int(cfg.line_spacing)
    after = int(cfg.para_spacing_after)
    tsz = int(cfg.table_font_size)
    h_num = bool(cfg.heading_numbering)

    h_specs = [
        (1, 34, 320, 160),
        (2, 28, 260, 120),
        (3, 24, 200, 80),
        (4, 22, 160, 60),
        (5, 21, 120, 40),
        (6, 20, 100, 40),
    ]
    heading_styles = []
    for lvl, hsz, sb, sa in h_specs:
        numpr = (f'<w:numPr><w:ilvl w:val="{lvl - 1}"/><w:numId w:val="1"/></w:numPr>'
                 if h_num and lvl <= 4 else '')
        heading_styles.append(
            f'<w:style w:type="paragraph" w:styleId="Heading{lvl}">'
            f'<w:name w:val="heading {lvl}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
            f'<w:qFormat/><w:pPr><w:keepNext/><w:keepLines/>{numpr}'
            f'<w:spacing w:before="{sb}" w:after="{sa}" w:line="288" w:lineRule="auto"/>'
            f'<w:ind w:firstLine="0" w:firstLineChars="0"/><w:outlineLvl w:val="{lvl - 1}"/></w:pPr>'
            f'<w:rPr><w:rFonts w:ascii="{hasc}" w:hAnsi="{hasc}" w:eastAsia="{hea}" w:cs="{hasc}"/>'
            f'<w:b/><w:bCs/><w:color w:val="{hcol}"/><w:sz w:val="{hsz}"/><w:szCs w:val="{hsz}"/></w:rPr>'
            f'</w:style>'
        )

    toc_styles = []
    for lvl, indent in ((1, 0), (2, 240), (3, 480)):
        toc_styles.append(
            f'<w:style w:type="paragraph" w:styleId="TOC{lvl}">'
            f'<w:name w:val="toc {lvl}"/><w:basedOn w:val="Normal"/>'
            f'<w:pPr><w:spacing w:before="40" w:after="40" w:line="264" w:lineRule="auto"/>'
            f'<w:ind w:left="{indent}" w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
            f'<w:rPr><w:sz w:val="{max(18, sz - 2)}"/><w:szCs w:val="{max(18, sz - 2)}"/></w:rPr>'
            f'</w:style>'
        )

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:styles xmlns:w="{W_NS}">'
        '<w:docDefaults>'
        f'<w:rPrDefault><w:rPr><w:rFonts w:ascii="{asc}" w:hAnsi="{asc}" w:eastAsia="{ea}" w:cs="{asc}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault>'
        f'<w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:after="{after}" w:line="{ls}" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/>'
        f'<w:pPr><w:widowControl/><w:spacing w:after="{after}" w:line="{ls}" w:lineRule="auto"/></w:pPr>'
        f'<w:rPr><w:rFonts w:ascii="{asc}" w:hAnsi="{asc}" w:eastAsia="{ea}" w:cs="{asc}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        '</w:style>'
        + ''.join(heading_styles)
        + '<w:style w:type="paragraph" w:styleId="Caption">'
          '<w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:qFormat/>'
          '<w:pPr><w:spacing w:before="80" w:after="100" w:line="264" w:lineRule="auto"/>'
          '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
          f'<w:rPr><w:color w:val="4B5563"/><w:sz w:val="{tsz}"/><w:szCs w:val="{tsz}"/></w:rPr>'
          '</w:style>'
        + '<w:style w:type="paragraph" w:styleId="TOCTitle">'
          '<w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:qFormat/>'
          '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="160"/>'
          '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
          f'<w:rPr><w:rFonts w:ascii="{hasc}" w:hAnsi="{hasc}" w:eastAsia="{hea}" w:cs="{hasc}"/>'
          f'<w:b/><w:bCs/><w:color w:val="{hcol}"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>'
          '</w:style>'
        + ''.join(toc_styles)
        + '<w:style w:type="paragraph" w:styleId="Formula">'
          '<w:name w:val="Formula"/><w:basedOn w:val="Normal"/>'
          '<w:pPr><w:spacing w:before="100" w:after="100"/>'
          '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
          '</w:style>'
        + '<w:style w:type="paragraph" w:styleId="ReferenceItem">'
          '<w:name w:val="ReferenceItem"/><w:basedOn w:val="Normal"/>'
          '<w:pPr><w:spacing w:before="0" w:after="40" w:line="276" w:lineRule="auto"/>'
          '<w:ind w:left="480" w:hanging="480"/></w:pPr>'
          f'<w:rPr><w:sz w:val="{tsz}"/><w:szCs w:val="{tsz}"/></w:rPr>'
          '</w:style>'
        + '<w:style w:type="table" w:default="1" w:styleId="TableGrid">'
          '<w:name w:val="Table Grid"/>'
          '<w:tblPr><w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
          '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>'
          '</w:style>'
        + '</w:styles>'
    )


def _build_numbering_xml() -> str:
    lvls = []
    formats = ['%1', '%1.%2', '%1.%2.%3', '%1.%2.%3.%4']
    for i, fmt in enumerate(formats):
        lvls.append(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            f'<w:pStyle w:val="Heading{i + 1}"/><w:lvlText w:val="{fmt}"/>'
            f'<w:lvlJc w:val="left"/><w:suff w:val="space"/>'
            f'<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:numbering xmlns:w="{W_NS}">'
        f'<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
        f'{"".join(lvls)}</w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
        '</w:numbering>'
    )


def _build_header_xml(header_text: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:hdr xmlns:w="{W_NS}">'
        '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>'
        '<w:spacing w:after="0"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="right"/></w:pPr>'
        f'<w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        f'<w:t>{esc(header_text)}</w:t></w:r></w:p></w:hdr>'
    )


def _build_footer_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:ftr xmlns:w="{W_NS}">'
        '<w:p><w:pPr><w:spacing w:after="0"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        '<w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        '<w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        '<w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        '<w:t>1</w:t></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        '<w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p></w:ftr>'
    )


def _build_settings_xml(cfg) -> str:
    parts = ['<w:zoom w:percent="100"/>', '<w:defaultTabStop w:val="420"/>']
    if getattr(cfg, 'toc', False):
        parts.append('<w:updateFields w:val="true"/>')
    if getattr(cfg, 'do_not_compress_pictures', False):
        parts.append('<w:doNotAutoCompressPictures/>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:settings xmlns:w="{W_NS}">{"".join(parts)}</w:settings>'
    )


def _inspect_reference_doc(ref_path: Path):
    """Extract reusable parts, style IDs, final sectPr, content width, and max rId
    from any arbitrary reference ``.docx`` template."""
    with zipfile.ZipFile(ref_path) as z:
        parts = {n: z.read(n) for n in z.namelist() if not n.endswith('/')}

    # Strip comment parts that would dangle once body is replaced
    for name in list(parts):
        if re.match(r'word/(comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml$', name):
            del parts[name]

    # Discover real style IDs by style name (case-insensitive, supports English & Chinese Word)
    style_map = {
        'Heading1': '', 'Heading2': '', 'Heading3': '', 'Heading4': '', 'Heading5': '', 'Heading6': '',
        'Caption': '', 'TOCTitle': '', 'TOC1': '', 'TOC2': '', 'TOC3': '',
        'TableGrid': '', 'Formula': '', 'ReferenceItem': '',
    }
    if 'word/styles.xml' in parts:
        st_root = ET.fromstring(parts['word/styles.xml'])
        ns = {'w': W_NS}
        for st in st_root.findall('w:style', ns):
            sid = st.get(f'{{{W_NS}}}styleId', '')
            stype = st.get(f'{{{W_NS}}}type', '')
            nm_el = st.find('w:name', ns)
            nm = (nm_el.get(f'{{{W_NS}}}val', '') if nm_el is not None else '').strip().lower()
            if stype == 'paragraph':
                for lvl in range(1, 7):
                    if nm in (f'heading {lvl}', f'heading{lvl}', f'标题 {lvl}', f'标题{lvl}') and not style_map[f'Heading{lvl}']:
                        style_map[f'Heading{lvl}'] = sid
                if nm in ('caption', '题注', '图表题注') and not style_map['Caption']:
                    style_map['Caption'] = sid
                if nm in ('toc heading', '目录标题', '目录') and not style_map['TOCTitle']:
                    style_map['TOCTitle'] = sid
                for lvl in (1, 2, 3):
                    if nm in (f'toc {lvl}', f'toc{lvl}', f'目录 {lvl}', f'目录{lvl}') and not style_map[f'TOC{lvl}']:
                        style_map[f'TOC{lvl}'] = sid
            elif stype == 'table':
                if nm in ('table grid', '网格型') or (st.get(f'{{{W_NS}}}default') == '1' and not style_map['TableGrid']):
                    style_map['TableGrid'] = sid

    # Extract root <w:document ...> open tag and final <w:sectPr>
    doc_xml = parts['word/document.xml'].decode('utf-8')
    m_doc = re.search(r'<w:document\b[^>]*>', doc_xml)
    doc_open = m_doc.group(0) if m_doc else f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:m="{M_NS}">'
    if 'xmlns:r=' not in doc_open:
        doc_open = doc_open[:-1] + f' xmlns:r="{R_NS}">'
    if 'xmlns:m=' not in doc_open:
        doc_open = doc_open[:-1] + f' xmlns:m="{M_NS}">'

    sects = re.findall(r'<w:sectPr\b.*?</w:sectPr>', doc_xml, re.S)
    sect_pr = sects[-1] if sects else (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
        '</w:sectPr>'
    )
    # Remove any section type (like oddPage/continuous) on the standalone body sectPr
    sect_pr = re.sub(r'<w:type\b[^>]*/>', '', sect_pr)

    # Compute actual content width from reference doc's page geometry
    content_w = None
    m_pg = re.search(r'<w:pgSz\b[^>]*w:w="(\d+)"', sect_pr)
    m_ml = re.search(r'<w:pgMar\b[^>]*w:left="(\d+)"', sect_pr)
    m_mr = re.search(r'<w:pgMar\b[^>]*w:right="(\d+)"', sect_pr)
    if m_pg and m_ml and m_mr:
        cw = int(m_pg.group(1)) - int(m_ml.group(1)) - int(m_mr.group(1))
        if cw > 2000:
            content_w = cw

    # Find highest rId in word/_rels/document.xml.rels (and drop comment relationships)
    rels_xml = parts['word/_rels/document.xml.rels'].decode('utf-8')
    rels_xml = re.sub(
        r'<Relationship\b[^>]*Type="[^"]*/(comments|commentsExtended|commentsIds|people)"[^>]*/>',
        '', rels_xml,
    )
    parts['word/_rels/document.xml.rels'] = rels_xml.encode('utf-8')
    rids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels_xml)]
    next_rid = (max(rids) + 1) if rids else 10

    return {
        'parts': parts,
        'style_map': style_map,
        'doc_open': doc_open,
        'sect_pr': sect_pr,
        'content_w': content_w,
        'next_rid': next_rid,
    }


DEFAULT_STYLE_MAP = {
    'Heading1': 'Heading1', 'Heading2': 'Heading2', 'Heading3': 'Heading3',
    'Heading4': 'Heading4', 'Heading5': 'Heading5', 'Heading6': 'Heading6',
    'Caption': 'Caption', 'TOCTitle': 'TOCTitle',
    'TOC1': 'TOC1', 'TOC2': 'TOC2', 'TOC3': 'TOC3',
    'TableGrid': 'TableGrid', 'Formula': 'Formula', 'ReferenceItem': 'ReferenceItem',
}


class GenericBuilder:
    def __init__(self, doc_dir: Path, cfg, *, style_map=None, content_w=None, next_rid=10):
        self.doc_dir = doc_dir
        self.cfg = cfg
        self.style_map = dict(DEFAULT_STYLE_MAP if style_map is None else style_map)
        self.content_w = int(content_w or cfg.content_width_twips)
        self.fig = self.tbl = self.eq = 0
        self.chapter = 0
        self.next_rid = next_rid
        self.doc_pr_id = 100
        self.bm_next = 100
        self.toc_entries: list[tuple[int, str, str]] = []
        self.rels: list[str] = []
        self.media: dict[str, bytes] = {}
        self.enhanced_count = 0
        max_w_in = min(float(cfg.max_figure_width_inch), self.content_w / 1440.0)
        self.max_w_emu = int(max_w_in * 914400)
        max_h_in = float(getattr(cfg, 'max_figure_height_inch', 0) or 0)
        self.max_h_emu = int(max_h_in * 914400) if max_h_in else 0
        self.dpi = int(getattr(cfg, 'assumed_dpi', 96))
        self.enhance_patterns = list(getattr(cfg, 'enhance_figures', []) or [])
        self.enhance_dpi = int(getattr(cfg, 'enhance_figures_dpi', 300))
        self.enhance_gamma = float(getattr(cfg, 'enhance_figures_gamma', 1.18))
        self._first_h1_seen = False

    def _sid(self, key: str) -> str:
        return self.style_map.get(key, '')

    def _pstyle(self, key: str) -> str:
        sid = self._sid(key)
        return f'<w:pStyle w:val="{esc(sid)}"/>' if sid else ''

    def _new_rid(self) -> str:
        rid = f'rId{self.next_rid}'
        self.next_rid += 1
        return rid

    def add_hyperlink(self, url: str) -> str:
        rid = self._new_rid()
        self.rels.append(
            f'<Relationship Id="{rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            f'Target="{esc(url)}" TargetMode="External"/>'
        )
        return rid

    def _inline(self, text: str, *, base_bold=False) -> str:
        return render_inline_runs(
            text,
            code_font=self.cfg.font_code,
            accent_color=self.cfg.accent_color,
            cite_superscript=bool(self.cfg.cite_superscript),
            add_hyperlink=self.add_hyperlink,
            base_bold=base_bold,
        )

    def _dims(self, w_px: int, h_px: int):
        cx = int(w_px / self.dpi * 914400)
        cy = int(h_px / self.dpi * 914400)
        if cx > self.max_w_emu:
            cy = int(cy * self.max_w_emu / cx)
            cx = self.max_w_emu
        if self.max_h_emu and cy > self.max_h_emu:
            cx = int(cx * self.max_h_emu / cy)
            cy = self.max_h_emu
        return cx, cy

    def _caption_label(self, kind: str, title: str) -> str:
        mode = getattr(self.cfg, 'caption_numbering', 'none')
        if mode == 'none':
            return title
        if kind == '图':
            self.fig += 1
            num = f'{self.chapter}-{self.fig}' if mode == 'chapter' and self.chapter else str(self.fig)
        else:
            self.tbl += 1
            num = f'{self.chapter}-{self.tbl}' if mode == 'chapter' and self.chapter else str(self.tbl)
        return f'{kind} {num}  {title}' if title else f'{kind} {num}'

    def _p_caption(self, kind: str, title: str, *, keep_next=False) -> str:
        label = self._caption_label(kind, title)
        if not label:
            return ''
        ps = self._pstyle('Caption')
        kn = '<w:keepNext/>' if keep_next else ''
        fallback = '' if ps else '<w:spacing w:before="80" w:after="100"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/>'
        return (f'<w:p><w:pPr>{ps}{kn}{fallback}</w:pPr>'
                f'<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>{esc(label)}</w:t></w:r></w:p>')

    def _p_heading(self, level: int, text: str, *, suppress_num=False, page_break=False) -> str:
        lvl = max(1, min(6, level))
        bm = f'_TocG{self.bm_next}'
        bm_id = self.bm_next
        self.bm_next += 1
        if lvl <= 3:
            self.toc_entries.append((lvl, text, bm))
        ps = self._pstyle(f'Heading{lvl}')
        numpr = f'<w:numPr><w:ilvl w:val="{lvl - 1}"/><w:numId w:val="0"/></w:numPr>' if suppress_num else ''
        pb = '<w:pageBreakBefore/>' if page_break else ''
        fallback = '' if ps else f'<w:keepNext/><w:spacing w:before="240" w:after="100"/><w:ind w:firstLine="0"/><w:outlineLvl w:val="{lvl - 1}"/>'
        return (f'<w:p><w:pPr>{ps}{pb}{numpr}{fallback}</w:pPr>'
                f'<w:bookmarkStart w:id="{bm_id}" w:name="{bm}"/>'
                f'{self._inline(text, base_bold=(not ps))}'
                f'<w:bookmarkEnd w:id="{bm_id}"/></w:p>')

    def _p_body(self, text: str) -> str:
        fl = int(self.cfg.first_line_indent)
        ind = f'<w:ind w:firstLine="{fl}"/>' if fl > 0 else '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
        return f'<w:p><w:pPr>{ind}</w:pPr>{self._inline(text)}</w:p>'

    def _render_table(self, rows: list[list[str]]) -> str:
        ncol = max(len(r) for r in rows)
        total_w = self.content_w
        col_w = total_w // ncol
        style = getattr(self.cfg, 'table_style', 'three_line')
        tsz = str(int(self.cfg.table_font_size))
        row_h = str(int(self.cfg.row_min_height_twips))
        tbl_sid = self._sid('TableGrid')
        tbl_st_xml = f'<w:tblStyle w:val="{esc(tbl_sid)}"/>' if tbl_sid else ''
        if style == 'grid':
            borders = (
                '<w:tblBorders>'
                '<w:top w:val="single" w:color="CBD5E1" w:sz="6" w:space="0"/>'
                '<w:left w:val="single" w:color="CBD5E1" w:sz="4" w:space="0"/>'
                '<w:bottom w:val="single" w:color="CBD5E1" w:sz="6" w:space="0"/>'
                '<w:right w:val="single" w:color="CBD5E1" w:sz="4" w:space="0"/>'
                '<w:insideH w:val="single" w:color="E2E8F0" w:sz="4" w:space="0"/>'
                '<w:insideV w:val="single" w:color="E2E8F0" w:sz="4" w:space="0"/>'
                '</w:tblBorders>'
            )
            cell_jc = 'left'
        else:
            borders = (
                '<w:tblBorders>'
                '<w:top w:val="single" w:color="auto" w:sz="12" w:space="0"/>'
                '<w:left w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
                '<w:bottom w:val="single" w:color="auto" w:sz="12" w:space="0"/>'
                '<w:right w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
                '<w:insideH w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
                '<w:insideV w:val="none" w:color="auto" w:sz="0" w:space="0"/>'
                '</w:tblBorders>'
            )
            cell_jc = 'center'

        xml = [
            f'<w:tbl><w:tblPr>{tbl_st_xml}<w:tblW w:w="{total_w}" w:type="dxa"/>'
            f'<w:jc w:val="center"/>{borders}<w:tblLayout w:type="fixed"/>'
            '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
            '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>',
            '<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{col_w}"/>' for _ in range(ncol)) + '</w:tblGrid>',
        ]
        for ri, row in enumerate(rows):
            tr_hdr = '<w:tblHeader/>' if ri == 0 else ''
            xml.append(f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{row_h}" w:hRule="atLeast"/>{tr_hdr}</w:trPr>')
            padded = list(row) + [''] * (ncol - len(row))
            for cell in padded:
                tc_extra = ''
                if ri == 0 and style == 'grid':
                    tc_extra = '<w:shd w:val="clear" w:color="auto" w:fill="EFF4FA"/>'
                elif ri == 0:
                    tc_extra = '<w:tcBorders><w:bottom w:val="single" w:color="auto" w:sz="8" w:space="0"/></w:tcBorders>'
                jc = 'center' if ri == 0 and style == 'three_line' else cell_jc
                runs = self._inline(cell, base_bold=(ri == 0))
                runs = re.sub(r'</w:rPr>', f'<w:sz w:val="{tsz}"/><w:szCs w:val="{tsz}"/></w:rPr>', runs)
                xml.append(
                    f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/><w:vAlign w:val="center"/>{tc_extra}</w:tcPr>'
                    f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="264" w:lineRule="auto"/>'
                    f'<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="{jc}"/></w:pPr>'
                    f'{runs}</w:p></w:tc>'
                )
            xml.append('</w:tr>')
        xml.append('</w:tbl>')
        return ''.join(xml)

    def _render_img(self, caption: str, rel: str) -> str:
        path = (self.doc_dir / rel).resolve()
        out = []
        if not path.exists():
            print(f'  [warn] 缺少图片: {rel}(以占位框代替,补图后重跑即可)')
            out.append(
                '<w:p><w:pPr><w:keepNext/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                f'<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>（图待补：{esc(path.name)}）</w:t></w:r></w:p>'
            )
        else:
            w, h = image_size(path)
            cx, cy = self._dims(w, h)
            rid = self._new_rid()
            target = f'media/fig-{self.doc_pr_id}-{path.name}'
            self.rels.append(
                f'<Relationship Id="{rid}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                f'Target="{target}"/>'
            )
            if any(fnmatch.fnmatch(path.name, pat) for pat in self.enhance_patterns):
                data = enhance_figure_bytes(path, cx, cy, self.enhance_dpi, self.enhance_gamma)
                self.enhanced_count += 1
            else:
                data = path.read_bytes()
            self.media[f'word/{target}'] = data
            pid = self.doc_pr_id
            self.doc_pr_id += 1
            drawing = (
                f'<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="{WP_NS}">'
                f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
                f'<wp:docPr id="{pid}" name="Picture{pid}"/><wp:cNvGraphicFramePr/>'
                f'<a:graphic xmlns:a="{A_NS}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                f'<pic:pic xmlns:pic="{PIC_NS}">'
                f'<pic:nvPicPr><pic:cNvPr id="{pid}" name="Picture{pid}"/><pic:cNvPicPr/></pic:nvPicPr>'
                f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
                '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
            )
            kn = '<w:keepNext/>' if caption else ''
            out.append(
                f'<w:p><w:pPr>{kn}<w:spacing w:before="100" w:after="60"/>'
                f'<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                f'<w:r>{drawing}</w:r></w:p>'
            )
        if caption:
            out.append(self._p_caption('图', caption))
        return ''.join(out)

    def _render_code(self, lines: list[str], lang: str = '') -> str:
        cf = esc(self.cfg.font_code)
        do_hl = bool(getattr(self.cfg, 'code_highlight', True)) and bool(lang)
        runs = []
        for k, ln in enumerate(lines):
            if k:
                runs.append('<w:r><w:br/></w:r>')
            tokens = tokenize_line(ln, lang) if do_hl else [('plain', ln)]
            for kind, seg in tokens:
                if seg == '' and len(tokens) > 1:
                    continue
                color, italic = TOKEN_STYLES.get(kind, TOKEN_STYLES['plain'])
                it_xml = '<w:i/><w:iCs/>' if italic else ''
                runs.append(
                    f'<w:r><w:rPr><w:rFonts w:ascii="{cf}" w:hAnsi="{cf}" w:cs="{cf}"/>'
                    f'{it_xml}<w:color w:val="{color}"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
                    f'<w:t xml:space="preserve">{esc(seg)}</w:t></w:r>'
                )
        kl = '<w:keepLines/>' if len(lines) <= 35 else ''
        return (
            f'<w:p><w:pPr>{kl}'
            '<w:pBdr>'
            '<w:top w:val="single" w:sz="4" w:space="6" w:color="E2E8F0"/>'
            '<w:left w:val="single" w:sz="4" w:space="8" w:color="E2E8F0"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="6" w:color="E2E8F0"/>'
            '<w:right w:val="single" w:sz="4" w:space="8" w:color="E2E8F0"/>'
            '</w:pBdr>'
            '<w:shd w:val="clear" w:color="auto" w:fill="F6F8FA"/>'
            '<w:wordWrap w:val="0"/>'
            '<w:spacing w:before="80" w:after="120" w:line="252" w:lineRule="auto"/>'
            '<w:ind w:left="120" w:right="120" w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
            + ''.join(runs) + '</w:p>'
        )

    def _render_quote(self, lines: list[str]) -> str:
        accent = esc(self.cfg.accent_color)
        text = ' '.join(ln.strip() for ln in lines if ln.strip())
        return (
            '<w:p><w:pPr>'
            f'<w:pBdr><w:left w:val="single" w:sz="18" w:space="10" w:color="{accent}"/></w:pBdr>'
            '<w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/>'
            '<w:spacing w:before="80" w:after="120" w:line="288" w:lineRule="auto"/>'
            '<w:ind w:left="240" w:right="120" w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
            f'{self._inline(text)}</w:p>'
        )

    def _render_list_item(self, prefix: str, level: int, text: str) -> str:
        left = 360 + level * 320
        return (
            f'<w:p><w:pPr><w:spacing w:before="40" w:after="60" w:line="{int(self.cfg.line_spacing)}" w:lineRule="auto"/>'
            f'<w:ind w:left="{left}" w:hanging="240"/></w:pPr>'
            f'<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
            f'<w:t xml:space="preserve">{esc(prefix)} </w:t></w:r>'
            f'{self._inline(text)}</w:p>'
        )

    def _render_formula(self, latex: str) -> str:
        try:
            omml = latex_to_omml(latex)
        except LatexError as e:
            print(f'  [warn] 公式 LaTeX 转换失败({e}),以文本占位: {latex[:40]}')
            omml = f'<m:oMath xmlns:m="{M_NS}"><m:r><m:t>{esc(latex)}</m:t></m:r></m:oMath>'
        ps = self._pstyle('Formula')
        fallback = '' if ps else '<w:spacing w:before="100" w:after="100"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/>'
        mode = getattr(self.cfg, 'caption_numbering', 'none')
        if mode == 'none':
            return f'<w:p><w:pPr>{ps}{fallback}</w:pPr>{omml}</w:p>'
        self.eq += 1
        num = f'{self.chapter}-{self.eq}' if mode == 'chapter' and self.chapter else str(self.eq)
        return (
            f'<w:p><w:pPr>{ps}<w:tabs><w:tab w:val="right" w:pos="{self.content_w}"/></w:tabs>{fallback}</w:pPr>'
            f'{omml}<w:r><w:tab/></w:r><w:r><w:t>（{num}）</w:t></w:r></w:p>'
        )

    def render_blocks(self, blocks) -> str:
        buf = []
        for j, b in enumerate(blocks):
            kind = b[0]
            if kind == 'h':
                level, text = b[1], b[2]
                pb = False
                if level == 1:
                    if getattr(self.cfg, 'caption_numbering', 'none') == 'chapter':
                        self.chapter += 1
                        self.fig = self.tbl = self.eq = 0
                    if self._first_h1_seen and getattr(self.cfg, 'chapter_page_break', False):
                        pb = True
                    self._first_h1_seen = True
                buf.append(self._p_heading(level, text, page_break=pb))
            elif kind == 'p':
                if b[1].startswith('表:') and j + 1 < len(blocks) and blocks[j + 1][0] == 'table':
                    continue
                buf.append(self._p_body(b[1]))
            elif kind == 'table':
                title = None
                if j > 0 and blocks[j - 1][0] == 'p' and blocks[j - 1][1].startswith('表:'):
                    title = blocks[j - 1][1][2:].strip()
                if title:
                    buf.append(self._p_caption('表', title, keep_next=True))
                buf.append(self._render_table(b[1]))
            elif kind == 'img':
                buf.append(self._render_img(b[1], b[2]))
            elif kind == 'code':
                lang = b[2] if len(b) > 2 else ''
                buf.append(self._render_code(b[1], lang))
            elif kind == 'quote':
                buf.append(self._render_quote(b[1]))
            elif kind == 'li':
                buf.append(self._render_list_item(_BULLET_GLYPHS[0], 0, b[1]))
            elif kind == 'uli':
                lvl = min(b[1], len(_BULLET_GLYPHS) - 1)
                buf.append(self._render_list_item(_BULLET_GLYPHS[lvl], b[1], b[2]))
            elif kind == 'oli':
                buf.append(self._render_list_item(f'{b[2]}.', b[1], b[3]))
            elif kind == 'hr':
                buf.append(
                    '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr>'
                    '<w:spacing w:before="80" w:after="120"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr></w:p>'
                )
            elif kind == 'formula':
                buf.append(self._render_formula(b[1]))
        return ''.join(buf)

    def render_cover(self, meta: dict) -> str:
        title = meta.get('title') or self.cfg.doc_dir.name
        title_lines = meta.get('title_lines', '').split('|') if meta.get('title_lines') else [title]
        subtitle = meta.get('subtitle') or getattr(self.cfg, 'subtitle', '')
        hea = esc(self.cfg.heading_font_east_asia)
        hasc = esc(self.cfg.heading_font_ascii)
        hcol = esc(self.cfg.heading_color)
        accent = esc(self.cfg.accent_color)
        buf = ['<w:p><w:pPr><w:spacing w:before="2400" w:after="0"/></w:pPr></w:p>']
        for ln in title_lines:
            buf.append(
                '<w:p><w:pPr><w:spacing w:before="80" w:after="80"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                f'<w:r><w:rPr><w:rFonts w:ascii="{hasc}" w:hAnsi="{hasc}" w:eastAsia="{hea}"/>'
                f'<w:b/><w:bCs/><w:color w:val="{hcol}"/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr>'
                f'<w:t>{esc(ln)}</w:t></w:r></w:p>'
            )
        if subtitle:
            buf.append(
                '<w:p><w:pPr><w:spacing w:before="120" w:after="240"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                f'<w:r><w:rPr><w:rFonts w:ascii="{hasc}" w:hAnsi="{hasc}" w:eastAsia="{hea}"/>'
                f'<w:color w:val="4B5563"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
                f'<w:t>{esc(subtitle)}</w:t></w:r></w:p>'
            )
        buf.append(
            f'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="6" w:color="{accent}"/></w:pBdr>'
            '<w:spacing w:before="200" w:after="1600"/><w:ind w:left="2200" w:right="2200" w:firstLine="0" w:firstLineChars="0"/></w:pPr></w:p>'
        )
        info_fields = [
            ('作者', meta.get('author') or meta.get('student')),
            ('部门', meta.get('org') or meta.get('department') or meta.get('major')),
            ('版本', meta.get('version')),
            ('日期', meta.get('date')),
        ]
        for label, val in info_fields:
            if not val:
                continue
            buf.append(
                '<w:p><w:pPr><w:spacing w:before="60" w:after="60"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
                '<w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:color w:val="4B5563"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
                f'<w:t>{esc(label)}：{esc(val)}</w:t></w:r></w:p>'
            )
        buf.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        return ''.join(buf)

    def render_title_block(self, meta: dict) -> str:
        title = meta.get('title', '')
        if not title:
            return ''
        subtitle = meta.get('subtitle') or getattr(self.cfg, 'subtitle', '')
        hea = esc(self.cfg.heading_font_east_asia)
        hasc = esc(self.cfg.heading_font_ascii)
        hcol = esc(self.cfg.heading_color)
        accent = esc(self.cfg.accent_color)
        buf = [
            '<w:p><w:pPr><w:spacing w:before="0" w:after="80"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
            f'<w:r><w:rPr><w:rFonts w:ascii="{hasc}" w:hAnsi="{hasc}" w:eastAsia="{hea}"/>'
            f'<w:b/><w:bCs/><w:color w:val="{hcol}"/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr>'
            f'<w:t>{esc(title)}</w:t></w:r></w:p>'
        ]
        if subtitle:
            buf.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="80"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
                '<w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:color w:val="4B5563"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
                f'<w:t>{esc(subtitle)}</w:t></w:r></w:p>'
            )
        meta_parts = [v for v in (meta.get('author') or meta.get('student'),
                                  meta.get('org') or meta.get('department'),
                                  meta.get('version'), meta.get('date')) if v]
        if meta_parts:
            buf.append(
                f'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="6" w:color="{accent}"/></w:pBdr>'
                '<w:spacing w:before="0" w:after="200"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr>'
                '<w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:color w:val="64748B"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr>'
                f'<w:t>{esc("  |  ".join(meta_parts))}</w:t></w:r></w:p>'
            )
        else:
            buf.append(
                f'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="4" w:color="{accent}"/></w:pBdr>'
                '<w:spacing w:before="0" w:after="160"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr></w:p>'
            )
        return ''.join(buf)

    def render_toc(self) -> str:
        if not self.toc_entries:
            return ''
        ps_title = self._pstyle('TOCTitle')
        title_fb = '' if ps_title else '<w:keepNext/><w:spacing w:before="240" w:after="160"/><w:ind w:firstLine="0"/><w:jc w:val="center"/>'
        buf = [
            f'<w:p><w:pPr>{ps_title}{title_fb}</w:pPr>'
            '<w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:b/></w:rPr><w:t>目  录</w:t></w:r></w:p>'
        ]
        for idx, (lvl, text, bm) in enumerate(self.toc_entries):
            head = (
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            ) if idx == 0 else ''
            tail = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if idx == len(self.toc_entries) - 1 else ''
            ps_e = self._pstyle(f'TOC{lvl}')
            ind_fb = '' if ps_e else f'<w:ind w:left="{(lvl - 1) * 240}" w:firstLine="0"/>'
            buf.append(
                f'<w:p><w:pPr>{ps_e}'
                f'<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{self.content_w}"/></w:tabs>{ind_fb}</w:pPr>'
                f'{head}'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText xml:space="preserve"> PAGEREF {bm} \\h </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                f'<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>{esc(text)}</w:t></w:r>'
                '<w:r><w:tab/></w:r><w:r><w:t>1</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                f'{tail}</w:p>'
            )
        buf.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        return ''.join(buf)


def build_generic(doc_dir: Path, out_path: Path, cfg, *, reference_doc: Path | None = None):
    """Build a general-purpose DOCX from a Markdown file or folder, optionally
    inheriting styles, page geometry, and headers/footers from ``reference_doc``."""
    meta = {}
    abstract_paras = []

    if cfg.source_file is None:
        meta_path = doc_dir / cfg.meta
        if meta_path.exists():
            meta, abstract_paras = parse_meta(meta_path.read_text(encoding='utf-8'))

    all_blocks = []
    for idx, name in enumerate(cfg.content_files):
        p = doc_dir / name
        if not p.exists():
            continue
        raw = p.read_text(encoding='utf-8')
        fm, body_md = parse_frontmatter(raw)
        if idx == 0 and fm:
            merged_meta = dict(fm)
            merged_meta.update(meta)
            meta = merged_meta
        all_blocks.extend(parse_blocks(body_md))

    refs = []
    if cfg.source_file is None:
        refs_path = doc_dir / cfg.refs
        if refs_path.exists():
            refs = [ln.strip() for ln in refs_path.read_text(encoding='utf-8').splitlines() if ln.strip()]

    ref_info = _inspect_reference_doc(reference_doc) if reference_doc is not None else None
    b = GenericBuilder(
        doc_dir, cfg,
        style_map=ref_info['style_map'] if ref_info else None,
        content_w=ref_info['content_w'] if ref_info else None,
        next_rid=ref_info['next_rid'] if ref_info else 10,
    )

    body_chunks = []
    if abstract_paras:
        body_chunks.append(b._p_heading(1, '摘要', suppress_num=True))
        for t in abstract_paras:
            body_chunks.append(b._p_body(t))
    body_chunks.append(b.render_blocks(all_blocks))
    if refs:
        body_chunks.append(b._p_heading(1, '参考文献', suppress_num=True))
        ps_ref = b._pstyle('ReferenceItem')
        ref_fb = '' if ps_ref else '<w:spacing w:before="0" w:after="40"/><w:ind w:left="480" w:hanging="480"/>'
        for i, r in enumerate(refs, 1):
            label = r if re.match(r'^\[\d+\]', r) else f'[{i}] {r}'
            body_chunks.append(
                f'<w:p><w:pPr>{ps_ref}{ref_fb}</w:pPr>'
                f'<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr><w:t>{esc(label)}</w:t></w:r></w:p>'
            )

    prefix_chunks = []
    if getattr(cfg, 'cover', False):
        prefix_chunks.append(b.render_cover(meta))
    elif getattr(cfg, 'title_block', False) and meta.get('title'):
        prefix_chunks.append(b.render_title_block(meta))
    if getattr(cfg, 'toc', False):
        prefix_chunks.append(b.render_toc())

    out_path.parent.mkdir(parents=True, exist_ok=True)

    if ref_info is not None:
        parts = ref_info['parts']
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'{ref_info["doc_open"]}<w:body>'
            f'{"".join(prefix_chunks)}{"".join(body_chunks)}{ref_info["sect_pr"]}'
            '</w:body></w:document>'
        )
        parts['word/document.xml'] = doc_xml.encode('utf-8')

        rels = parts['word/_rels/document.xml.rels'].decode('utf-8')
        if b.rels:
            rels = rels.replace('</Relationships>', ''.join(b.rels) + '</Relationships>')
        parts['word/_rels/document.xml.rels'] = rels.encode('utf-8')

        ct = parts['[Content_Types].xml'].decode('utf-8')
        ct = re.sub(
            r'<Override\b[^>]*PartName="/word/(comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml"[^>]*/>',
            '', ct,
        )
        existing_exts = {m.group(1).lower() for m in re.finditer(r'<Default\b[^>]*Extension="([^"]+)"', ct)}
        for ext, mime in (('png', 'image/png'), ('jpg', 'image/jpeg'), ('jpeg', 'image/jpeg')):
            if ext not in existing_exts:
                ct = ct.replace('<Default ', f'<Default Extension="{ext}" ContentType="{mime}"/><Default ', 1)
                existing_exts.add(ext)
        parts['[Content_Types].xml'] = ct.encode('utf-8')

        if 'word/settings.xml' in parts:
            settings = parts['word/settings.xml'].decode('utf-8')
            if getattr(cfg, 'toc', False) and 'updateFields' not in settings:
                settings = settings.replace('</w:settings>', '<w:updateFields w:val="true"/></w:settings>')
            if getattr(cfg, 'do_not_compress_pictures', False) and 'doNotAutoCompressPictures' not in settings:
                if '<w:doNotIncludeSubdocsInStats/>' in settings:
                    settings = settings.replace(
                        '<w:doNotIncludeSubdocsInStats/>',
                        '<w:doNotIncludeSubdocsInStats/><w:doNotAutoCompressPictures/>', 1)
                else:
                    settings = settings.replace('</w:settings>', '<w:doNotAutoCompressPictures/></w:settings>')
            parts['word/settings.xml'] = settings.encode('utf-8')
        parts.update(b.media)
        mode_tag = f'参考模板:{reference_doc.name}'
    else:
        sect_refs = []
        extra_parts = {}
        extra_ct = []
        header_text = getattr(cfg, 'header_text', '') or ''
        if header_text:
            hrid = b._new_rid()
            b.rels.append(
                f'<Relationship Id="{hrid}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" '
                'Target="header1.xml"/>'
            )
            sect_refs.append(f'<w:headerReference w:type="default" r:id="{hrid}"/>')
            extra_parts['word/header1.xml'] = _build_header_xml(header_text).encode('utf-8')
            extra_ct.append(
                '<Override PartName="/word/header1.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
            )
        if getattr(cfg, 'page_numbers', True):
            frid = b._new_rid()
            b.rels.append(
                f'<Relationship Id="{frid}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" '
                'Target="footer1.xml"/>'
            )
            sect_refs.append(f'<w:footerReference w:type="default" r:id="{frid}"/>')
            extra_parts['word/footer1.xml'] = _build_footer_xml().encode('utf-8')
            extra_ct.append(
                '<Override PartName="/word/footer1.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
            )

        title_pg = '<w:titlePg/>' if getattr(cfg, 'cover', False) else ''
        sect_pr = (
            f'<w:sectPr>{"".join(sect_refs)}'
            f'<w:pgSz w:w="{int(cfg.page_width_twips)}" w:h="{int(cfg.page_height_twips)}"/>'
            f'<w:pgMar w:top="{int(cfg.margin_top_twips)}" w:right="{int(cfg.margin_right_twips)}" '
            f'w:bottom="{int(cfg.margin_bottom_twips)}" w:left="{int(cfg.margin_left_twips)}" '
            'w:header="720" w:footer="720" w:gutter="0"/>'
            f'{title_pg}</w:sectPr>'
        )

        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:m="{M_NS}">'
            f'<w:body>{"".join(prefix_chunks)}{"".join(body_chunks)}{sect_pr}</w:body></w:document>'
        )
        doc_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
            f'{"".join(b.rels)}</Relationships>'
        )
        pkg_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>'
        )
        content_types = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
            '<Default Extension="jpeg" ContentType="image/jpeg"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
            '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
            f'{"".join(extra_ct)}</Types>'
        )
        parts = {
            '[Content_Types].xml': content_types.encode('utf-8'),
            '_rels/.rels': pkg_rels.encode('utf-8'),
            'word/document.xml': doc_xml.encode('utf-8'),
            'word/_rels/document.xml.rels': doc_rels.encode('utf-8'),
            'word/styles.xml': _build_styles_xml(cfg).encode('utf-8'),
            'word/numbering.xml': _build_numbering_xml().encode('utf-8'),
            'word/settings.xml': _build_settings_xml(cfg).encode('utf-8'),
        }
        parts.update(extra_parts)
        parts.update(b.media)
        mode_tag = cfg.preset or 'article'

    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)

    enh = f', 清晰度增强: {b.enhanced_count}' if b.enhanced_count else ''
    print(f'生成完成(通用模式/{mode_tag}): {out_path}')
    print(f'  输入文件: {len(cfg.content_files)}, 目录条目: {len(b.toc_entries)}, 引用条目: {len(refs)}, 图片: {len(b.media)}{enh}')
