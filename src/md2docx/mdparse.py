"""Markdown parsing for md2docx.

Converts the Markdown dialect used by md2docx into block structures:

    ('h', level, text)          heading, level 1-6
    ('p', text)                 paragraph (inline formatting kept as raw text)
    ('table', rows)             GFM pipe table, rows = list[list[str]]
    ('img', caption, path)      image with its caption
    ('formula', latex)          display formula (raw LaTeX, converted later)
    ('li', text)                top-level unordered list item (backward compat)
    ('uli', level, text)        nested unordered list item (level >= 1)
    ('oli', level, num, text)   ordered list item (level >= 0, display number)
    ('quote', lines)            blockquote paragraph lines
    ('hr',)                     horizontal rule (--- / *** / ___)
    ('code', lines)             fenced code block
"""

import re

_HR_RE = re.compile(r'^(?:[-]{3,}|[*]{3,}|[_]{3,})\s*$')
_OLI_RE = re.compile(r'^(\s*)(\d+)[.)]\s+(.*)$')
_ULI_RE = re.compile(r'^(\s*)[-*+]\s+(.*)$')


def esc(t: str) -> str:
    return (t.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))


def parse_frontmatter(md: str) -> tuple[dict, str]:
    """Extract optional leading YAML front-matter (``--- ... ---``) from a Markdown file.

    Returns ``(meta_dict, body_markdown)``. If no valid front-matter exists,
    returns ``({}, md)``.
    """
    text = md.lstrip('\ufeff')
    if not text.startswith('---'):
        return {}, md
    lines = text.splitlines()
    if lines[0].strip() != '---':
        return {}, md
    end = None
    for idx in range(1, len(lines)):
        if lines[idx].strip() in ('---', '...'):
            end = idx
            break
    if end is None:
        return {}, md
    meta = {}
    for ln in lines[1:end]:
        s = ln.strip()
        if not s or s.startswith('#'):
            continue
        m = re.match(r'([\w_-]+)\s*:\s*(.*)', s)
        if m:
            val = m.group(2).strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in ('"', "'"):
                val = val[1:-1]
            meta[m.group(1)] = val
    return meta, "\n".join(lines[end + 1:])


def _is_block_start(raw_line: str) -> bool:
    s = raw_line.strip()
    if not s:
        return True
    if s.startswith(("#", "|", "![", "$$", "<!--", "```", "表: ", ">")):
        return True
    if _HR_RE.match(s) or _ULI_RE.match(raw_line) or _OLI_RE.match(raw_line):
        return True
    return False


def parse_blocks(md: str):
    """Parse Markdown text into a list of block tuples (see module docstring)."""
    blocks = []
    lines = md.split("\n")
    i = 0
    while i < len(lines):
        raw = lines[i]
        stripped = raw.strip()
        if not stripped or stripped.startswith("<!--"):
            if stripped.startswith("<!--"):
                while "-->" not in lines[i] and i < len(lines) - 1:
                    i += 1
            i += 1
            continue
        if stripped.startswith("```"):
            lang = stripped[3:].strip().split()[0].lower() if stripped[3:].strip() else ""
            buf = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", buf, lang) if lang else ("code", buf))
            continue
        m = re.match(r"(#{1,6})\s+(.*)", stripped)
        if m:
            blocks.append(("h", len(m.group(1)), m.group(2).strip()))
            i += 1
            continue
        if _HR_RE.match(stripped):
            blocks.append(("hr",))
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
        if stripped.startswith(">"):
            qbuf = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                q = lines[i].strip()[1:]
                if q.startswith(" "):
                    q = q[1:]
                qbuf.append(q)
                i += 1
            blocks.append(("quote", qbuf))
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
        m_uli = _ULI_RE.match(raw)
        if m_uli:
            indent = len(m_uli.group(1).replace("\t", "    "))
            level = indent // 2
            text = m_uli.group(2).strip()
            if level == 0:
                blocks.append(("li", text))
            else:
                blocks.append(("uli", level, text))
            i += 1
            continue
        m_oli = _OLI_RE.match(raw)
        if m_oli:
            indent = len(m_oli.group(1).replace("\t", "    "))
            level = indent // 2
            blocks.append(("oli", level, m_oli.group(2), m_oli.group(3).strip()))
            i += 1
            continue
        buf = [stripped]
        i += 1
        while i < len(lines):
            if _is_block_start(lines[i]):
                break
            buf.append(lines[i].strip())
            i += 1
        blocks.append(("p", "".join(buf)))
    return blocks


def parse_meta(md: str):
    """Split meta.md into (metadata dict, front-section paragraphs).

    Lines before the first heading are `key: value` metadata; the paragraphs
    after the first heading become the front-section body content.
    """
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
