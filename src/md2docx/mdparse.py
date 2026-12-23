"""Markdown parsing for md2docx.

Converts the Markdown dialect used by md2docx into block structures:

    ('h', level, text)      heading, level 1-4
    ('p', text)             paragraph (inline **bold** and [n] citations kept as text)
    ('table', rows)         GFM pipe table, rows = list[list[str]]
    ('img', caption, path)  image with its caption
    ('formula', latex)      display formula (raw LaTeX, converted later)
    ('li', text)            list item
    ('code', lines)         fenced code block
"""

import re


def esc(t: str) -> str:
    return (t.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))


def parse_blocks(md: str):
    """Parse Markdown text into a list of block tuples (see module docstring)."""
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
