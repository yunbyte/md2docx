"""Content-fitted column widths for three-line tables.

Column widths are computed from the rendered text: CJK characters count as
1 em, Latin text uses Times New Roman metrics, plus the ~0.2 em auto-spacing
Word inserts between CJK and Latin runs. Among all feasible squeeze
allocations, the one with the fewest estimated wrapped lines wins.
"""

import math
import re

TNR = {  # Times New Roman advance widths (em/1000)
    ' ': 250, '!': 333, '"': 408, '#': 500, '$': 500, '%': 833, '&': 778, "'": 180, '(': 333, ')': 333,
    '*': 500, '+': 564, ',': 250, '-': 333, '.': 250, '/': 278, ':': 278, ';': 278, '<': 564, '=': 564,
    '>': 564, '?': 444, '@': 921, '[': 333, '\\': 278, ']': 333, '^': 469, '_': 500, '`': 333, '{': 480,
    '|': 200, '}': 480, '~': 520,
    'A': 722, 'B': 667, 'C': 667, 'D': 722, 'E': 611, 'F': 556, 'G': 722, 'H': 722, 'I': 333, 'J': 389,
    'K': 722, 'L': 611, 'M': 889, 'N': 722, 'O': 722, 'P': 556, 'Q': 722, 'R': 667, 'S': 556, 'T': 611,
    'U': 722, 'V': 722, 'W': 944, 'X': 722, 'Y': 722, 'Z': 611,
    'a': 444, 'b': 500, 'c': 444, 'd': 500, 'e': 444, 'f': 333, 'g': 500, 'h': 500, 'i': 278, 'j': 278,
    'k': 500, 'l': 278, 'm': 778, 'n': 500, 'o': 500, 'p': 500, 'q': 500, 'r': 333, 's': 389, 't': 278,
    'u': 500, 'v': 500, 'w': 722, 'x': 500, 'y': 500, 'z': 444,
}
for _d in '0123456789':
    TNR[_d] = 500

TOKEN_RE = re.compile(r'[^\s\u3000-\u303f\uff00-\uffef\u4e00-\u9fff]+')

MARGIN = 1.03   # effective cell side margins (108 twips x 2) in em
PAD = 1.12      # margins + 0.09 em slack


def _kid(el, tag):
    """First element child with the given tag (None if absent)."""
    if el is None:
        return None
    for c in el.childNodes:
        if c.nodeType == c.ELEMENT_NODE and c.tagName == tag:
            return c
    return None


def _char_width(ch):
    """Display width of one character (em). CJK/fullwidth/arrows/quotes = 1.0; else TNR metrics."""
    o = ord(ch)
    if o >= 0x2E80 or 0x2190 <= o <= 0x21FF or o in (0x2013, 0x2014) or 0x2018 <= o <= 0x201D:
        return 1.0
    if 0x2010 <= o < 0x2E80:                      # other symbols (≤, ×...): mostly 0.5~0.6 em in TNR
        return 0.6
    return TNR.get(ch, 0.5) / 1000.0


def _em_width(s, bold=False):
    """Estimated display width in em (five-size font). Adds ~0.2 em wherever a CJK
    run meets a Latin/digit run (Word inserts this auto-spacing even across spaces)."""
    w = 0.0
    prev = None                                   # class of the last CJK/Latin character
    for ch in s:
        o = ord(ch)
        w += _char_width(ch)
        cur = 'cjk' if 0x4E00 <= o <= 0x9FFF else ('lat' if ch.isascii() and ch.isalnum() else None)
        if cur:
            if prev and cur != prev:
                w += 0.2
            prev = cur
    return w * (1.03 if bold else 1.0)


def fit_columns(tbl, table_width_twips, ptext, kids):
    """Assign column widths to a ``w:tbl`` element.

    `ptext(p)` and `kids(el, tag)` are the caller's DOM helpers so this module
    stays DOM-library agnostic. Returns the width list in twips.
    """
    rows = kids(tbl, 'w:tr')
    ncol = max(len(kids(r, 'w:tc')) for r in rows)
    cols = [[] for _ in range(ncol)]
    for ri, tr in enumerate(rows):
        for ci, tc in enumerate(kids(tr, 'w:tc')):
            txt = ''.join(ptext(p) for p in kids(tc, 'w:p')).strip()
            cols[ci].append((txt, ri == 0))
    W_EM = table_width_twips / 20.0 / 10.5        # table width in em (five-size = 10.5 pt)
    mins, totals, maxcell = [], [], []
    for cells in cols:
        tok = total = header = mc = 0.0
        for txt, is_hdr in cells:
            w = _em_width(txt, is_hdr)
            total += w
            mc = max(mc, w)
            if is_hdr:
                header = w
            for t in TOKEN_RE.findall(txt):
                tok = max(tok, _em_width(t, is_hdr))
        mins.append(max(tok, header, 4.2) + PAD)
        totals.append(total)
        maxcell.append(mc)
    scale = min(1.0, W_EM / sum(mins))
    mins = [m * scale for m in mins]
    want = [max(min(mc, 16.0) + PAD, mins[i]) for i, mc in enumerate(maxcell)]

    def wrap_cost(widths):
        """Estimated extra wrapped lines; last line shorter than 2 em costs 0.5.
        Cells containing an over-long unbreakable token are guaranteed by the
        minimum width and skipped here."""
        tot = 0.0
        for i, cells in enumerate(cols):
            avail = widths[i] - MARGIN - 0.02
            for txt, is_hdr in cells:
                tw = _em_width(txt, is_hdr)
                if tw <= avail:
                    continue
                if any(_em_width(t, is_hdr) > avail for t in TOKEN_RE.findall(txt)):
                    continue
                n = math.ceil(tw / avail - 1e-6)
                tot += n - 1
                if tw - avail * (n - 1) < 2.0:
                    tot += 0.5
        return tot

    if sum(want) <= W_EM:                            # everything fits: distribute surplus by text volume
        rem = W_EM - sum(want)
        st = sum(totals) or 1.0
        w_em = [want[i] + rem * totals[i] / st for i in range(ncol)]
    else:
        # enumerate which columns absorb the shortfall proportionally; pick the
        # allocation with the fewest estimated wrapped lines
        short = sum(want) - W_EM
        gap = [want[i] - mins[i] for i in range(ncol)]
        flex = [i for i in range(ncol) if gap[i] > 1e-6]
        cands = []
        for mask in range(1, 1 << len(flex)):
            sq = [flex[k] for k in range(len(flex)) if mask >> k & 1]
            s = sum(gap[i] for i in sq)
            if s < short - 1e-6 or any(want[i] - short * gap[i] / s < mins[i] - 1e-6 for i in sq):
                continue
            c = list(want)
            for i in sq:
                c[i] = want[i] - short * gap[i] / s
            cands.append(c)
        w_em = min(cands, key=wrap_cost)
    tw = [int(round(w * 210)) for w in w_em]         # 1 em (five-size) = 210 twips
    tw[-1] += table_width_twips - sum(tw)
    grid = kids(tbl, 'w:tblGrid')[0]
    for gc, w in zip(kids(grid, 'w:gridCol'), tw):
        gc.setAttribute('w:w', str(w))
    for tr in rows:
        for tc, w in zip(kids(tr, 'w:tc'), tw):
            tcw = _kid(_kid(tc, 'w:tcPr'), 'w:tcW')
            if tcw is not None:
                tcw.setAttribute('w:w', str(w))
    return tw
