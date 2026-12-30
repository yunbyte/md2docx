#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""polish.py — md2docx 第二步(排版修正)。

读取 build 生成的 docx,依据模板档案(profile)修正排版细节,使成稿与模板一致:
标题/题注样式、三线表列宽、页眉页脚与页码、目录域结构、中文标点、引用条目
重排、图片尺寸等。输入文件不会被修改,结果写入新文件。

所有模板常量(样式 ID、地标文本、页眉关系 ID、页面几何)来自档案对象,
本模块不包含任何具体模板的内容。
"""

import re
import struct
import sys
import zipfile
from pathlib import Path
from xml.dom import minidom

from .tablefit import fit_columns

TEXT_W_TWIPS = 8959            # 版心宽 (twips);由 set_profile() 按档案覆盖
EMU_PER_TWIP = 635
SZ_TABLE = '21'                # 表格字体(半磅);由 set_profile() 按档案覆盖
PPR_ORDER = ['w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr',
             'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs',
             'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct',
             'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid',
             'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap',
             'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl',
             'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange']
RPR_ORDER = ['w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps',
             'w:strike', 'w:dstrike', 'w:outline', 'w:shadow', 'w:emboss', 'w:imprint', 'w:noProof',
             'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern',
             'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd',
             'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout',
             'w:specVanish', 'w:oMath']
TRPR_ORDER = ['w:cnfStyle', 'w:divId', 'w:gridBefore', 'w:gridAfter', 'w:wBefore', 'w:wAfter',
              'w:cantSplit', 'w:trHeight', 'w:tblHeader', 'w:tblCellSpacing', 'w:jc', 'w:hidden']

# 中文/全角字符(用于「是否处于中文语境」的判定),含全角标点、破折号、省略号、弯引号、带圈数字
CJK_RE = re.compile(r'[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef\u2014\u2026\u300c-\u300f\u2018\u2019\u201c\u201d\u2460-\u24ff]')
CITE_RE = re.compile(r'^\[\d+(?:[-,]\d+)*\]$')

LOG = []


def log(msg):
    LOG.append(msg)
    print(msg)


PROF = None  # 运行环境(模板档案 + 文档配置),由 set_profile() 注入


def set_profile(env):
    global TEXT_W_TWIPS, SZ_TABLE, PROF
    PROF = env
    TEXT_W_TWIPS = env.layout['content_width_twips']
    SZ_TABLE = str(env.layout['table_font_half_points'])


# ---------------------------------------------------------------- minidom 基础工具

def kids(el, tag):
    return [c for c in el.childNodes if c.nodeType == c.ELEMENT_NODE and c.tagName == tag]


def kid(el, tag):
    if el is None:
        return None
    for c in el.childNodes:
        if c.nodeType == c.ELEMENT_NODE and c.tagName == tag:
            return c
    return None


def mk(doc, tag, attrs=None):
    e = doc.createElement(tag)
    for k, v in (attrs or {}).items():
        e.setAttribute(k, v)
    return e


def remove(node):
    if node is not None and node.parentNode is not None:
        node.parentNode.removeChild(node)


def elements(el, tag):
    return list(el.getElementsByTagName(tag))


def ptext(p):
    return ''.join((t.firstChild.data if t.firstChild else '') for t in p.getElementsByTagName('w:t'))


def style_of(p):
    ps = kid(kid(p, 'w:pPr'), 'w:pStyle')
    return ps.getAttribute('w:val') if ps is not None else ''


def ordered_set(parent, e, order):
    """按 schema 顺序把元素 e 放入 parent(替换同名旧元素)。"""
    old = kid(parent, e.tagName)
    if old is not None:
        remove(old)
    idx = order.index(e.tagName)
    for c in parent.childNodes:
        if c.nodeType == c.ELEMENT_NODE and c.tagName in order and order.index(c.tagName) > idx:
            parent.insertBefore(e, c)
            return e
    parent.appendChild(e)
    return e


def ppr_set(doc, p, tag, attrs):
    ppr = kid(p, 'w:pPr')
    if ppr is None:
        ppr = mk(doc, 'w:pPr')
        p.insertBefore(ppr, p.firstChild)
    return ordered_set(ppr, mk(doc, tag, attrs), PPR_ORDER)


def rpr_of(doc, r, create=True):
    rpr = kid(r, 'w:rPr')
    if rpr is None and create:
        rpr = mk(doc, 'w:rPr')
        r.insertBefore(rpr, r.firstChild)
    return rpr


def run_text(r):
    ts = kids(r, 'w:t')
    if not ts:
        return ''
    return ts[0].firstChild.data if ts[0].firstChild else ''


def set_run_text(doc, r, s):
    t = kids(r, 'w:t')[0]
    while t.firstChild is not None:
        t.removeChild(t.firstChild)
    t.appendChild(doc.createTextNode(s))
    if s != s.strip() or '  ' in s:
        t.setAttribute('xml:space', 'preserve')


def text_runs(p):
    """段落中「只含一个 w:t」的普通文字 run(按顺序)。"""
    out = []
    for r in kids(p, 'w:r'):
        if len(kids(r, 'w:t')) != 1:
            continue
        if any(kids(r, t) for t in ('w:br', 'w:tab', 'w:fldChar', 'w:instrText', 'w:drawing', 'w:commentReference')):
            continue
        out.append(r)
    return out


def is_cite_run(r):
    va = kid(kid(r, 'w:rPr'), 'w:vertAlign')
    if va is None or va.getAttribute('w:val') != 'superscript':
        return False
    return bool(CITE_RE.match(run_text(r)))


def is_code_run(r):
    for f in r.getElementsByTagName('w:rFonts'):
        if f.getAttribute('w:ascii') in ('Consolas', 'Courier New'):
            return True
    return False


def is_code_para(p):
    runs = text_runs(p)
    if not runs:
        for f in p.getElementsByTagName('w:rFonts'):
            if f.getAttribute('w:ascii') in ('Consolas', 'Courier New'):
                return True
        return False
    return all(is_code_run(r) for r in runs)


def cite_nums(s):
    out = []
    for part in s[1:-1].split(','):
        if '-' in part:
            a, b = part.split('-')
            out.extend(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return out


def body_paragraphs(container):
    """容器(段落或表格等)内的全部段落。"""
    if container.tagName == 'w:p':
        return [container]
    return list(container.getElementsByTagName('w:p'))


# ---------------------------------------------------------------- 1. 定位各部分

def find_landmarks(body):
    """按档案中的地标文本与样式定位文档各部分。"""
    lm = {}
    L, HS, S = PROF.landmarks, PROF.styles['heading'], PROF.styles
    for el in body.childNodes:
        if el.nodeType != el.ELEMENT_NODE or el.tagName != 'w:p':
            continue
        st, tx = style_of(el), ptext(el).strip()
        if st == HS['h1'] and tx == L['abstract'] and 'abstract' not in lm:
            lm['abstract'] = el
        elif st == S['toc_title'] and tx.replace(' ', '') == L['toc_title'] and 'toc_title' not in lm:
            lm['toc_title'] = el
        elif st == HS['h1'] and tx == L['ch1'] and 'ch1' not in lm:
            lm['ch1'] = el
        elif st == HS['h1'] and tx == L['thanks'] and 'thanks' not in lm:
            lm['thanks'] = el
        elif st == HS['h1'] and tx == L['refs'] and 'refs' not in lm:
            lm['refs'] = el
        elif st == HS['h1'] and tx.replace(' ', '') == L['appendix'].replace(' ', '') and 'appendix' not in lm:
            lm['appendix'] = el
        elif st == HS['h1'] and tx == L['achv'] and 'achv' not in lm:
            lm['achv'] = el
        elif tx.startswith(L['annex_prefix']) and 'annex' not in lm and 'refs' in lm:
            lm['annex'] = el
    for el in elements(body, 'w:instrText'):
        if 'TOC' in (el.firstChild.data if el.firstChild else ''):
            lm['toc_field'] = el.parentNode.parentNode
            break
    return lm

def top_index(body, el):
    return [i for i, c in enumerate(body.childNodes) if c is el][0]


def range_elements(body, start_el, end_el):
    """body 顶层元素中,从 start_el(含)到 end_el(不含)。"""
    a, b = top_index(body, start_el), top_index(body, end_el)
    return [c for c in body.childNodes[a:b] if c.nodeType == c.ELEMENT_NODE]


def paras_in(els):
    out = []
    for e in els:
        if e.tagName == 'w:p':
            out.append(e)
        else:
            out.extend(e.getElementsByTagName('w:p'))
    return out


# ---------------------------------------------------------------- 2. 结构性修改

def fix_body_header(doc, body, lm):
    """正文第 1 章所在节(oddPage 起始、页码重新从 1 开始)的默认页眉 → 模板的章标题页眉。"""
    done = False
    for s in elements(body, 'w:sectPr'):
        t = kid(s, 'w:type')
        pn = kid(s, 'w:pgNumType')
        if t is None or t.getAttribute('w:val') != 'oddPage' or pn is None or pn.getAttribute('w:start') != '1':
            continue
        for h in kids(s, 'w:headerReference'):
            if h.getAttribute('w:type') == 'default':
                old = h.getAttribute('r:id')
                rid_ch = PROF.rels['chapter_header']
                if old != rid_ch:
                    h.setAttribute('r:id', rid_ch)
                    log(f"  页眉: 正文节默认页眉 {old} -> {rid_ch} (章标题页眉)")
                done = True
    if not done:
        log('  页眉: 未找到正文起始节,未修改')


def fix_h3_indent(doc, body):
    n = 0
    for p in body.getElementsByTagName('w:p'):
        if style_of(p) == PROF.styles['heading']['h3'] and kid(kid(p, 'w:pPr'), 'w:ind') is None:
            ppr_set(doc, p, 'w:ind', {'w:firstLineChars': '0'})
            n += 1
    log(f'  三级标题: 补充取消首行缩进 {n} 处')


def fix_tables(doc, body, lm):
    """正文范围内的三线表: 五号字、栏目线 1 磅、行高、表头重复、行不跨页。"""
    start, end = top_index(body, lm['ch1']), top_index(body, lm['thanks'])
    ntab = ncell = 0
    for tbl in [c for c in body.childNodes[start:end] if c.nodeType == c.ELEMENT_NODE and c.tagName == 'w:tbl']:
        borders = kid(kid(tbl, 'w:tblPr'), 'w:tblBorders')
        if borders is None or kid(borders, 'w:top') is None:
            continue          # 封面信息表等无边框表不处理
        ntab += 1
        for ri, tr in enumerate(kids(tbl, 'w:tr')):
            trpr = kid(tr, 'w:trPr')
            if trpr is None:
                trpr = mk(doc, 'w:trPr')
                tr.insertBefore(trpr, tr.firstChild)
            ordered_set(trpr, mk(doc, 'w:cantSplit', {}), TRPR_ORDER)
            ordered_set(trpr, mk(doc, 'w:trHeight', {'w:val': str(PROF.layout['row_min_height_twips']), 'w:hRule': 'atLeast'}), TRPR_ORDER)
            if ri == 0:
                ordered_set(trpr, mk(doc, 'w:tblHeader', {}), TRPR_ORDER)
            for tc in kids(tr, 'w:tc'):
                cb = kid(kid(tc, 'w:tcPr'), 'w:tcBorders')
                if cb is not None and ri == 0:
                    for b in kids(cb, 'w:bottom'):
                        if b.getAttribute('w:sz') != '8':
                            b.setAttribute('w:sz', '8')
                for p in tc.getElementsByTagName('w:p'):
                    for r in kids(p, 'w:r'):
                        if not kids(r, 'w:t'):
                            continue
                        rpr = rpr_of(doc, r)
                        ordered_set(rpr, mk(doc, 'w:sz', {'w:val': SZ_TABLE}), RPR_ORDER)
                        ordered_set(rpr, mk(doc, 'w:szCs', {'w:val': SZ_TABLE}), RPR_ORDER)
                        ncell += 1
        widths = fit_columns(tbl, PROF.layout['table_width_twips'], ptext, kids)
        log(f'  表格 {ntab}: 列宽(twips) {widths}')
    log(f'  表格: 处理三线表 {ntab} 个,设置五号字的文字 run {ncell} 个')


def fix_footers(parts):
    """页脚页码:模板把 PAGE 域放在一个「自动适应文字」的文本框里,Word 排版时按缓存的单个数字
    计算文本框(及其裁剪区)宽度,两位数页码的第二位会被裁掉。这里把页码改为页脚段落中居中的
    PAGE 域,不再使用文本框 —— 显示效果相同(居中页码),且任何页数都不会被裁。"""
    n = 0
    BS = chr(92)
    for name in list(parts):
        if not re.match(r'word/footer[0-9]+[.]xml$', name):
            continue
        x = parts[name].decode('utf-8')
        if '<w:txbxContent>' not in x or 'PAGE' not in x:
            continue
        a = x.index('<w:p ') if '<w:p ' in x else x.index('<w:p>')
        b = x.rindex('</w:p>') + len('</w:p>')
        ms = re.search(r'<w:pStyle w:val="([^"]+)"/>', x)
        ppr = '<w:pPr>' + (f'<w:pStyle w:val="{ms.group(1)}"/>' if ms else '') +             '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
        newp = ('<w:p>' + ppr +
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> PAGE  ' + BS + '* MERGEFORMAT </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                '<w:r><w:t>1</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        parts[name] = (x[:a] + newp + x[b:]).encode('utf-8')
        n += 1
    log(f'  页脚: {n} 个页脚的页码由文本框改为段落内居中域(避免两位数页码被裁)')


def fix_references(doc, ref_pars):
    """引用条目格式修正:
    当配置 refs_match_template=true 时严格按模板样式 42 排版(悬挂缩进对齐模板制表位 488 twips、
    1.2 倍行距、沿用模板两端对齐);否则使用经典左对齐悬挂 420 twips 方案。"""
    match_tpl = bool(getattr(PROF.cfg, 'refs_match_template', False))
    n_en = 0
    for p in ref_pars:
        if match_tpl:
            tabs = mk(doc, 'w:tabs')
            tabs.appendChild(mk(doc, 'w:tab', {'w:val': 'left', 'w:pos': '488'}))
            ppr = kid(p, 'w:pPr')
            if ppr is None:
                ppr = mk(doc, 'w:pPr')
                p.insertBefore(ppr, p.firstChild)
            ordered_set(ppr, tabs, PPR_ORDER)
            ppr_set(doc, p, 'w:spacing', {'w:line': '288', 'w:lineRule': 'auto'})
            ppr_set(doc, p, 'w:ind', {'w:left': '488', 'w:hanging': '488'})
            jc = kid(ppr, 'w:jc')
            if jc is not None:
                remove(jc)
        else:
            ppr_set(doc, p, 'w:ind', {'w:left': '420', 'w:hanging': '420', 'w:hangingChars': '200'})
            ppr_set(doc, p, 'w:jc', {'w:val': 'left'})
        ww = kid(kid(p, 'w:pPr'), 'w:wordWrap')
        if ww is not None:
            remove(ww)
        if not re.search('[一-鿿]', ptext(p)):      # 纯英文条目(不含汉字)
            for r in text_runs(p):
                t = run_text(r)
                t2 = t.replace('：', ': ').replace('．', '. ').rstrip()
                if t2 != t:
                    set_run_text(doc, r, t2)
                    n_en += 1
    mode = '严格按模板(悬挂488对齐制表位/1.2倍行距/两端对齐)' if match_tpl else '序号顶格/悬挂2字符/左对齐'
    log(f'  引用条目: {len(ref_pars)} 条设为{mode};英文条目标点改半角 {n_en} 条')


def fix_final_header(doc, body):
    """模板把附件(声明页)所在节的页眉文字只挂在偶数页,奇数页页眉为空;批注 C34 要求每页均有页眉。"""
    s = body.getElementsByTagName('w:sectPr')
    final = s[-1]
    refs = kids(final, 'w:headerReference')
    ev = [h for h in refs if h.getAttribute('w:type') == 'even']
    df = [h for h in refs if h.getAttribute('w:type') == 'default']
    if ev and df and ev[0].getAttribute('r:id') != df[0].getAttribute('r:id'):
        df[0].setAttribute('r:id', ev[0].getAttribute('r:id'))
        log('  页眉: 附件节奇数页页眉与偶数页一致(模板原为空)')


def fix_abstract_spacing(doc, body, lm):
    """前置节正文与首个标签行(如关键词)之间空一行,与模板一致。"""
    els = range_elements(body, lm['abstract'], lm['toc_title'])
    pars = [e for e in els if e.tagName == 'w:p']
    for i, p in enumerate(pars):
        tx = ptext(p).replace(' ', '')
        if any(tx.startswith(x) for x in PROF.front_labels if x):
            prev = pars[i - 1]
            if ptext(prev).strip() != '':
                blank = mk(doc, 'w:p')
                if kid(prev, 'w:pPr') is not None:
                    blank.appendChild(kid(prev, 'w:pPr').cloneNode(True))
                body.insertBefore(blank, p)
                log('  前置节: 首个标签行前补空行')
            break

def fix_captions_and_figures(doc, body, lm):
    start, end = top_index(body, lm['ch1']), top_index(body, lm['thanks'])
    nt = nf = 0
    els = [c for c in body.childNodes[start:end] if c.nodeType == c.ELEMENT_NODE]
    for i, e in enumerate(els):
        if e.tagName != 'w:p':
            continue
        tx = ptext(e).strip()
        if style_of(e) == PROF.styles['caption'] and tx.startswith('表'):
            ppr_set(doc, e, 'w:keepNext', {})
            ppr_set(doc, e, 'w:spacing', {'w:before': '120', 'w:after': '0', 'w:afterLines': '0'})
            nt += 1
        elif style_of(e) == PROF.styles['caption'] and tx.startswith('图'):
            ppr_set(doc, e, 'w:spacing', {'w:before': '0', 'w:beforeLines': '0', 'w:after': '120'})
            # 图片段落与题注同页
            if i > 0 and els[i - 1].tagName == 'w:p' and els[i - 1].getElementsByTagName('w:drawing'):
                ppr_set(doc, els[i - 1], 'w:keepNext', {})
            nf += 1
    log(f'  题注: 表题注 {nt} 个(段前 0.5 行),图题注 {nf} 个(段后 0.5 行)')


def fix_thanks_pagebreak(doc, body, lm):
    """后置节由模板继承的「连续分节」改为另起一页。"""
    els = range_elements(body, lm['thanks'], lm['refs'])
    for e in els:
        s = kid(kid(e, 'w:pPr'), 'w:sectPr')
        if s is not None:
            t = kid(s, 'w:type')
            if t is not None and t.getAttribute('w:val') == 'continuous':
                remove(t)
                log('  后置节: 分节由连续改为另起一页')


def strip_comments(doc, parts):
    n = 0
    for tag in ('w:commentRangeStart', 'w:commentRangeEnd'):
        for e in elements(doc, tag):
            remove(e)
            n += 1
    for e in elements(doc, 'w:commentReference'):
        r = e.parentNode
        remove(r)
        n += 1
    removed_parts = []
    for name in list(parts):
        if re.match(r'word/(comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml$', name):
            del parts[name]
            removed_parts.append(name)
    rels = parts['word/_rels/document.xml.rels'].decode('utf-8')

    def _drop(m):
        return '' if re.search(r'/(comments|commentsExtended|commentsIds|people)"', m.group(0)) else m.group(0)
    rels2 = re.sub(r'<Relationship\b[^>]*/>', _drop, rels)
    parts['word/_rels/document.xml.rels'] = rels2.encode('utf-8')
    ct = parts['[Content_Types].xml'].decode('utf-8')
    ct2 = re.sub(r'<Override\b[^>]*PartName="/word/(comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml"[^>]*/>', '', ct)
    parts['[Content_Types].xml'] = ct2.encode('utf-8')
    log(f'  批注: 删除批注锚点 {n} 处,移除部件 {len(removed_parts)} 个')


def fix_cover(doc, body, lm, subtitle):
    """封面副标题:包含档案 cover.subtitle_markers 全部文字的段落,替换为单一副标题。"""
    markers = PROF.cover_markers
    if not markers:
        return
    for el in body.childNodes:
        if el.nodeType == el.ELEMENT_NODE and el.tagName == 'w:p':
            tx = ptext(el)
            if all(m in tx for m in markers):
                runs = text_runs(el)
                set_run_text(doc, runs[0], subtitle)
                for r in runs[1:]:
                    remove(r)
                log(f'  封面: 副标题 -> {subtitle}')
                return

def fix_cover_table(doc, body, lm):
    """封面信息表(专业/学生姓名/学号/指导教师):紧包内容宽度并整表居中,
    左列右对齐保持冒号纵向对齐,右列在各自单元格内居中,去掉模板多余左右缩进。"""
    if not getattr(PROF.cfg, 'cover_center_table', False):
        return
    TBLPR_ORDER = ['w:tblStyle', 'w:tblpPr', 'w:tblOverlap', 'w:bidiVisual', 'w:tblStyleRowBandSize',
                   'w:tblStyleColBandSize', 'w:tblW', 'w:jc', 'w:tblCellSpacing', 'w:tblInd',
                   'w:tblBorders', 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook', 'w:tblCaption',
                   'w:tblDescription']
    TCPR_ORDER = ['w:cnfStyle', 'w:tcW', 'w:gridSpan', 'w:hMerge', 'w:vMerge', 'w:tcBorders',
                  'w:shd', 'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark']
    end = top_index(body, lm['abstract'])
    tbls = [c for c in body.childNodes[:end] if c.nodeType == c.ELEMENT_NODE and c.tagName == 'w:tbl']
    if not tbls:
        return
    tbl = tbls[0]
    rows = kids(tbl, 'w:tr')
    if not rows or len(kids(rows[0], 'w:tc')) != 2:
        return
    # 按三号字(16pt = 320 twips/em)估算左右列所需宽度,使视觉块整体在版心居中
    def _disp_em(s):
        return sum(1.0 if ord(ch) >= 0x2E80 else 0.52 for ch in s)
    max_l = max((_disp_em(''.join(ptext(p) for p in kids(kids(r, 'w:tc')[0], 'w:p')).strip()) for r in rows), default=5.0)
    max_r = max((_disp_em(''.join(ptext(p) for p in kids(kids(r, 'w:tc')[1], 'w:p')).strip()) for r in rows), default=8.0)
    left_w = max(2000, int(round(max_l * 320 + 360)))
    right_w = max(3100, int(round(max_r * 320 + 540)))
    total_w = min(left_w + right_w, TEXT_W_TWIPS)
    if left_w + right_w > total_w:
        right_w = total_w - left_w
    tblpr = kid(tbl, 'w:tblPr')
    if tblpr is None:
        tblpr = mk(doc, 'w:tblPr')
        tbl.insertBefore(tblpr, tbl.firstChild)
    ordered_set(tblpr, mk(doc, 'w:tblW', {'w:w': str(total_w), 'w:type': 'dxa'}), TBLPR_ORDER)
    ordered_set(tblpr, mk(doc, 'w:jc', {'w:val': 'center'}), TBLPR_ORDER)
    ordered_set(tblpr, mk(doc, 'w:tblLayout', {'w:type': 'fixed'}), TBLPR_ORDER)
    grid = kid(tbl, 'w:tblGrid')
    if grid is not None:
        for gc, w in zip(kids(grid, 'w:gridCol'), (left_w, right_w)):
            gc.setAttribute('w:w', str(w))
    for tr in rows:
        tcs = kids(tr, 'w:tc')
        for ci, (tc, w) in enumerate(zip(tcs, (left_w, right_w))):
            tcpr = kid(tc, 'w:tcPr')
            if tcpr is None:
                tcpr = mk(doc, 'w:tcPr')
                tc.insertBefore(tcpr, tc.firstChild)
            ordered_set(tcpr, mk(doc, 'w:tcW', {'w:w': str(w), 'w:type': 'dxa'}), TCPR_ORDER)
            ordered_set(tcpr, mk(doc, 'w:vAlign', {'w:val': 'center'}), TCPR_ORDER)
            for p in kids(tc, 'w:p'):
                ww = kid(kid(p, 'w:pPr'), 'w:wordWrap')
                if ww is not None:
                    remove(ww)
                ppr_set(doc, p, 'w:ind', {'w:firstLine': '0', 'w:firstLineChars': '0'})
                ppr_set(doc, p, 'w:jc', {'w:val': 'right' if ci == 0 else 'center'})
    log(f'  封面信息表: 居中紧包总宽 {total_w} twips (左列 {left_w} 右对齐冒号,右列 {right_w} 居中)')


def delete_empty_sections(doc, body, lm):
    """档案 optional_sections 列出的地标若只有标题(无正文),整节删除。"""
    for key in PROF.optional_sections:
        h = lm.get(key)
        if h is None:
            continue
        nxt = h.nextSibling
        while nxt is not None and nxt.nodeType != nxt.ELEMENT_NODE:
            nxt = nxt.nextSibling
        has_body = False
        while nxt is not None and not (nxt.nodeType == nxt.ELEMENT_NODE and kid(kid(nxt, 'w:pPr'), 'w:sectPr') is not None):
            if nxt.nodeType == nxt.ELEMENT_NODE and ptext(nxt).strip():
                has_body = True
            nxt = nxt.nextSibling
        if has_body or nxt is None:
            log(f'  {key}: 已有正文内容,保留')
            continue
        remove(h)
        remove(nxt)
        log(f'  {key}: 仅有标题,删除该节')

def insert_thanks(doc, body, lm, thanks_paras):
    h = lm['thanks']
    # 以一个已有正文段落为模板克隆格式
    model = None                      # 以第 1 章第一个正文段落为格式模板(首行缩进 2 字符、小四、1.2 倍行距)
    started = False
    for el in body.childNodes:
        if el is lm['ch1']:
            started = True
            continue
        if not started or el.nodeType != el.ELEMENT_NODE or el.tagName != 'w:p':
            continue
        if style_of(el) == '' and ptext(el).strip() and kid(kid(el, 'w:pPr'), 'w:ind') is not None:
            model = el
            break
    if model is None:
        raise RuntimeError('未找到可作为后置节正文的格式模板段落')
    anchor = h
    for t in thanks_paras:
        p = model.cloneNode(deep=True)
        runs = text_runs(p)
        for r in list(p.childNodes):
            if r.nodeType == r.ELEMENT_NODE and r.tagName in ('w:r', 'w:bookmarkStart', 'w:bookmarkEnd', 'w:hyperlink'):
                p.removeChild(r)
        r = runs[0].cloneNode(deep=True)
        rpr = kid(r, 'w:rPr')
        for c in list(rpr.childNodes):
            if c.nodeType == c.ELEMENT_NODE and c.tagName in ('w:vertAlign', 'w:b', 'w:bCs'):
                rpr.removeChild(c)
        set_run_text(doc, r, t)
        p.appendChild(r)
        body.insertBefore(p, anchor.nextSibling)
        anchor = p
    log(f'  后置节: 插入正文 {len(thanks_paras)} 段')


def fix_list_lt(doc):
    n = 0
    for t in elements(doc, 'w:t'):
        if t.firstChild is not None and ('&lt;' in t.firstChild.data or '&gt;' in t.firstChild.data or '&amp;' in t.firstChild.data):
            before = t.firstChild.data
            t.firstChild.data = before.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
            log(f'  文本: 修正重复转义 "{before}" -> "{t.firstChild.data}"')
            n += 1
    return n


# ---------------------------------------------------------------- 3. 标点与引用

def punct_edits(full, protected=None):
    """对段落全文计算单字符替换 {位置: 新字符}。protected 为受保护索引集合(如行内代码)。"""
    n = len(full)
    ed = {}
    prot = protected or set()

    def cj(ch):
        return bool(ch) and bool(CJK_RE.match(ch))

    def prev(i):
        return full[i - 1] if i > 0 else ''

    def nxt(i):
        return full[i + 1] if i < n - 1 else ''

    skip = set(prot)
    for m in re.finditer(r'"\\0asm"', full):
        skip.update({m.start(), m.end() - 1})
    opening = True
    for i, ch in enumerate(full):
        if ch == '"' and i not in skip:
            ed[i] = '\u201c' if opening else '\u201d'
            opening = not opening
    stack = []
    for i, ch in enumerate(full):
        if i in prot:
            continue
        if ch == '(':
            stack.append(i)
        elif ch == ')' and stack:
            j = stack.pop()
            if j == 0 or cj(prev(j)) or cj(nxt(i)) or any(cj(c) for c in full[j + 1:i]):
                ed[j], ed[i] = '\uff08', '\uff09'
    for i, ch in enumerate(full):
        if i in prot:
            continue
        a, b = prev(i), nxt(i)
        if ch in ',;':
            if cj(a) or cj(b) or (a and a in ')]%]'):
                ed[i] = '\uff0c' if ch == ',' else '\uff1b'
        elif ch == ':':
            if a.isalnum() and (b.isalnum() or b == '/'):
                m = re.match(r'[^\s\u3000-\u303f\uff00-\uffef]+', full[i + 1:])
                if b == '/' or (m and '@' in m.group(0)):
                    continue
            if cj(a) or cj(b) or (a.isalnum() and b.isalnum()):
                ed[i] = '\uff1a'
    return ed


def apply_punct(doc, p):
    runs = text_runs(p)
    if not runs:
        return 0
    texts = [run_text(r) for r in runs]
    protected = set()
    pos = 0
    for r, t in zip(runs, texts):
        if is_code_run(r):
            protected.update(range(pos, pos + len(t)))
        pos += len(t)
    full = ''.join(texts)
    ed = punct_edits(full, protected=protected)
    if not ed:
        return 0
    pos = 0
    n = 0
    for r, t in zip(runs, texts):
        if is_code_run(r):
            pos += len(t)
            continue
        s = list(t)
        for k in range(len(t)):
            if pos + k in ed:
                s[k] = ed[pos + k]
                n += 1
        if ''.join(s) != t:
            set_run_text(doc, r, ''.join(s))
        pos += len(t)
    return n


def merge_cite_runs(doc, p):
    """[3][4] -> [3,4](相邻的上标引用 run 合并)。"""
    n = 0
    while True:
        runs = text_runs(p)
        done = True
        for a, b in zip(runs, runs[1:]):
            if is_cite_run(a) and is_cite_run(b):
                nums = sorted(set(cite_nums(run_text(a)) + cite_nums(run_text(b))))
                set_run_text(doc, a, '[' + ','.join(map(str, nums)) + ']')
                remove(b)
                n += 1
                done = False
                break
        if done:
            return n


# ---------------------------------------------------------------- 4. 目录域结构

def restructure_toc(doc, body, lm):
    """占位目录整理成模板的标准结构:
       首条目段落 = [begin][TOC 指令][separate] + 条目内容;末条目段落末尾 = [end];删除提示行。"""
    a = lm['toc_field']
    siblings = [c for c in body.childNodes if c.nodeType == c.ELEMENT_NODE]
    i = siblings.index(a)
    entries, tail = [], None
    for c in siblings[i + 1:]:
        fc = [f for f in c.getElementsByTagName('w:fldChar') if f.getAttribute('w:fldCharType') == 'end' and not text_runs(c)]
        if c.tagName == 'w:p' and style_of(c) in tuple(PROF.styles['toc_entries']):
            entries.append(c)
        elif c.tagName == 'w:p' and fc:
            tail = c
            break
        elif c.tagName == 'w:p' and kid(kid(c, 'w:pPr'), 'w:sectPr') is None:
            remove(c)          # 提示行等
        else:
            break
    if not entries or tail is None:
        raise RuntimeError('目录占位结构与预期不符')
    first = entries[0]
    head_runs = [r for r in kids(a, 'w:r')]
    ref = first.firstChild
    if ref is not None and ref.nodeType == ref.ELEMENT_NODE and ref.tagName == 'w:pPr':
        ref = ref.nextSibling
    for r in head_runs:
        first.insertBefore(r, ref)
    last = entries[-1]
    end_run = mk(doc, 'w:r')
    end_run.appendChild(mk(doc, 'w:fldChar', {'w:fldCharType': 'end'}))
    last.appendChild(end_run)
    remove(a)
    remove(tail)
    log(f'  目录: 整理为模板结构,占位条目 {len(entries)} 条')


# ---------------------------------------------------------------- 5. 图片

def png_size(data):
    if data[:8] == b'\x89PNG\r\n\x1a\n':
        w, h = struct.unpack('>II', data[16:24])
        return w, h
    raise ValueError('仅支持 PNG')


def replace_figures(doc, parts, fig_dir):
    rels = parts['word/_rels/document.xml.rels'].decode('utf-8')
    rid2target = {}
    for m in re.finditer(r'<Relationship\b[^>]*/>', rels):
        i = re.search(r'Id="([^"]+)"', m.group(0))
        t = re.search(r'Target="([^"]+)"', m.group(0))
        if i and t:
            rid2target[i.group(1)] = t.group(1)
    n = 0
    for blip in elements(doc, 'a:blip'):
        tgt = rid2target.get(blip.getAttribute('r:embed'))
        if not tgt:
            continue
        base = Path(tgt).name                 # 文档内文件名可能带前缀(如 demo-fig-1.png)
        cands = [f for f in sorted(Path(fig_dir).iterdir()) if base == f.name or base.endswith('-' + f.name)]
        if not cands:
            continue
        new = cands[0]
        data = new.read_bytes()
        w, h = png_size(data)
        cx = TEXT_W_TWIPS * EMU_PER_TWIP
        cy = round(cx * h / w)
        d = blip
        while d is not None and d.tagName != 'w:drawing':
            d = d.parentNode
        for e in d.getElementsByTagName('wp:extent') + d.getElementsByTagName('a:ext'):
            e.setAttribute('cx', str(cx))
            e.setAttribute('cy', str(cy))
        parts['word/' + tgt.lstrip('/')] = data
        n += 1
        log(f'  图片: {Path(tgt).name} -> {w}x{h}px, 版心通栏 {cx}x{cy} EMU')
    return n


# ---------------------------------------------------------------- 主流程

def _polish_generic(doc, body, parts, names, dst, env, *, figs=None, keep_update_fields=False):
    """通用模式(无固定论文分节模板)的轻量排版优化:表格列宽自适应、可选标点规整、图片替换。"""
    log('[1] 通用排版优化')
    ntab = 0
    tbl_w = env.layout['table_width_twips']
    for tbl in [c for c in body.childNodes if c.nodeType == c.ELEMENT_NODE and c.tagName == 'w:tbl']:
        rows = kids(tbl, 'w:tr')
        if not rows:
            continue
        ntab += 1
        widths = fit_columns(tbl, tbl_w, ptext, kids)
        log(f'  表格 {ntab}: 列宽(twips) {widths}')
    log(f'  表格: 处理 {ntab} 个')

    fix_list_lt(doc)

    do_punct = bool(getattr(env.cfg, 'punct_normalize', True))
    npunct = nmerge = nwd = 0
    for p in body.getElementsByTagName('w:p'):
        if is_code_para(p):
            continue
        nmerge += merge_cite_runs(doc, p)
        if do_punct and style_of(p) not in ('TOC1', 'TOC2', 'TOC3', 'ReferenceItem'):
            npunct += apply_punct(doc, p)
        wc = kid(kid(p, 'w:pPr'), 'w:widowControl')
        if wc is None:
            ppr_set(doc, p, 'w:widowControl', {})
            nwd += 1
    log(f'  正文: 标点规整 {npunct} 处(开启={do_punct}); 引用合并 {nmerge} 处; 孤行控制 {nwd} 段')

    if figs:
        replace_figures(doc, parts, figs)

    log('[2] 写出')
    settings = parts['word/settings.xml'].decode('utf-8')
    if keep_update_fields or getattr(env.cfg, 'toc', False):
        if 'updateFields' not in settings:
            settings = settings.replace('</w:settings>', '<w:updateFields w:val="true"/></w:settings>')
    else:
        settings = re.sub(r'<w:updateFields\b[^>]*/>', '', settings)
    parts['word/settings.xml'] = settings.encode('utf-8')
    xml = doc.documentElement.toxml()
    parts['word/document.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml).encode('utf-8')
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in names:
            if n in parts and not n.endswith('/'):
                z.writestr(n, parts[n])
    log(f'完成: {dst}')


def polish(src, dst, env, *, figs=None, thanks=None, subtitle='',
           renumber_refs=True, keep_update_fields=False):
    """排版修正主流程:src → dst。env 为 config.Env(模板档案 + 文档配置)。"""
    set_profile(env)
    if Path(src).resolve() == Path(dst).resolve():
        sys.exit('输出不能覆盖输入')
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        parts = {n: z.read(n) for n in names}
    doc = minidom.parseString(parts['word/document.xml'])
    body = kid(doc.documentElement, 'w:body')
    if getattr(env, 'mode', 'sectioned') == 'generic':
        return _polish_generic(doc, body, parts, names, dst, env,
                               figs=figs, keep_update_fields=keep_update_fields)
    lm = find_landmarks(body)
    for k in ('abstract', 'toc_title', 'toc_field', 'ch1', 'thanks', 'refs'):
        if k not in lm:
            sys.exit(f'未找到文档关键位置: {k}')

    log('[1] 结构')
    fix_body_header(doc, body, lm)
    fix_h3_indent(doc, body)
    fix_tables(doc, body, lm)
    fix_abstract_spacing(doc, body, lm)
    fix_captions_and_figures(doc, body, lm)
    fix_thanks_pagebreak(doc, body, lm)
    strip_comments(doc, parts)
    fix_cover(doc, body, lm, subtitle)
    fix_cover_table(doc, body, lm)
    delete_empty_sections(doc, body, lm)
    fix_list_lt(doc)
    restructure_toc(doc, body, lm)
    fix_final_header(doc, body)

    log('[2] 标点与引用')
    body_els = range_elements(body, lm['ch1'], lm['thanks'])
    body_pars = paras_in(body_els)
    abs_pars = [e for e in range_elements(body, lm['abstract'], lm['toc_title']) if e.tagName == 'w:p']
    thanks_pars = [e for e in range_elements(body, lm['thanks'], lm['refs']) if e.tagName == 'w:p']
    scope = abs_pars + body_pars + thanks_pars
    npunct = nmerge = nww = nwd = 0
    for p in scope:
        if is_code_para(p):
            continue
        nmerge += merge_cite_runs(doc, p)
        npunct += apply_punct(doc, p)
        # 模板段落的 w:wordWrap=0 即「允许西文在单词中间换行」,会把外文单词从词中间断开;
        # 正文、题注与表格单元格关闭该选项(代码保留);模板正文样式还关闭了孤行控制,这里打开,避免段尾单行成页
        if style_of(p) in ('', PROF.styles['caption']):
            ww = kid(kid(p, 'w:pPr'), 'w:wordWrap')
            if ww is not None:
                remove(ww)
                nww += 1
            wc = kid(kid(p, 'w:pPr'), 'w:widowControl')
            if wc is None:
                ppr_set(doc, p, 'w:widowControl', {})
                nwd += 1
    log(f'  标点: 改全角/弯引号 {npunct} 处;引用组合并 {nmerge} 处;关闭西文词内换行 {nww} 段;打开孤行控制 {nwd} 段')

    order = []
    for p in body_pars:
        if is_code_para(p):
            continue
        for r in text_runs(p):
            if is_cite_run(r):
                for k in cite_nums(run_text(r)):
                    if k not in order:
                        order.append(k)
    ref_pars = [e for e in range_elements(body, lm['refs'], lm['annex']) if e.tagName == 'w:p' and style_of(e) == PROF.styles['refs']]
    nref = len(ref_pars)
    uncited = [k for k in range(1, nref + 1) if k not in order]
    bad = [k for k in order if k > nref]
    if bad:
        log(f'  引用: 警告 文中引用了不存在的文献号 {bad}')
    mapping = {old: new for new, old in enumerate(order, 1)}
    log(f'  引用: 首次出现顺序 {order};未被引用 {uncited}')
    if renumber_refs:
        for p in body_pars:
            for r in text_runs(p):
                if is_cite_run(r):
                    nums = sorted({mapping.get(k, k) for k in cite_nums(run_text(r))})
                    set_run_text(doc, r, '[' + ','.join(map(str, nums)) + ']')
        new_order = order + uncited
        if new_order != list(range(1, nref + 1)):
            anchor = lm['refs']
            for old in new_order:
                node = ref_pars[old - 1]
                nxt = anchor.nextSibling
                if node is not nxt:
                    body.insertBefore(node, nxt)
                anchor = node
            log('  引用条目: 已按首次引用顺序重排')
        full = {old: new for new, old in enumerate(order + uncited, 1)}
        log('  编号映射(旧->新): ' + ' '.join(f'{o}->{full[o]}' for o in sorted(full)) + '  (未引用者排最后)')
    fix_references(doc, ref_pars)

    if thanks:
        paras = [t.strip() for t in Path(thanks).read_text(encoding='utf-8').split('\n') if t.strip()]
        if paras:
            insert_thanks(doc, body, lm, paras)

    if figs:
        replace_figures(doc, parts, figs)

    log('[3] 写出')
    fix_footers(parts)
    # 构建脚本追加了 <Default Extension="jpg" ...>,而模板已有等价的 "JPG" 声明(扩展名不区分大小写),
    # 重复声明会让 Word 判定文件损坏 —— 保留模板原有写法,删除与之重复的声明
    ct = parts['[Content_Types].xml'].decode('utf-8')
    pat = re.compile(r'<Default Extension="([^"]+)"[^>]*/>')
    seen = set()
    for m in reversed(list(pat.finditer(ct))):
        k = m.group(1).lower()
        if k in seen:
            ct = ct[:m.start()] + ct[m.end():]
            log(f'  包: [Content_Types].xml 删除重复声明的扩展名 {m.group(1)}(Word 要求扩展名唯一)')
        seen.add(k)
    parts['[Content_Types].xml'] = ct.encode('utf-8')
    settings = parts['word/settings.xml'].decode('utf-8')
    if keep_update_fields:
        # 保留「打开时更新域」:由使用者在 Word 中打开后确认更新目录(未经过 Word 后台刷新时使用)
        settings = re.sub(r'<w:updateFields\b[^>]*/>', '', settings).replace(
            '<w:compat>', '<w:updateFields w:val="true"/><w:compat>', 1)
    else:
        settings = re.sub(r'<w:updateFields\b[^>]*/>', '', settings)
    parts['word/settings.xml'] = settings.encode('utf-8')
    xml = doc.documentElement.toxml()
    parts['word/document.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml).encode('utf-8')
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in names:
            if n in parts and not n.endswith('/'):
                z.writestr(n, parts[n])
    log(f'完成: {dst}')

