"""check.py — md2docx 第四步(自动抽查)。

对 finalize 导出的 PDF 做文本层抽查:
  1. 无「图待补」占位框(缺少的图片都已补齐);
  2. 目录条目的页码与正文实际页一致(按每页页脚的印刷页码定位);
  3. 无目录占位提示行(说明目录已在 Word 中刷新)。
依赖 Poppler 的 pdftotext(需在 PATH 或用 --pdftotext 指定)。发现问题以非零
退出码结束,便于流水线自动拦截。
"""

import re
import subprocess
import sys
from pathlib import Path


def _to_text(pdf: Path, pdftotext: str) -> str:
    out = Path(pdf).with_suffix('.check.txt')
    subprocess.run([pdftotext, '-layout', str(pdf), str(out)], check=True,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return out.read_text(encoding='utf-8', errors='replace')


def _norm(s: str) -> str:
    return re.sub(r'\s+', '', s)


def check(pdf, doc_dir=None, pdftotext='pdftotext'):
    pdf = Path(pdf)
    txt = _to_text(pdf, pdftotext)
    pages = txt.split('\x0c')
    fails = []

    # 1) 缺图占位框
    ph = [i for i, p in enumerate(pages, 1) if '图待补' in p]
    if ph:
        fails.append(f'仍有缺图占位框(第 {ph} 页)')

    # 2) 目录占位提示行(未在 Word 中刷新过目录)
    ph2 = [i for i, p in enumerate(pages, 1) if '更新域' in p and '刷新目录' in p]
    if ph2:
        fails.append(f'目录仍是未刷新的占位(第 {ph2} 页)')

    # 3) 页脚印刷页码 -> 物理页 映射
    printed = {}
    for i, p in enumerate(pages, 1):
        ls = [l.strip() for l in p.splitlines() if l.strip()]
        if ls and re.fullmatch(r'[0-9]+|[IVXLC]+', ls[-1]):
            printed.setdefault(ls[-1].upper(), []).append(i)

    # 4) 目录条目与实际页比对(跳过目录自身页)
    toc_pages = set()
    for i, p in enumerate(pages, 1):
        hits = [l for l in p.splitlines() if re.search(r'\.{6,}\s*[0-9IVXLC]+\s*$', l.strip())]
        if len(hits) >= 3:
            toc_pages.add(i)
    checked = 0
    for i, p in enumerate(pages, 1):
        if i not in toc_pages:
            continue
        for l in p.splitlines():
            m = re.match(r'^(.+?)\.{6,}\s*([0-9IVXLC]+)\s*$', l.strip())
            if not m:
                continue
            title, pg = _norm(m.group(1)).rstrip('.'), m.group(2).upper()
            bodies = [x for x in printed.get(pg, []) if x not in toc_pages]
            if not bodies:
                continue
            # 正文标题的编号来自 Word 自动编号,pdftotext 可能将其与标题文本分离导出,
            # 因此剥离编号后只按标题文本匹配
            title_text = re.sub(r'^[0-9.]+', '', title)
            ok = any(title_text and title_text in _norm(pages[b - 1]) for b in bodies)
            checked += 1
            if not ok:
                fails.append(f'目录条目「{title}」标注页 {pg},但该页未见此标题')

    print(f'抽查完成: PDF {len([p for p in pages if p.strip()])} 页(含空白), '
          f'目录条目比对 {checked} 条, 发现问题 {len(fails)} 个')
    for f in fails:
        print('  [FAIL]', f)
    if fails:
        sys.exit(1)


def main():
    import argparse
    ap = argparse.ArgumentParser(description='对 finalize 输出的 PDF 做自动抽查')
    ap.add_argument('pdf')
    ap.add_argument('--doc-dir', help='文档目录(预留,当前校验不依赖)')
    ap.add_argument('--pdftotext', default='pdftotext', help='pdftotext 可执行文件路径')
    args = ap.parse_args()
    check(args.pdf, args.doc_dir, args.pdftotext)


if __name__ == '__main__':
    main()
