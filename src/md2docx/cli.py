"""md2docx 命令行入口。

子命令与流水线一一对应:
    build    Markdown + 模板 -> 草稿 DOCX
    polish   草稿 -> 排版合规 DOCX
    finalize 成稿 -> 更新域/目录 + PDF(Windows + Word)
    check    最终 PDF 自动抽查
    all      按顺序执行以上四步
"""

import argparse
import sys
from pathlib import Path

from .config import DocConfig, Env, Profile, resolve_profile


def _prepare(args):
    """解析文档目录配置与 CLI 覆盖项,返回 (doc_dir, cfg, env, 路径字典)。"""
    doc_dir = Path(args.doc_dir).resolve()
    if not doc_dir.is_dir():
        sys.exit(f'文档目录不存在: {doc_dir}')
    cfg = DocConfig.load(doc_dir)
    for k in ('template', 'profile', 'out_name', 'out_dir', 'subtitle'):
        v = getattr(args, k, None)
        if v:
            setattr(cfg, k, v)
    prof = resolve_profile(getattr(cfg, 'profile', None), doc_dir)
    env = Env(prof, cfg)
    out_dir = Path(getattr(cfg, 'out_dir', 'dist') or 'dist')
    if not out_dir.is_absolute():
        out_dir = doc_dir / out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    return doc_dir, cfg, env, out_dir


def cmd_build(args):
    from .build import build
    doc_dir, cfg, env, out_dir = _prepare(args)
    template = Path(getattr(cfg, 'template', '') or '')
    if not template.is_absolute():
        template = doc_dir / template
    if not template.exists():
        sys.exit(f'模板不存在: {template}')
    out = Path(args.out) if args.out else out_dir / getattr(cfg, 'out_name', 'document.docx')
    if not out.is_absolute():
        out = doc_dir / out
    out.parent.mkdir(parents=True, exist_ok=True)
    build(doc_dir, template, out, env.prof, env.cfg)
    print(f'build 产物: {out}')


def cmd_polish(args):
    from .polish import polish
    doc_dir, cfg, env, out_dir = _prepare(args)
    src = Path(args.src) if args.src else out_dir / getattr(cfg, 'out_name', 'document.docx')
    if not src.is_absolute():
        src = doc_dir / src
    dst = Path(args.out) if args.out else out_dir / 'polished.docx'
    polish(src, dst, env, figs=args.figs, thanks=args.thanks,
           subtitle=getattr(cfg, 'subtitle', ''), renumber_refs=not args.no_renumber_refs,
           keep_update_fields=args.keep_update_fields)
    print(f'polish 产物: {dst}')


def cmd_finalize(args):
    from .finalize import finalize
    doc_dir, cfg, env, out_dir = _prepare(args)
    src = Path(args.src) if args.src else out_dir / 'polished.docx'
    if not src.is_absolute():
        src = doc_dir / src
    dst = Path(args.out) if args.out else out_dir / getattr(cfg, 'out_name', 'document.docx')
    pdf = Path(args.pdf) if args.pdf else out_dir / (Path(dst).stem + '.pdf')
    report = out_dir / 'pagebreak_report.md' if getattr(cfg, 'pagebreak_report', False) else None
    finalize(src, dst, pdf, report_path=report)
    print(f'finalize 产物: {dst} / {pdf}' + (f' / {report}' if report else ''))


def cmd_check(args):
    from .check import check
    doc_dir, cfg, env, out_dir = _prepare(args)
    pdf = Path(args.pdf) if args.pdf else out_dir / (Path(getattr(cfg, 'out_name', 'document.docx')).stem + '.pdf')
    if not pdf.is_absolute():
        pdf = doc_dir / pdf
    check(pdf, doc_dir, args.pdftotext)


def cmd_all(args):
    doc_dir, cfg, env, out_dir = _prepare(args)
    out_name = getattr(cfg, 'out_name', 'document.docx')
    ns = argparse.Namespace(doc_dir=str(doc_dir), src=None, out=None, pdf=None, figs=None,
                            thanks=None, no_renumber_refs=False, keep_update_fields=False,
                            pdftotext=getattr(args, 'pdftotext', 'pdftotext'))
    for step in (cmd_build, cmd_polish, cmd_finalize, cmd_check):
        step(ns)
    print(f'all 完成: {out_dir / out_name} 与同名 PDF')


def main():
    ap = argparse.ArgumentParser(prog='md2docx', description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='cmd', required=True)

    common = argparse.ArgumentParser(add_help=False)
    common.add_argument('--doc-dir', default='.', help='内容文档目录(含 meta/分篇 md/figures)')
    common.add_argument('--template', help='目标模板 docx(覆盖 doc.toml)')
    common.add_argument('--profile', help='模板档案(名称或路径,覆盖 doc.toml)')
    common.add_argument('--out-dir', help='输出目录(覆盖 doc.toml,默认 dist)')
    common.add_argument('--out-name', help='输出文件名(覆盖 doc.toml,默认 document.docx)')
    common.add_argument('--subtitle', default=None, help='封面副标题(覆盖 doc.toml)')

    p = sub.add_parser('build', parents=[common], help='Markdown + 模板 -> 草稿 DOCX')
    p.add_argument('-o', '--out', help='草稿 docx 输出路径')
    p.set_defaults(func=cmd_build)

    p = sub.add_parser('polish', parents=[common], help='草稿 -> 排版合规 DOCX')
    p.add_argument('--src', help='草稿 docx(默认 build 产物)')
    p.add_argument('-o', '--out', help='输出路径(默认 polished.docx)')
    p.add_argument('--figs', help='用该目录中的同名图片替换插图并按版心宽设置尺寸')
    p.add_argument('--thanks', help='空白节的正文文本文件(空行分段)')
    p.add_argument('--no-renumber-refs', action='store_true', help='不按首次引用顺序重排引用条目')
    p.add_argument('--keep-update-fields', action='store_true', help='保留「打开时更新域」标志')
    p.set_defaults(func=cmd_polish)

    p = sub.add_parser('finalize', parents=[common], help='更新域/目录并导出 PDF(Windows + Word)')
    p.add_argument('--src', help='polish 产物(默认 polished.docx)')
    p.add_argument('-o', '--out', help='最终 docx 路径')
    p.add_argument('--pdf', help='导出 PDF 路径(默认与 docx 同名)')
    p.set_defaults(func=cmd_finalize)

    p = sub.add_parser('check', parents=[common], help='最终 PDF 自动抽查')
    p.add_argument('pdf', nargs='?', help='最终 PDF 路径')
    p.add_argument('--pdftotext', default='pdftotext')
    p.set_defaults(func=cmd_check)

    p = sub.add_parser('all', parents=[common], help='按顺序执行 build → polish → finalize → check')
    p.add_argument('--pdftotext', default='pdftotext')
    p.set_defaults(func=cmd_all)

    args = ap.parse_args()
    args.func(args)


if __name__ == '__main__':
    main()
