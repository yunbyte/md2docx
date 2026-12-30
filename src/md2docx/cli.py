"""md2docx 命令行入口。

子命令与流水线一一对应:
    convert  单文件或目录一步转为成稿 DOCX (build + polish,可选 --pdf)
    build    Markdown (+ 可选模板/预设) -> 草稿 DOCX
    polish   草稿 -> 排版合规 DOCX
    finalize 成稿 -> 更新域/目录 + PDF(Windows + Word)
    check    最终 PDF 自动抽查
    all      按顺序执行流水线(论文模式执行四步;通用模式执行 build+polish,按需 finalize)
"""

import argparse
import platform
import shutil
import sys
import tempfile
from pathlib import Path

from .config import DocConfig, Env, resolve_profile
from .presets import PRESETS


def _prepare(args):
    """解析输入路径(单文件或文档目录)、配置与 CLI 覆盖项,返回 (doc_dir, cfg, env, out_dir)。"""
    raw_input = getattr(args, 'input', None) or getattr(args, 'doc_dir', '.')
    p = Path(raw_input).resolve()
    source_file = None
    if p.is_file():
        source_file = p
        doc_dir = p.parent
    elif p.is_dir():
        doc_dir = p
    else:
        sys.exit(f'输入路径不存在: {p}')

    cfg = DocConfig.load(doc_dir, source_file=source_file)
    overrides = {}
    for k in ('mode', 'preset', 'template', 'reference_doc', 'profile', 'out_name', 'out_dir', 'subtitle'):
        v = getattr(args, k, None)
        if v:
            overrides[k] = v
    cfg.apply_overrides(overrides)

    # Resolve reference_doc path when set, and align Env content width to it
    ref_doc_path = None
    if cfg.mode == 'generic' and getattr(cfg, 'reference_doc', ''):
        cand = Path(cfg.reference_doc)
        if not cand.is_absolute():
            if cand.exists():
                cand = cand.resolve()
            else:
                cand = (doc_dir / cand).resolve()
        if not cand.exists():
            sys.exit(f'参考模板不存在: {cand}')
        ref_doc_path = cand
        cfg.reference_doc_path = ref_doc_path
    else:
        cfg.reference_doc_path = None

    prof = resolve_profile(getattr(cfg, 'profile', None), doc_dir) if cfg.mode == 'sectioned' else None
    env = Env(prof, cfg)
    if ref_doc_path is not None:
        from .generic import _inspect_reference_doc
        info = _inspect_reference_doc(ref_doc_path)
        if info['content_w']:
            env.layout['content_width_twips'] = info['content_w']
            env.layout['table_width_twips'] = info['content_w']
    out_dir = Path(getattr(cfg, 'out_dir', 'dist') or 'dist')
    if not out_dir.is_absolute():
        out_dir = doc_dir / out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    return doc_dir, cfg, env, out_dir


def cmd_build(args):
    doc_dir, cfg, env, out_dir = _prepare(args)
    out = Path(args.out) if args.out else out_dir / getattr(cfg, 'out_name', 'document.docx')
    if not out.is_absolute():
        out = doc_dir / out
    out.parent.mkdir(parents=True, exist_ok=True)
    if cfg.mode == 'generic':
        from .generic import build_generic
        build_generic(doc_dir, out, cfg, reference_doc=getattr(cfg, 'reference_doc_path', None))
    else:
        from .build import build
        template = Path(getattr(cfg, 'template', '') or '')
        if not template.is_absolute():
            template = doc_dir / template
        if not template.exists():
            sys.exit(f'模板不存在: {template}')
        build(doc_dir, template, out, env.prof, env.cfg)
    print(f'build 产物: {out}')


def cmd_polish(args):
    from .polish import polish
    doc_dir, cfg, env, out_dir = _prepare(args)
    src = Path(args.src) if args.src else out_dir / getattr(cfg, 'out_name', 'document.docx')
    if not src.is_absolute():
        src = doc_dir / src
    dst = Path(args.out) if args.out else out_dir / 'polished.docx'
    if not dst.is_absolute():
        dst = doc_dir / dst
    polish(src, dst, env, figs=args.figs, thanks=args.thanks,
           subtitle=getattr(cfg, 'subtitle', ''), renumber_refs=not args.no_renumber_refs,
           keep_update_fields=args.keep_update_fields)
    print(f'polish 产物: {dst}')


def _resolve_pdf_target(args, cfg, doc_dir: Path, dst: Path) -> Path | None:
    """Resolve optional PDF output path from CLI (--pdf / --no-pdf) and doc.toml (export_pdf)."""
    if getattr(args, 'no_pdf', False):
        return None
    pdf_arg = getattr(args, 'pdf', None)
    if pdf_arg == '__auto__':
        return dst.with_suffix('.pdf')
    if pdf_arg:
        p = Path(pdf_arg)
        return p if p.is_absolute() else (doc_dir / p)
    if getattr(cfg, 'export_pdf', False):
        return dst.with_suffix('.pdf')
    return None


def cmd_finalize(args):
    from .finalize import finalize
    doc_dir, cfg, env, out_dir = _prepare(args)
    src = Path(args.src) if args.src else out_dir / 'polished.docx'
    if not src.is_absolute():
        src = doc_dir / src
    dst = Path(args.out) if args.out else out_dir / getattr(cfg, 'out_name', 'document.docx')
    if not dst.is_absolute():
        dst = doc_dir / dst
    pdf = _resolve_pdf_target(args, cfg, doc_dir, dst)
    report = out_dir / 'pagebreak_report.md' if getattr(cfg, 'pagebreak_report', False) else None
    finalize(src, dst, pdf, report_path=report)
    parts = [str(dst)] + ([str(pdf)] if pdf else []) + ([str(report)] if report else [])
    print('finalize 产物: ' + ' / '.join(parts))


def cmd_check(args):
    from .check import check
    raw_in = getattr(args, 'input', None)
    if raw_in and str(raw_in).lower().endswith('.pdf'):
        pdf = Path(raw_in).resolve()
        check(pdf, pdf.parent, args.pdftotext)
        return
    doc_dir, cfg, env, out_dir = _prepare(args)
    pdf = Path(args.pdf) if args.pdf else out_dir / (Path(getattr(cfg, 'out_name', 'document.docx')).stem + '.pdf')
    if not pdf.is_absolute():
        pdf = doc_dir / pdf
    check(pdf, doc_dir, args.pdftotext)


def cmd_convert(args):
    """一步转换:通用文档或单文件直接 build + polish 输出成稿 DOCX,可选导出 PDF。"""
    from .generic import build_generic
    from .polish import polish
    doc_dir, cfg, env, out_dir = _prepare(args)
    out = Path(args.out) if args.out else out_dir / getattr(cfg, 'out_name', 'document.docx')
    if not out.is_absolute():
        out = doc_dir / out
    out.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix='md2docx_') as td:
        draft = Path(td) / 'draft.docx'
        polished = Path(td) / 'polished.docx'
        if cfg.mode == 'generic':
            build_generic(doc_dir, draft, cfg, reference_doc=getattr(cfg, 'reference_doc_path', None))
        else:
            from .build import build
            template = Path(getattr(cfg, 'template', '') or '')
            if not template.is_absolute():
                template = doc_dir / template
            if not template.exists():
                sys.exit(f'模板不存在: {template}')
            build(doc_dir, template, draft, env.prof, env.cfg)
        polish(draft, polished, env, subtitle=getattr(cfg, 'subtitle', ''),
               keep_update_fields=bool(getattr(cfg, 'toc', False)))
        pdf = _resolve_pdf_target(args, cfg, doc_dir, out)
        need_word = (pdf is not None) or (getattr(cfg, 'toc', False) and platform.system() == 'Windows' and getattr(args, 'update_fields', False))
        if need_word:
            from .finalize import finalize
            report = out.parent / 'pagebreak_report.md' if getattr(cfg, 'pagebreak_report', False) else None
            finalize(polished, out, pdf, report_path=report)
            print(f'convert 完成: {out}' + (f' / {pdf}' if pdf else ''))
        else:
            shutil.copyfile(polished, out)
            print(f'convert 完成: {out}')


def cmd_all(args):
    doc_dir, cfg, env, out_dir = _prepare(args)
    out_name = getattr(cfg, 'out_name', 'document.docx')
    dst = out_dir / out_name
    pdf = _resolve_pdf_target(args, cfg, doc_dir, dst)
    raw_in = getattr(args, 'input', None) or str(doc_dir)
    ns = argparse.Namespace(
        input=raw_in, doc_dir=str(doc_dir), mode=getattr(args, 'mode', None),
        preset=getattr(args, 'preset', None), template=getattr(args, 'template', None),
        reference_doc=getattr(args, 'reference_doc', None),
        profile=getattr(args, 'profile', None), out_dir=getattr(args, 'out_dir', None),
        out_name=getattr(args, 'out_name', None), subtitle=getattr(args, 'subtitle', None),
        src=None, out=None, pdf=str(pdf) if pdf else None, no_pdf=(pdf is None),
        figs=None, thanks=None,
        no_renumber_refs=False, keep_update_fields=False,
        pdftotext=getattr(args, 'pdftotext', 'pdftotext'),
    )
    if cfg.mode == 'generic':
        cmd_build(ns)
        cmd_polish(ns)
        polished = out_dir / 'polished.docx'
        if pdf is not None or (getattr(cfg, 'toc', False) and platform.system() == 'Windows'):
            cmd_finalize(ns)
            print(f'all 完成: {dst}' + (f' 与 {pdf.name}' if pdf else ''))
        else:
            shutil.copyfile(polished, dst)
            print(f'all 完成: {dst}')
    else:
        cmd_build(ns)
        cmd_polish(ns)
        cmd_finalize(ns)
        if pdf is not None:
            cmd_check(ns)
            print(f'all 完成: {dst} 与 {pdf.name}')
        else:
            print(f'all 完成: {dst}（未开启 PDF 导出,已跳过 check）')


def main():
    ap = argparse.ArgumentParser(prog='md2docx', description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='cmd', required=True)

    preset_choices = sorted(PRESETS)
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument('input', nargs='?', help='Markdown 文件或文档目录(省略则用 --doc-dir)')
    common.add_argument('--doc-dir', default='.', help='内容文档目录(含 meta/分篇 md/figures)')
    common.add_argument('--mode', choices=['generic', 'sectioned'], help='构建模式(默认自动判定)')
    common.add_argument('--preset', choices=preset_choices,
                        help=f'内置场景预设({"/".join(preset_choices)})')
    common.add_argument('--template', help='目标模板 docx(覆盖 doc.toml)')
    common.add_argument('--reference-doc', dest='reference_doc',
                        help='任意普通参考样式模板 docx(通用模式自动继承其样式/页边距/页眉页脚)')
    common.add_argument('--profile', help='模板档案(名称或路径,覆盖 doc.toml)')
    common.add_argument('--out-dir', help='输出目录(覆盖 doc.toml,默认 dist)')
    common.add_argument('--out-name', help='输出文件名(覆盖 doc.toml,默认 document.docx)')
    common.add_argument('--subtitle', default=None, help='封面副标题(覆盖 doc.toml)')

    p = sub.add_parser('convert', parents=[common], help='单文件或目录一步转为成稿 DOCX(推荐通用文档使用)')
    p.add_argument('-o', '--out', help='输出 docx 路径')
    p.add_argument('--pdf', nargs='?', const='__auto__', default=None,
                   help='同时导出 PDF(可省略路径以同名导出,也可在 doc.toml 设 export_pdf = true)')
    p.add_argument('--no-pdf', action='store_true', help='禁用 PDF 导出(覆盖 doc.toml)')
    p.set_defaults(func=cmd_convert)

    p = sub.add_parser('build', parents=[common], help='Markdown (+ 可选模板/预设) -> 草稿 DOCX')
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

    p = sub.add_parser('finalize', parents=[common], help='更新域/目录并可选导出 PDF(Windows + Word)')
    p.add_argument('--src', help='polish 产物(默认 polished.docx)')
    p.add_argument('-o', '--out', help='最终 docx 路径')
    p.add_argument('--pdf', nargs='?', const='__auto__', default=None,
                   help='导出 PDF 路径(省略路径则与 docx 同名;默认不导出 PDF)')
    p.add_argument('--no-pdf', action='store_true', help='仅刷新域并保存 docx,不导出 PDF')
    p.set_defaults(func=cmd_finalize)

    p = sub.add_parser('check', parents=[common], help='最终 PDF 自动抽查')
    p.add_argument('--pdf', help='最终 PDF 路径')
    p.add_argument('--pdftotext', default='pdftotext')
    p.set_defaults(func=cmd_check)

    p = sub.add_parser('all', parents=[common], help='按顺序执行流水线(默认仅生成 DOCX,加 --pdf 同步导出 PDF)')
    p.add_argument('--pdf', nargs='?', const='__auto__', default=None,
                   help='同步导出 PDF(可省略路径以同名导出;也可在 doc.toml 设 export_pdf = true)')
    p.add_argument('--no-pdf', action='store_true', help='禁用 PDF 导出(覆盖 doc.toml)')
    p.add_argument('--pdftotext', default='pdftotext')
    p.set_defaults(func=cmd_all)

    args = ap.parse_args()
    args.func(args)


if __name__ == '__main__':
    main()
