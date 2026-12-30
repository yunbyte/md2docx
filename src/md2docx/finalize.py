"""finalize.py — md2docx 第三步(收尾)。

通过 COM 驱动 Microsoft Word:更新全部域与目录、把页脚 PAGE 域的缓存结果设为
所在节的末页号、保存并导出 PDF。因此本步骤要求 Windows 且装有 Word——成品
DOCX 本来就要在 Word/WPS 中打开,域与目录的权威更新放在这一步最稳妥。

用法: finalize(src, dst, pdf_path)。src 不会被修改;先把 src 复制为 dst 再就地更新。
"""

import json
import platform
import shutil
import subprocess
import sys
from pathlib import Path


def _write_pagebreak_report(raw_json: Path, md_path: Path):
    data = json.loads(raw_json.read_text(encoding='utf-8')) if raw_json.exists() else []
    if isinstance(data, dict):
        data = [data]
    data.sort(key=lambda x: (x.get('sort_page', 0), x.get('next_phys', 0)))
    lines = [
        '# 图表提前换页检查说明',
        '',
        '筛选规则：正文中某张图或表格位于新页顶部，且其紧邻前一段在上一页结束时页底剩余空白 ≥ 3.0 cm（已排除章节强制分节页）。',
        '',
    ]
    if not data:
        lines.append('未检测到明显由图表导致的提前换页（页底剩余空白均 < 3.0 cm）。')
    else:
        lines.append(f'共检测到 **{len(data)}** 处由图表引起的提前换页：')
        lines.append('')
        lines.append('| 序号 | 类型 | 留白页（印刷页 / PDF页） | 留白高度(约) | 换页至（印刷页 / PDF页） | 图表题注 | 尺寸/行数 | 前段末尾内容 |')
        lines.append('| --- | --- | --- | --- | --- | --- | --- | --- |')
        for idx, it in enumerate(data, 1):
            kind = '图' if it.get('kind') == 'fig' else '表'
            size = (f"{it.get('width_cm')}cm × {it.get('height_cm')}cm"
                    if it.get('kind') == 'fig' else f"共 {it.get('rows')} 行")
            cap = str(it.get('caption', '')).replace('|', '/')
            snip = str(it.get('prev_snip', '')).replace('|', '/')
            if len(snip) > 32:
                snip = snip[:32] + '…'
            lines.append(
                f"| {idx} | {kind} | 第 {it.get('prev_printed')} 页（PDF P{it.get('prev_phys')}） "
                f"| ~{it.get('rem_cm')} cm | 第 {it.get('next_printed')} 页（PDF P{it.get('next_phys')}） "
                f"| {cap} | {size} | {snip} |"
            )
    md_path.write_text('\n'.join(lines) + '\n', encoding='utf-8')
    raw_json.unlink(missing_ok=True)


def finalize(src, dst, pdf_path=None, report_path=None):
    """Copy src → dst, update fields/TOC in Word, save, and optionally export PDF."""
    if platform.system() != 'Windows':
        sys.exit('finalize 需要在 Windows 上运行:它通过 COM 驱动 Microsoft Word 更新域与目录。'
                 '跳过本步骤时,请手动在 Word 中「更新域」后再交付。')
    src, dst = Path(src), Path(dst)
    pdf_path = Path(pdf_path) if pdf_path else None
    if src.resolve() != dst.resolve():
        shutil.copyfile(src, dst)
    ps1 = Path(__file__).parent / 'finalize.ps1'
    cmd = ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
           '-File', str(ps1), '-In', str(dst)]
    if pdf_path is not None:
        cmd += ['-Pdf', str(pdf_path)]
    raw_json = Path(report_path).with_suffix('.raw.json') if report_path else None
    if raw_json:
        cmd += ['-Report', str(raw_json)]
    last_err = ''
    for attempt in (1, 2):        # Word COM 首次启动偶发失败(0x80080005),重试一次即可
        proc = subprocess.run(cmd, capture_output=True)
        # PowerShell 的控制台输出是系统编码(GBK),按 UTF-8 严格解码会崩溃;要点信息均为 ASCII
        stdout = proc.stdout.decode('utf-8', errors='replace')
        print(stdout, end='')
        pdf_ok = (pdf_path is None) or pdf_path.exists()
        if proc.returncode == 0 and pdf_ok and 'finalize finished' in stdout:
            if report_path and raw_json:
                _write_pagebreak_report(raw_json, Path(report_path))
            return stdout
        last_err = (proc.stderr or proc.stdout).decode('utf-8', errors='replace') or f'exit={proc.returncode}'
        print(f'finalize 第 {attempt} 次未成功,重试...')
    sys.exit(f'finalize 失败: {last_err}')
