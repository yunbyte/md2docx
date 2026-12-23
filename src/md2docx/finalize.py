"""finalize.py — md2docx 第三步(收尾)。

通过 COM 驱动 Microsoft Word:更新全部域与目录、把页脚 PAGE 域的缓存结果设为
所在节的末页号、保存并导出 PDF。因此本步骤要求 Windows 且装有 Word——成品
DOCX 本来就要在 Word/WPS 中打开,域与目录的权威更新放在这一步最稳妥。

用法: finalize(src, dst, pdf_path)。src 不会被修改;先把 src 复制为 dst 再就地更新。
"""

import platform
import shutil
import subprocess
import sys
from pathlib import Path


def finalize(src, dst, pdf_path):
    """Copy src → dst, update fields/TOC in Word, save, and export PDF."""
    if platform.system() != 'Windows':
        sys.exit('finalize 需要在 Windows 上运行:它通过 COM 驱动 Microsoft Word 更新域与目录。'
                 '跳过本步骤时,请手动在 Word 中「更新域」后再交付。')
    src, dst, pdf_path = Path(src), Path(dst), Path(pdf_path)
    if src.resolve() != dst.resolve():
        shutil.copyfile(src, dst)
    ps1 = Path(__file__).parent / 'finalize.ps1'
    cmd = ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
           '-File', str(ps1), '-In', str(dst), '-Pdf', str(pdf_path)]
    last_err = ''
    for attempt in (1, 2):        # Word COM 首次启动偶发失败(0x80080005),重试一次即可
        proc = subprocess.run(cmd, capture_output=True)
        # PowerShell 的控制台输出是系统编码(GBK),按 UTF-8 严格解码会崩溃;要点信息均为 ASCII
        stdout = proc.stdout.decode('utf-8', errors='replace')
        print(stdout, end='')
        if proc.returncode == 0 and pdf_path.exists() and 'finalize finished' in stdout:
            return stdout
        last_err = (proc.stderr or proc.stdout).decode('utf-8', errors='replace') or f'exit={proc.returncode}'
        print(f'finalize 第 {attempt} 次未成功,重试...')
    sys.exit(f'finalize 失败: {last_err}')
