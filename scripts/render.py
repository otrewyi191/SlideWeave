"""Local PDF export for the checked deck. No Office-specific Python package required."""
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile


def find_soffice(explicit=None):
    custom = explicit or os.environ.get('SLIDEWEAVE_SOFFICE')
    if custom:
        exe = Path(custom).expanduser()
        if not exe.is_file():
            raise ValueError(f'找不到 LibreOffice 程序 {exe}，请用 --soffice 指定可执行文件')
        return str(exe.resolve())
    names = ('soffice.com', 'soffice', 'libreoffice') if os.name == 'nt' else ('soffice', 'libreoffice')
    for name in names:
        exe = shutil.which(name)
        if exe:
            return exe
    paths = [Path('/Applications/LibreOffice.app/Contents/MacOS/soffice')]
    if os.name == 'nt':
        for key in ('ProgramW6432', 'ProgramFiles', 'ProgramFiles(x86)'):
            if os.environ.get(key):
                paths.extend(Path(os.environ[key]) / 'LibreOffice' / 'program' / exe
                             for exe in ('soffice.com', 'soffice.exe'))
    return next((str(p) for p in paths if p.is_file()), None)


# Pass filenames only via the environment. Never quit a user's shared PowerPoint session.
POWERPOINT = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new()
$app = $null
$doc = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $previous = $app.AutomationSecurity
    try {
        $app.AutomationSecurity = 3
        $doc = $app.Presentations.Open($env:SW_PPTX, -1, 0, 0)
    } finally {
        $app.AutomationSecurity = $previous
    }
    $doc.SaveAs($env:SW_PDF, 32)
} catch {
    [Console]::WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($doc) {
        $doc.Close()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
}
"""


def export_pdf(ppt, engine, soffice=None):
    with tempfile.TemporaryDirectory(prefix='slideweave-') as temp:
        work = Path(temp).resolve()
        source, pdf = work / 'deck.pptx', work / 'deck.pdf'
        shutil.copyfile(ppt, source)
        if engine == 'powerpoint':
            shell = shutil.which('powershell.exe') if sys.platform == 'win32' else None
            if not shell:
                raise ValueError('需要 Windows 桌面版 PowerPoint 和 Windows PowerShell')
            command = [shell, '-NoProfile', '-NonInteractive', '-STA', '-Command', POWERPOINT]
            options = dict(env=dict(os.environ, SW_PPTX=str(source), SW_PDF=str(pdf)),
                           creationflags=subprocess.CREATE_NO_WINDOW)
        else:
            exe = find_soffice(soffice)
            if not exe:
                raise ValueError('找不到 LibreOffice，可用 --soffice 指定程序路径')
            command = [exe, '-env:UserInstallation=' + (work / 'profile').as_uri(),
                       '--headless', '--convert-to', 'pdf', '--outdir', str(work), str(source)]
            options = {}
        result = subprocess.run(command, capture_output=True, timeout=150, **options)
        if result.returncode or not pdf.is_file() or not pdf.stat().st_size:
            detail = (result.stdout + result.stderr).decode('utf-8', 'replace').strip()
            raise RuntimeError(detail or '程序未生成 PDF，请检查授权、启动弹窗和文件可读性')
        target = ppt.with_name('preview.pdf')
        shutil.copyfile(pdf, target)
        return target


def render(ppt, engine, soffice=None):
    if engine == 'powerpoint' and soffice:
        raise ValueError('--soffice 仅适用于 LibreOffice')
    engines = [engine]
    if engine == 'auto':
        engines = ['libreoffice']
        if sys.platform == 'win32' and not (soffice or os.getenv('SLIDEWEAVE_SOFFICE')):
            engines.insert(0,'powerpoint')
    problems = []
    for name in engines:
        try:
            path = export_pdf(ppt, name, soffice)
            print('已导出 PDF，使用 ' + ('PowerPoint' if name == 'powerpoint' else 'LibreOffice') + '。')
            return path
        except (ValueError, OSError, RuntimeError, subprocess.TimeoutExpired) as exc:
            problem = f'{name} 渲染失败，' + ' '.join(str(exc).split())[:300]
            problems.append(problem)
            if len(problems) < len(engines):
                print(problem + '，改用 LibreOffice。', file=sys.stderr)
    raise RuntimeError('。'.join(problems) + '。可用 --render powerpoint（Windows 桌面版）、'
                       '--render libreoffice [--soffice 程序路径]，或用其他工具导出同稿 PDF 后传 --pdf 文件路径。')
