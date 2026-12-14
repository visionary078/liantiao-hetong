"""Release gate: inspect Python modules and execute the real frozen UI hidden."""
import argparse
import json
import os
import subprocess
import tempfile
import zipfile
from pathlib import Path
from PyInstaller.archive.readers import CArchiveReader


def check(executable, output):
    executable = Path(executable).resolve()
    archive = CArchiveReader(str(executable))
    pyz = archive.open_embedded_archive('PYZ.pyz')
    required = ('tkinter', 'tkinter.ttk', 'tkinter.filedialog', 'tkinter.messagebox',
                'win32timezone', 'wps_float', 'api_setup', 'batch_workflow', 'package_selfcheck',
                'openpyxl', 'pypdf', 'docx', 'lxml', 'PIL', 'reportlab', 'transfer_sheet', 'contract_sequence')
    missing = [name for name in required if name not in pyz.toc]
    if missing:
        raise RuntimeError(f'Required Python modules missing from executable: {missing}')
    with tempfile.TemporaryDirectory(prefix='liantiao-release-') as directory:
        result_file = Path(directory) / 'result.json'
        # Avoid accidentally passing build-machine Tcl/Python paths into the package.
        environment = dict(os.environ)
        for name in ('TCL_LIBRARY', 'TK_LIBRARY', 'PYTHONPATH', 'PYTHONHOME', 'LIANTIAO_TK_BIN'):
            environment.pop(name, None)
        completed = subprocess.run([str(executable), '--self-check', str(result_file)],
                                   cwd=directory, env=environment, timeout=45,
                                   creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if not result_file.exists():
            raise RuntimeError(f'Frozen application did not finish startup check (exit {completed.returncode})')
        result = json.loads(result_file.read_text(encoding='utf-8'))
        Path(output).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
        if completed.returncode or not result.get('ok'):
            raise RuntimeError(f'Frozen startup check failed: {result}')
    print(json.dumps(result, ensure_ascii=False))


def check_archive(path, output):
    with tempfile.TemporaryDirectory(prefix='liantiao-unpacked-') as directory:
        target = Path(directory).resolve()
        with zipfile.ZipFile(path) as archive:
            if archive.testzip() is not None:
                raise RuntimeError('Installer archive has a corrupted member')
            for name in archive.namelist():
                if not (target / name).resolve().is_relative_to(target):
                    raise RuntimeError('Unsafe installer archive path')
            archive.extractall(target)
        check(target / 'LiantiaoHetong' / 'LiantiaoHetong.exe', output)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument('--exe')
    source.add_argument('--archive')
    parser.add_argument('--output', required=True)
    args = parser.parse_args()
    if args.archive:
        check_archive(args.archive, args.output)
    else:
        check(args.exe, args.output)
