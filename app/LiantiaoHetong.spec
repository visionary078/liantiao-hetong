# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.building.build_main import Analysis, PYZ, EXE, COLLECT
import os

extra_tk_data = []
extra_tk_binaries = []
tk_binary_dir = os.environ.get("LIANTIAO_TK_BIN")
if tk_binary_dir:
    for name in ("_tkinter.pyd", "tcl86t.dll", "tk86t.dll"):
        extra_tk_binaries.append((os.path.join(tk_binary_dir, name), "."))
for variable, target in (("TCL_LIBRARY", "_tcl_data"), ("TK_LIBRARY", "_tk_data")):
    if os.environ.get(variable):
        extra_tk_data.append((os.environ[variable], target))

a = Analysis(
    ["launcher.py"],
    pathex=[tk_binary_dir] if tk_binary_dir else [],
    binaries=extra_tk_binaries,
    datas=extra_tk_data + [
        ("templates", "templates"),
        ("config.json", "."),
        ("assets", "assets"),
    ],
    hiddenimports=[
        "tkinter",
        "tkinter.ttk",
        "tkinter.filedialog",
        "tkinter.messagebox",
        "wps_float",
        "office_bridge",
        "generator",
        "pdf_generator",
        "install_app",
        "app_paths",
        "ai_detect",
        "api_setup",
        "openpyxl",
        "docx",
        "lxml",
        "reportlab",
        "reportlab.pdfbase.cidfonts",
        "reportlab.pdfbase.ttfonts",
        "excel_contract",
        "batch_workflow",
        "friendly_errors",
        "pypdf",
        "legacy_wps_float",
        "win32com",
        "win32com.client",
        "pythoncom",
        "pywintypes",
        "win32timezone",
        "win32api",
    ],
    hookspath=[os.path.join(SPECPATH, "pyinstaller_hooks")],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "numpy", "pandas", "PIL.ImageQt", "flask", "jinja2", "werkzeug"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="LiantiaoHetong",
    icon=os.path.join(SPECPATH, 'assets', 'wenzaoshe.ico'),
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="LiantiaoHetong",
)
