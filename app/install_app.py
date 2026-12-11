# -*- coding: utf-8 -*-
"""把当前程序复制到本机，并创建桌面 / 开始菜单快捷方式。"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

from app_paths import APP_ID, APP_NAME, app_dir, install_dir, user_data_dir

SKIP_DIRS = {"生成合同", "__pycache__", "samples", "build", "dist", "_test_out", "static"}
SKIP_SUFFIX = {".xlsx", ".xls", ".zip", ".doc", ".pdf"}


def _shortcuts(exe: Path):
    try:
        import win32com.client
    except Exception:
        return []
    shell = win32com.client.Dispatch("WScript.Shell")
    desktop = Path(shell.SpecialFolders("Desktop"))
    start = Path(shell.SpecialFolders("Programs")) / APP_NAME
    start.mkdir(parents=True, exist_ok=True)
    created = []
    items = [
        (desktop / f"{APP_NAME}.lnk", "", f"{APP_NAME}"),
        (start / f"{APP_NAME}.lnk", "", f"{APP_NAME}"),
        (start / f"{APP_NAME} WPS悬浮.lnk", "--wps", f"{APP_NAME} WPS悬浮窗"),
    ]
    for path, args, desc in items:
        sc = shell.CreateShortcut(str(path))
        sc.TargetPath = str(exe)
        sc.Arguments = args
        sc.WorkingDirectory = str(exe.parent)
        sc.Description = desc
        sc.Save()
        created.append(path)
    return created


def _write_uninstaller(dest: Path):
    bat = dest / "卸载.bat"
    bat.write_text(
        "\n".join(
            [
                "@echo off",
                "chcp 65001 >nul",
                f"echo 即将卸载 {APP_NAME}",
                "pause",
                f'del /q "%USERPROFILE%\\Desktop\\{APP_NAME}.lnk" 2>nul',
                f'rmdir /s /q "%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\{APP_NAME}" 2>nul',
                f'rmdir /s /q "%LOCALAPPDATA%\\{APP_ID}"',
                "echo 已删除程序文件。配置仍保留在 %APPDATA%\\联条合同",
                "pause",
            ]
        ),
        encoding="gbk",
        errors="ignore",
    )
    (dest / "卸载说明.txt").write_text(
        f"运行 卸载.bat 删除 {APP_NAME}。\n配置文件在 %APPDATA%\\{APP_NAME}\\config.json，不会被卸载脚本强制删。\n",
        encoding="utf-8",
    )


def install():
    src = app_dir()
    dest = install_dir()
    dest.mkdir(parents=True, exist_ok=True)
    if src.resolve() != dest.resolve():
        for item in src.iterdir():
            if item.name in SKIP_DIRS or item.name.startswith("."):
                continue
            if item.is_file() and item.suffix.lower() in SKIP_SUFFIX:
                continue
            target = dest / item.name
            if item.is_dir():
                if target.exists():
                    shutil.rmtree(target)
                shutil.copytree(item, target, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
            else:
                shutil.copy2(item, target)
    if getattr(sys, "frozen", False):
        exe = dest / Path(sys.executable).name
    else:
        bat = dest / f"{APP_NAME}.bat"
        bat.write_text(
            f'@echo off\nchcp 65001 >nul\ncd /d "{src}"\npython launcher.py %*\n',
            encoding="gbk",
            errors="ignore",
        )
        exe = bat
    _write_uninstaller(dest)
    links = _shortcuts(exe)
    user_data_dir()
    return dest, exe, links
