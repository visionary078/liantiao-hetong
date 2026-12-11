# -*- coding: utf-8 -*-
"""源码运行 / PyInstaller 打包后的路径。配置写到用户目录，避免装到 Program Files 后改不了。"""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

APP_NAME = "联条合同"
APP_ID = "LiantiaoHetong"


def frozen():
    return bool(getattr(sys, "frozen", False))


def bundle_dir() -> Path:
    if frozen():
        return Path(getattr(sys, "_MEIPASS"))
    return Path(__file__).resolve().parent


def app_dir() -> Path:
    if frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def user_data_dir() -> Path:
    base = Path(os.environ.get("APPDATA") or Path.home())
    path = base / APP_NAME
    path.mkdir(parents=True, exist_ok=True)
    return path


def install_dir() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home())
    return base / APP_ID


def bundled_config() -> Path:
    return bundle_dir() / "config.json"


def config_path() -> Path:
    dest = user_data_dir() / "config.json"
    src = bundled_config()
    if not dest.exists() and src.exists():
        shutil.copy2(src, dest)
    return dest


def templates_dir() -> Path:
    return bundle_dir() / "templates"
