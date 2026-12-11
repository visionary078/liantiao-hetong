# -*- coding: utf-8 -*-
"""
一键启动：填本机 API Key，打开 WPS 悬浮窗。

  python launcher.py            启动页（填 Key）
  python launcher.py --wps      直接开悬浮窗
  python launcher.py --install  安装到本机并创建快捷方式
"""
from __future__ import annotations

import argparse
import tkinter as tk
from tkinter import messagebox

from ai_detect import deepseek_settings
from api_setup import ApiKeyPanel


BG = "#16382f"
FG = "#f7f3ea"
ACCENT = "#e8c07a"
PANEL = "#1f5c4d"


def run_wps():
    from wps_float import main
    main()


def run_install():
    from install_app import install
    dest, exe, links = install()
    msg = f"已安装到：\n{dest}\n\n快捷方式：\n" + "\n".join(str(p) for p in links)
    try:
        root = tk.Tk()
        root.withdraw()
        messagebox.showinfo("安装完成", msg)
        root.destroy()
    except Exception:
        print(msg)


def show_launcher():
    root = tk.Tk()
    root.title("联条合同")
    root.configure(bg=BG)
    root.resizable(False, False)
    root.attributes("-topmost", True)

    tk.Label(root, text="联条合同", bg=BG, fg=ACCENT, font=("Microsoft YaHei", 20, "bold")).pack(pady=(18, 2))
    tk.Label(
        root,
        text="别人第一次打开：先粘贴自己的 Key，再进 WPS 悬浮窗",
        bg=BG,
        fg=FG,
        font=("Microsoft YaHei", 10),
    ).pack()

    box = tk.Frame(root, bg=PANEL, padx=16, pady=12)
    box.pack(fill="x", padx=28, pady=(16, 8))
    panel = ApiKeyPanel(box, bg=PANEL)

    btn = dict(bg=ACCENT, fg=BG, bd=0, font=("Microsoft YaHei", 11, "bold"), padx=12, pady=8)
    ghost = dict(bg="#2d6a4f", fg=FG, bd=0, font=("Microsoft YaHei", 10), padx=12, pady=7)

    def go_wps():
        try:
            if not panel.save_if_typed() and not deepseek_settings()["api_key"]:
                messagebox.showinfo(
                    "还需要 API Key",
                    "识别要用 DeepSeek。请把 Key 粘贴到上面，点「保存到本机」。",
                    parent=root,
                )
                return
        except Exception as e:
            messagebox.showerror("无法保存 Key", str(e), parent=root)
            return
        root.destroy()
        run_wps()

    tk.Button(root, text="启动 WPS 悬浮窗", command=go_wps, **btn).pack(fill="x", padx=48, pady=(12, 6))
    tk.Button(root, text="安装到本机（桌面快捷方式）", command=run_install, **ghost).pack(
        fill="x", padx=48, pady=(6, 16)
    )
    root.update_idletasks()
    w = max(root.winfo_reqwidth(), 520)
    h = root.winfo_reqheight() + 8
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    root.geometry(f"{w}x{h}+{(sw - w)//2}+{(sh - h)//3}")
    root.mainloop()


def main(argv=None):
    p = argparse.ArgumentParser()
    p.add_argument("--wps", action="store_true")
    p.add_argument("--install", action="store_true")
    p.add_argument("--legacy", action="store_true", help="其他品类使用原版 Word 合同流程")
    p.add_argument("--self-check", metavar="RESULT_JSON", help=argparse.SUPPRESS)
    args = p.parse_args(argv)
    if args.self_check:
        from package_selfcheck import run
        raise SystemExit(run(args.self_check))
    elif args.install:
        run_install()
    elif args.legacy:
        from legacy_wps_float import main as legacy_main
        legacy_main()
    else:
        run_wps()


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        from friendly_errors import explain
        text = explain(error, "启动或安装程序", "个人设置与已生成的合同文件保留。")
        try:
            messagebox.showerror("联条合同 — 操作未完成", text)
        except Exception:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, "联条合同 — 操作未完成", 0x10)
