# -*- coding: utf-8 -*-
"""本机 DeepSeek API Key 填写窗口。Key 只写入 %APPDATA%\\联条合同\\config.json。"""
from __future__ import annotations

import threading
import queue
import tkinter as tk
import webbrowser
from tkinter import messagebox, ttk
from friendly_errors import explain

from ai_detect import (
    PROVIDERS,
    deepseek_settings,
    masked_key,
    provider_name,
    save_deepseek_key,
    save_deepseek_settings,
    test_deepseek,
)

BG = "#16382f"
FG = "#f7f3ea"
ACCENT = "#e8c07a"
PANEL = "#1f5c4d"
KEY_PAGE = "https://cloud.siliconflow.cn/me/account/ak"


def current_status():
    s = deepseek_settings()
    if s["api_key"]:
        return True, "已保存 " + masked_key(s["api_key"]) + " · " + provider_name(s)
    return False, "还没有 Key，选通道后粘贴保存"


def persist_key(raw, base_url=None, model=None):
    text = (raw or "").strip()
    if not text:
        raise ValueError("请先粘贴 API Key")
    if "*" in text or text.startswith("已保存"):
        raise ValueError("请粘贴完整 Key，不要填掩码")
    if any(ch.isspace() for ch in text):
        raise ValueError("Key 中间含有空格或换行，请重新复制完整 Key。")
    save_deepseek_key(text, base_url=base_url, model=model)
    return masked_key(text)


class ApiKeyPanel(tk.Frame):
    def __init__(self, master, bg=PANEL, on_saved=None):
        super().__init__(master, bg=bg)
        self.on_saved = on_saved
        self._show = False
        self._busy = False
        self._results = queue.Queue()
        self.saved_state = tk.StringVar()
        self.after(100, self._poll_results)

        tk.Label(self, text="第一次使用，先填你自己的 API Key", bg=bg, fg=FG,
                 font=("Microsoft YaHei", 10, "bold")).pack(anchor="w")
        tk.Label(
            self,
            text="1. 打开硅基流动，登录后在 API 密钥里新建并复制\n"
                 "2. 粘贴到下面，点「保存到本机」\n"
                 "Key 只存在这台电脑，不会写进发给别人的程序里。\n"
                 "硅基流动的 Key 不要选「DeepSeek官方」。",
            bg=bg, fg="#d9eee6", font=("Microsoft YaHei", 8), justify="left",
        ).pack(anchor="w", pady=(2, 6))
        tk.Button(
            self, text="去硅基流动复制 Key", command=lambda: webbrowser.open(KEY_PAGE),
            bg="#efe7d8", fg="#1c1916", bd=0, font=("Microsoft YaHei", 9),
            padx=10, pady=4,
        ).pack(anchor="w", pady=(0, 8))

        ch = tk.Frame(self, bg=bg)
        ch.pack(fill="x", pady=(0, 6))
        tk.Label(ch, text="通道", bg=bg, fg=FG, font=("Microsoft YaHei", 9)).pack(side="left")
        names = list(PROVIDERS.keys())
        current = provider_name()
        if current not in names:
            current = names[0]
        self.var_provider = tk.StringVar(value=current)
        ttk.Combobox(ch, textvariable=self.var_provider, values=names,
                     state="readonly", width=14).pack(side="left", padx=6)

        row = tk.Frame(self, bg=bg)
        row.pack(fill="x")
        self.var_key = tk.StringVar()
        self.entry = tk.Entry(row, textvariable=self.var_key, show="*",
                              font=("Consolas", 10), width=36)
        self.entry.pack(side="left", fill="x", expand=True, ipady=4)
        self.btn_eye = tk.Button(row, text="显示", command=self._toggle,
                                 bg="#efe7d8", fg="#1c1916", bd=0,
                                 font=("Microsoft YaHei", 9), padx=8)
        self.btn_eye.pack(side="left", padx=(6, 0), fill="y")

        btns = tk.Frame(self, bg=bg)
        btns.pack(fill="x", pady=(8, 4))
        tk.Button(btns, text="保存到本机", command=self.save,
                  bg=ACCENT, fg=BG, bd=0, font=("Microsoft YaHei", 10, "bold"),
                  padx=12, pady=5).pack(side="left")
        tk.Button(btns, text="测试连接", command=self.test,
                  bg="#efe7d8", fg="#1c1916", bd=0, font=("Microsoft YaHei", 10),
                  padx=12, pady=5).pack(side="left", padx=8)

        self.var_status = tk.StringVar()
        tk.Label(self, textvariable=self.saved_state, bg=bg, fg=ACCENT,
                 font=("Microsoft YaHei", 10, "bold")).pack(anchor="w", pady=(6, 0))
        tk.Label(self, textvariable=self.var_status, bg=bg, fg=ACCENT,
                 font=("Microsoft YaHei", 9), wraplength=400, justify="left").pack(anchor="w")
        self.refresh_status()

    def refresh_status(self):
        _, text = current_status()
        self.saved_state.set("API Key " + text)
        self.var_status.set(text)

    def typed_or_saved(self):
        typed = self.var_key.get().strip()
        if typed:
            return typed
        return deepseek_settings()["api_key"]

    def _spec(self):
        return PROVIDERS.get(self.var_provider.get()) or PROVIDERS["硅基流动"]

    def save(self):
        spec = self._spec()
        typed = self.var_key.get().strip()
        try:
            if typed:
                mask = persist_key(typed, spec["base_url"], spec["model"])
                self.var_key.set("")
                self.saved_state.set("API Key 已保存 " + mask + " · " + self.var_provider.get())
                self.var_status.set("已保存 " + mask + " · " + self.var_provider.get())
            else:
                if not deepseek_settings()["api_key"]:
                    raise ValueError("请先粘贴 API Key")
                save_deepseek_settings(base_url=spec["base_url"], model=spec["model"])
                self.refresh_status()
        except Exception as e:
            messagebox.showerror("无法保存", explain(e, "保存 API Key"), parent=self.winfo_toplevel())
            return False
        if self.on_saved:
            self.on_saved()
        return True

    def save_if_typed(self):
        spec = self._spec()
        typed = self.var_key.get().strip()
        if typed:
            persist_key(typed, spec["base_url"], spec["model"])
            self.var_key.set("")
        else:
            save_deepseek_settings(base_url=spec["base_url"], model=spec["model"])
        self.refresh_status()
        return bool(deepseek_settings()["api_key"])

    def test(self):
        if self._busy:
            return
        key = self.typed_or_saved()
        if not key:
            messagebox.showinfo("还没有 Key", "先把 API Key 粘贴进输入框。", parent=self.winfo_toplevel())
            return
        self._busy = True
        self.var_status.set("正在测试连接…")
        spec = dict(self._spec())

        def work():
            err = None
            ok = ""
            try:
                ok = test_deepseek(key, base_url=spec["base_url"], model=spec["model"])
            except Exception as e:
                err = e
            self._results.put((err, ok, key, spec))

        threading.Thread(target=work, daemon=True).start()

    def _poll_results(self):
        try:
            while True:
                self._test_done(*self._results.get_nowait())
        except queue.Empty:
            pass
        self.after(100, self._poll_results)

    def _test_done(self, err, ok, key, tested_spec=None):
        self._busy = False
        if err:
            self.var_status.set(explain(err, "测试连接"))
            messagebox.showerror("连接失败", explain(err, "测试连接"), parent=self.winfo_toplevel())
            return
        self.var_status.set(ok)
        typed = self.var_key.get().strip()
        if typed and typed == key and (tested_spec is None or tested_spec == self._spec()):
            if messagebox.askyesno("连接成功", ok + "\n是否保存到本机？", parent=self.winfo_toplevel()):
                self.save()

    def _toggle(self):
        self._show = not self._show
        self.entry.config(show="" if self._show else "*")
        self.btn_eye.config(text="隐藏" if self._show else "显示")


def show_api_dialog(parent=None):
    """弹出填 Key 窗口。保存成功返回 True。"""
    owns = parent is None
    win = tk.Toplevel(parent) if parent is not None else tk.Tk()
    win.title("填写 DeepSeek API")
    win.configure(bg=BG)
    win.resizable(False, False)
    win.attributes("-topmost", True)
    result = {"ok": False}

    tk.Label(win, text="填写 API Key", bg=BG, fg=ACCENT,
             font=("Microsoft YaHei", 14, "bold")).pack(pady=(16, 8), padx=20, anchor="w")

    panel = ApiKeyPanel(win, bg=BG, on_saved=lambda: result.update(ok=True) or win.destroy())
    panel.pack(fill="x", padx=20, pady=(0, 16))

    win.update_idletasks()
    w = max(win.winfo_reqwidth(), 480)
    h = win.winfo_reqheight() + 12
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry(f"{w}x{h}+{(sw - w)//2}+{(sh - h)//3}")
    if parent is not None:
        try:
            win.transient(parent)
        except Exception:
            pass
    try:
        win.grab_set()
    except Exception:
        pass
    if owns:
        win.mainloop()
    else:
        parent.wait_window(win)
    return bool(result["ok"] or deepseek_settings()["api_key"])
