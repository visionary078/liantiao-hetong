# -*- coding: utf-8 -*-
"""WPS 悬浮条：DeepSeek 识别当前表，按 1 月范本填空生成合同。"""
from __future__ import annotations

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from ai_detect import deepseek_settings, detect_records, masked_key
from api_setup import persist_key
from excel_contract import (
    compose_date,
    export_xlsx_to_pdf,
    parse_chain_deals,
    write_contracts,
)
from generator import (
    apply_product_to_records,
    calc_pieces,
    cargo_owner_fields,
    fill_month_end_dates,
    fmt_qty,
    get_product_spec,
    make_doc_no,
    generate_files,
    load_config,
    looks_like_resale_chain,
    parse_rows,
)
from office_bridge import default_output_dir, read_active_workbook, read_workbook_file

ROOT_BG = "#16382f"
FG = "#f7f3ea"
ACCENT = "#e8c07a"


def _parse_num(s):
    s = str(s or "").strip().replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


class FloatBar(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("联条合同")
        self.configure(bg=ROOT_BG)
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.resizable(False, False)
        self.records = []
        self.meta = {}
        self.info = {}
        self.cfg = load_config()
        self._offset = (0, 0)
        self._busy = False
        self._sel = 0

        self._build()
        self._place()
        self.bind("<Escape>", lambda e: self.destroy())

    def _build(self):
        bar = tk.Frame(self, bg=ROOT_BG, padx=10, pady=8)
        bar.pack(fill="x")
        bar.bind("<ButtonPress-1>", self._start_move)
        bar.bind("<B1-Motion>", self._on_move)

        tk.Label(bar, text="联", bg=ACCENT, fg=ROOT_BG, font=("Microsoft YaHei", 12, "bold"),
                 width=2).pack(side="left", padx=(0, 8))
        tk.Label(bar, text="联条合同  DeepSeek识别", bg=ROOT_BG, fg=FG,
                 font=("Microsoft YaHei", 11, "bold")).pack(side="left")
        tk.Button(bar, text="×", command=self.destroy, bg=ROOT_BG, fg=FG, bd=0,
                  font=("Microsoft YaHei", 12), activebackground="#9b2c2c",
                  activeforeground="white").pack(side="right")

        body = tk.Frame(self, bg="#1f5c4d", padx=12, pady=10)
        body.pack(fill="both", expand=True)

        key_row = tk.Frame(body, bg="#1f5c4d")
        key_row.pack(fill="x", pady=(0, 8))
        tk.Label(key_row, text="API Key", bg="#1f5c4d", fg=FG,
                 font=("Microsoft YaHei", 10, "bold")).pack(side="left")
        self.var_key = tk.StringVar()
        self.key_entry = tk.Entry(key_row, textvariable=self.var_key, show="*",
                                  font=("Consolas", 11))
        self.key_entry.pack(side="left", fill="x", expand=True, padx=8, ipady=3)
        self._key_shown = False
        self.btn_key_eye = tk.Button(
            key_row, text="显示", command=self._toggle_key,
            bg="#efe7d8", fg="#1c1916", bd=0, font=("Microsoft YaHei", 9), padx=8,
        )
        self.btn_key_eye.pack(side="left")
        tk.Button(
            key_row, text="保存", command=self.on_save_key,
            bg=ACCENT, fg=ROOT_BG, bd=0, font=("Microsoft YaHei", 10, "bold"), padx=12,
        ).pack(side="left", padx=(6, 0))

        row1 = tk.Frame(body, bg="#1f5c4d")
        row1.pack(fill="x", pady=(0, 6))
        tk.Button(row1, text="识别当前表", command=self.on_scan, bg=ACCENT, fg=ROOT_BG,
                  font=("Microsoft YaHei", 10, "bold"), bd=0, padx=10, pady=4).pack(side="left")
        tk.Button(row1, text="打开文件", command=self.on_scan_file, bg="#efe7d8", fg="#1c1916",
                  font=("Microsoft YaHei", 10), bd=0, padx=10, pady=4).pack(side="left", padx=6)
        tk.Button(row1, text="生成合同", command=self.on_gen, bg="#c45c26", fg="white",
                  font=("Microsoft YaHei", 10, "bold"), bd=0, padx=10, pady=4).pack(side="left", padx=6)
        tk.Button(row1, text="填月末", command=self.on_fill_month_end, bg="#efe7d8", fg="#1c1916",
                  font=("Microsoft YaHei", 10), bd=0, padx=10, pady=4).pack(side="left")

        row2 = tk.Frame(body, bg="#1f5c4d")
        row2.pack(fill="x", pady=(0, 6))
        tk.Label(row2, text="品类", bg="#1f5c4d", fg=FG, font=("Microsoft YaHei", 9)).pack(side="left")
        self._blank_product = "（品名留空）"
        products = [self._blank_product] + list((self.cfg.get("product_presets") or {}).keys())
        self.var_product = tk.StringVar(value=self._blank_product)
        self.cb_product = ttk.Combobox(row2, textvariable=self.var_product, values=products,
                                       width=14, state="readonly")
        self.cb_product.pack(side="left", padx=6)
        self.cb_product.bind("<<ComboboxSelected>>", lambda e: self._apply_product())
        self.var_new_product = tk.StringVar()
        tk.Entry(row2, textvariable=self.var_new_product, width=12, font=("Microsoft YaHei", 9)).pack(side="left")
        tk.Button(row2, text="增加", command=self.on_add_product, bg=ACCENT, fg=ROOT_BG,
                  font=("Microsoft YaHei", 9, "bold"), bd=0, padx=8, pady=2).pack(side="left", padx=(4, 0))
        self.var_end = tk.StringVar(value="日期默认留空")
        tk.Label(row2, textvariable=self.var_end, bg="#1f5c4d", fg=ACCENT,
                 font=("Microsoft YaHei", 9, "bold")).pack(side="left", padx=8)

        saved = deepseek_settings(self.cfg)["api_key"]
        if saved:
            opening = "Key 已保存 " + masked_key(saved) + "。要换就贴新的再点保存。在 WPS 打开联条表，点识别。"
        else:
            opening = "把 API Key 贴进上面的框，点保存。然后在 WPS 打开联条表，点识别。"
        self.var_status = tk.StringVar(value=opening)
        tk.Label(body, textvariable=self.var_status, bg="#1f5c4d", fg="#d9eee6",
                 font=("Microsoft YaHei", 9), wraplength=520, justify="left").pack(fill="x")

        wrap = tk.Frame(body, bg="#1f5c4d")
        wrap.pack(fill="both", expand=True, pady=(6, 0))
        self.listbox = tk.Listbox(wrap, height=9, width=72, font=("Microsoft YaHei", 9),
                                  bg="#f7f3ea", fg="#1c1916", bd=0, highlightthickness=0)
        sb = tk.Scrollbar(wrap, command=self.listbox.yview)
        self.listbox.config(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", self._on_select)

        edit = tk.Frame(body, bg="#1f5c4d")
        edit.pack(fill="x", pady=(8, 0))
        self.var_seller = tk.StringVar()
        self.var_buyer = tk.StringVar()
        self.var_qty = tk.StringVar()
        self.var_price = tk.StringVar()
        self.var_cdate = tk.StringVar()
        self.var_ndate = tk.StringVar()
        self.var_tdate = tk.StringVar()
        row_a = tk.Frame(edit, bg="#1f5c4d")
        row_a.pack(fill="x")
        row_b = tk.Frame(edit, bg="#1f5c4d")
        row_b.pack(fill="x", pady=(4, 0))
        for parent, fields in (
            (row_a, (("卖方", self.var_seller, 24), ("买方", self.var_buyer, 24))),
            (
                row_b,
                (
                    ("数量", self.var_qty, 8),
                    ("单价", self.var_price, 8),
                    ("合同日", self.var_cdate, 11),
                    ("签发", self.var_ndate, 11),
                    ("过户", self.var_tdate, 11),
                ),
            ),
        ):
            for label, var, w in fields:
                tk.Label(parent, text=label, bg="#1f5c4d", fg=FG, font=("Microsoft YaHei", 8)).pack(side="left")
                e = tk.Entry(parent, textvariable=var, width=w, font=("Microsoft YaHei", 8))
                e.pack(side="left", padx=(2, 6))
                e.bind("<FocusOut>", lambda ev: self._commit_edit())
                e.bind("<Return>", lambda ev: self._commit_edit())
        tk.Button(row_b, text="增加", command=self.on_add_dates, bg=ACCENT, fg=ROOT_BG,
                  font=("Microsoft YaHei", 9, "bold"), bd=0, padx=8, pady=2).pack(side="left", padx=(2, 0))

    def _place(self):
        self.update_idletasks()
        w, h = 760, 530
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{sw - w - 24}+{sh - h - 80}")

    def _start_move(self, e):
        self._offset = (e.x_root - self.winfo_x(), e.y_root - self.winfo_y())

    def _on_move(self, e):
        x = e.x_root - self._offset[0]
        y = e.y_root - self._offset[1]
        self.geometry(f"+{x}+{y}")

    def _ask_which(self, title, lines):
        """识别和人工填写不一样时，问以哪边为准。返回 scan、manual，或 None。"""
        result = {"which": None}
        win = tk.Toplevel(self)
        win.title(title)
        win.configure(bg=ROOT_BG)
        win.resizable(False, False)
        win.attributes("-topmost", True)
        tk.Label(
            win, text="\n".join(lines), bg=ROOT_BG, fg=FG,
            font=("Microsoft YaHei", 10), justify="left", wraplength=420,
        ).pack(padx=18, pady=(16, 10), anchor="w")
        row = tk.Frame(win, bg=ROOT_BG)
        row.pack(pady=(0, 16))

        def pick(which):
            result["which"] = which
            win.destroy()

        tk.Button(row, text="以识别为准", command=lambda: pick("scan"),
                  bg="#efe7d8", fg="#1c1916", bd=0, font=("Microsoft YaHei", 10),
                  padx=12, pady=6).pack(side="left", padx=6)
        tk.Button(row, text="以人工为准", command=lambda: pick("manual"),
                  bg=ACCENT, fg=ROOT_BG, bd=0, font=("Microsoft YaHei", 10, "bold"),
                  padx=12, pady=6).pack(side="left", padx=6)
        win.protocol("WM_DELETE_WINDOW", lambda: pick(None))
        win.update_idletasks()
        w, h = max(win.winfo_reqwidth(), 360), win.winfo_reqheight()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"{w}x{h}+{(sw - w)//2}+{(sh - h)//3}")
        try:
            win.transient(self)
            win.grab_set()
        except Exception:
            pass
        self.wait_window(win)
        return result["which"]

    def _sync_product_box(self):
        found = ""
        names = []
        for rec in self.records:
            name = str(rec.get("product") or "").strip()
            if name:
                names.append(name)
        if names and len(set(names)) == 1:
            found = names[0]
        values = list(self.cb_product["values"])
        if found and found not in values:
            self.cb_product["values"] = list(values) + [found]
        self.var_product.set(found or self._blank_product)

    def _restore_scanned_products(self):
        year, month = self.meta.get("year"), self.meta.get("month")
        known = year not in (None, "") and month not in (None, "")
        if known:
            year, month = int(year), int(month)
        for rec in self.records:
            product = str(rec.get("_scan_product") or "")
            rec["product"] = product
            spec = get_product_spec(product, self.cfg) if product else {
                "contract_prefix": "", "notice_prefix": "", "seq_width": 2,
            }
            seq = rec.get("seq") or 1
            if known and product:
                rec["contract_no"] = make_doc_no(spec["contract_prefix"], year, month, seq, spec["seq_width"])
                rec["notice_no"] = make_doc_no(spec["notice_prefix"], year, month, seq, spec["seq_width"])
            else:
                rec["contract_no"] = ""
                rec["notice_no"] = ""
            if product:
                rec["pieces"] = calc_pieces(rec.get("amount"), product, self.cfg.get("piece_unit_prices")) if rec.get("amount") else rec.get("pieces") or ""
        self.meta["product"] = ""
        self._sync_product_box()
        self.meta["product"] = self.var_product.get() if self.var_product.get() != self._blank_product else ""
        self._refresh_list()

    def _apply_product(self):
        if not self.records or not self.meta:
            return
        product = self.var_product.get()
        new_name = "" if (not product or product == self._blank_product) else product.strip()
        scanned = []
        for rec in self.records:
            old = str(rec.get("_scan_product") or "").strip()
            if old and old != new_name:
                scanned.append(old)
        scanned = list(dict.fromkeys(scanned))
        if scanned:
            which = self._ask_which(
                "品类不一致",
                [
                    "识别到的品类是：" + "、".join(scanned),
                    "人工要填的是：" + (new_name or "空"),
                    "",
                    "以哪边为准？",
                ],
            )
            if which is None:
                self._sync_product_box()
                return
            if which == "scan":
                self._restore_scanned_products()
                self.var_status.set("品类以识别结果为准。")
                return
        if not product or product == self._blank_product:
            for rec in self.records:
                rec["product"] = ""
                rec["contract_no"] = ""
                rec["notice_no"] = ""
            self.meta["product"] = ""
            self.meta["contract_prefix"] = ""
            self.meta["notice_prefix"] = ""
            self._refresh_list()
            return
        apply_product_to_records(
            self.records, product, self.meta.get("year"), self.meta.get("month"), self.cfg
        )
        self.meta["product"] = product
        spec = (self.cfg.get("product_presets") or {}).get(product) or {}
        self.meta["contract_prefix"] = spec.get("contract_prefix", self.meta.get("contract_prefix"))
        self.meta["notice_prefix"] = spec.get("notice_prefix", self.meta.get("notice_prefix"))
        self._refresh_list()

    def on_add_product(self):
        """识别之后人工补品类。没写进表里的材料，从这里填进全部已识别的合同。"""
        if not self.records:
            self.var_status.set("先识别。识别完再在品类框里写材料名称，点增加。")
            return
        name = self.var_new_product.get().strip()
        if not name or name == self._blank_product:
            self.var_status.set("品类框里写上材料名称，再点增加。")
            return
        values = list(self.cb_product["values"])
        if name not in values:
            self.cb_product["values"] = list(values) + [name]
        self.var_product.set(name)
        self.var_new_product.set("")
        self._apply_product()
        self.var_status.set(f"已把品类「{name}」写入这 {len(self.records)} 笔。不认识的品类不编合同编号。")

    def on_add_dates(self):
        """识别之后人工补日期，只写入当前点中的这一笔。和识别结果冲突时先问。"""
        if not self.records:
            self.var_status.set("先识别。点中一笔，把合同日、签发、过户填进框里，再点增加。")
            return
        if self._sel >= len(self.records):
            self.var_status.set("先在列表里点一笔，再填日期、点增加。")
            return
        r = self.records[self._sel]
        typed = {
            "contract_date": self.var_cdate.get().strip(),
            "notice_date": self.var_ndate.get().strip(),
            "transfer_date": self.var_tdate.get().strip(),
        }
        labels = (
            ("contract_date", "合同日"),
            ("notice_date", "签发"),
            ("transfer_date", "过户"),
        )
        conflicts = []
        for key, label in labels:
            scanned = str(r.get("_scan_" + key) or "").strip()
            if scanned and scanned != typed[key]:
                conflicts.append(f"{label}：识别是「{scanned}」，人工是「{typed[key] or '空'}」")
        if conflicts:
            which = self._ask_which(
                "日期不一致",
                ["识别结果和你填的日期不一样：", *conflicts, "", "以哪边为准？"],
            )
            if which is None:
                return False
            if which == "scan":
                self.var_cdate.set(r.get("_scan_contract_date") or "")
                self.var_ndate.set(r.get("_scan_notice_date") or "")
                self.var_tdate.set(r.get("_scan_transfer_date") or "")
                self._commit_edit(write_dates=True)
                self.var_status.set(f"第 {self._sel + 1} 笔日期以识别结果为准。")
                return True
        self._commit_edit(write_dates=True)
        r = self.records[self._sel]
        shown = "、".join(
            x for x in (
                f"合同日 {r.get('contract_date')}" if r.get("contract_date") else "",
                f"签发 {r.get('notice_date')}" if r.get("notice_date") else "",
                f"过户 {r.get('transfer_date')}" if r.get("transfer_date") else "",
            ) if x
        )
        self.var_status.set(
            f"第 {self._sel + 1} 笔日期仍是空的。" if not shown
            else f"第 {self._sel + 1} 笔已写入{shown}。"
        )
        return True

    def _refresh_list(self):
        self.listbox.delete(0, "end")
        for r in self.records:
            flag = "跳过 " if r.get("cancelled") else ""
            qty = r.get("qty") if r.get("qty") not in (None, "") else "?"
            price = r.get("unit_price") if r.get("unit_price") not in (None, "") else "?"
            d = r.get("transfer_date") or "过户空"
            pcs = r.get("pieces") or ""
            self.listbox.insert(
                "end",
                f"{flag}{r.get('contract_no') or '无编号'}  {r.get('seller')} → {r.get('buyer')}  "
                f"{qty}×{price}  {pcs}  {d}",
            )

    def _on_select(self, _e=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        self._sel = int(sel[0])
        r = self.records[self._sel]
        self.var_seller.set(r.get("seller") or "")
        self.var_buyer.set(r.get("buyer") or "")
        self.var_qty.set("" if r.get("qty") in (None, "") else fmt_qty(r.get("qty")))
        self.var_price.set("" if r.get("unit_price") in (None, "") else fmt_qty(r.get("unit_price")))
        self.var_cdate.set(r.get("contract_date") or "")
        self.var_ndate.set(r.get("notice_date") or "")
        self.var_tdate.set(r.get("transfer_date") or "")

    def _commit_edit(self, write_dates=False):
        if not self.records or self._sel >= len(self.records):
            return
        r = self.records[self._sel]
        r["seller"] = self.var_seller.get().strip()
        r["buyer"] = self.var_buyer.get().strip()
        if write_dates:
            r["contract_date"] = self.var_cdate.get().strip()
            r["notice_date"] = self.var_ndate.get().strip()
            r["transfer_date"] = self.var_tdate.get().strip()
        qty_raw = self.var_qty.get().strip()
        price_raw = self.var_price.get().strip()
        if not qty_raw:
            r["qty"] = None
        else:
            qty = _parse_num(qty_raw)
            if qty is not None:
                r["qty"] = qty
        if not price_raw:
            r["unit_price"] = None
        else:
            price = _parse_num(price_raw)
            if price is not None:
                r["unit_price"] = price
        qty, price = r.get("qty"), r.get("unit_price")
        if qty not in (None, "") and price not in (None, ""):
            r["amount"] = round(float(qty) * float(price), 2)
            r["pieces"] = calc_pieces(r["amount"], r.get("product"), self.cfg.get("piece_unit_prices"))
        r["storage_card"], r["original_storage_card"] = cargo_owner_fields(r)
        self._refresh_list()
        self.listbox.selection_set(self._sel)

    def on_fill_month_end(self):
        if not self.records:
            return
        y = self.meta.get("year")
        m = self.meta.get("month")
        if not y or not m:
            messagebox.showinfo("无法填月末", "还不知道业务年月，请先识别或在文件名里带 2026年1月。", parent=self)
            return
        end = fill_month_end_dates(self.records, y, m)
        self.var_end.set("已填 " + end)
        self._refresh_list()
        self._on_select()

    def _toggle_key(self):
        self._key_shown = not self._key_shown
        self.key_entry.config(show="" if self._key_shown else "*")
        self.btn_key_eye.config(text="隐藏" if self._key_shown else "显示")

    def on_save_key(self):
        typed = self.var_key.get().strip()
        if not typed:
            self.var_status.set("上面的框是空的。把 API Key 贴进去，再点保存。")
            self.key_entry.focus_set()
            return
        try:
            mask = persist_key(typed)
        except Exception as e:
            messagebox.showerror("无法保存", str(e), parent=self)
            return
        self.cfg = load_config()
        self.var_key.set("")
        self.var_status.set("Key 已保存 " + mask + "。可以点识别当前表。")

    def _extract_rows(self, rows, info):
        extra_bits = [info.get("sheet") or ""]
        for row in rows or []:
            for v in row or []:
                if isinstance(v, str) and ("纤维" in v or "材料" in v):
                    extra_bits.append(v)
                    if len(extra_bits) >= 20:
                        break
            if len(extra_bits) >= 20:
                break
        extra_text = " ".join(extra_bits)
        filename = info.get("filename") or ""

        def local_chain(note):
            if not (looks_like_resale_chain(rows) or ("链条" in filename)):
                return None
            recs, meta = parse_rows(
                rows, config=self.cfg, filename=filename, extra_text=extra_text
            )
            if not recs:
                return None
            meta["model"] = note
            meta["empty_dates"] = sum(
                1
                for r in recs
                if not r.get("contract_date") or not r.get("notice_date") or not r.get("transfer_date")
            )
            return recs, meta

        # 扫描由 DeepSeek 做。没有 Key，或接口失败时，横排链条才退回本地解析。
        if deepseek_settings(self.cfg)["api_key"]:
            try:
                return detect_records(
                    rows, filename=filename, extra_text=extra_text, config=self.cfg
                )
            except Exception as e:
                fallback = local_chain("本地联条解析（DeepSeek 未扫成：" + str(e) + "）")
                if fallback:
                    return fallback
                raise
        fallback = local_chain("本地联条解析（未配置 API Key）")
        if fallback:
            return fallback
        return detect_records(rows, filename=filename, extra_text=extra_text, config=self.cfg)

    def on_scan_file(self):
        if self._busy:
            return
        path = filedialog.askopenfilename(
            parent=self,
            title="选择联条 Excel",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("全部", "*.*")],
        )
        if not path:
            return
        self._run_scan(lambda p=path: read_workbook_file(p))

    def on_scan(self):
        if self._busy:
            return
        try:
            rows, info = read_active_workbook()
        except Exception as e:
            if messagebox.askyesno(
                "读不到当前表",
                "没读到 WPS 里正在打开的表。\n"
                + str(e)
                + "\n\n先点一下 WPS 里那张表，再点「识别当前表」。\n要改成自己选一个表格文件吗？",
                parent=self,
            ):
                self.on_scan_file()
            else:
                self.var_status.set(str(e))
            return
        self._run_scan(lambda r=rows, i=info: (r, i))

    def _run_scan(self, loader):
        if self._busy:
            return
        self._busy = True
        self.cfg = load_config()
        self.var_status.set("正在让 DeepSeek 看懂整张表。公司、品名、数量和金额有的都带上，没有的留空…")
        self.update_idletasks()

        def work():
            err = None
            recs, meta, info = [], {}, {}
            try:
                rows, info = loader()
                recs, meta = self._extract_rows(rows, info)
            except Exception as e:
                err = e
            self.after(0, lambda e=err, r=recs, m=meta, i=info: self._scan_done(e, r, m, i))

        threading.Thread(target=work, daemon=True).start()

    def _scan_done(self, err, recs, meta, info):
        self._busy = False
        if err:
            self.var_status.set(str(err))
            messagebox.showerror("识别失败", str(err), parent=self)
            return
        for r in recs:
            r["_scan_product"] = r.get("product") or ""
            r["_scan_contract_date"] = r.get("contract_date") or ""
            r["_scan_notice_date"] = r.get("notice_date") or ""
            r["_scan_transfer_date"] = r.get("transfer_date") or ""
        self.records = recs
        self.meta = meta
        self.info = info
        found = meta.get("product") or ""
        values = list(self.cb_product["values"])
        if found and found not in values:
            self.cb_product["values"] = list(values) + [found]
        self.var_product.set(found or self._blank_product)
        self.var_end.set("日期默认留空")
        skipped = sum(1 for r in recs if r.get("cancelled"))
        self.var_status.set(
            f"{meta.get('model')} · {info.get('filename')}  {len(recs)} 笔"
            + (f"，{skipped} 笔取消" if skipped else "")
            + "。品类和日期默认空，要补再点增加"
        )
        self._refresh_list()
        if recs:
            self.listbox.selection_set(0)
            self._on_select()

    def on_gen(self):
        if self._busy:
            return
        self._commit_edit()
        if self.records and self._sel < len(self.records) and self.on_add_dates() is False:
            return
        if not self.records:
            messagebox.showinfo("请先识别", "先点「识别当前表」。", parent=self)
            return
        active = [r for r in self.records if not r.get("cancelled")]
        if not active:
            messagebox.showinfo("没有可生成的记录", "全部被标记为跳过。", parent=self)
            return
        out_dir = default_output_dir(self.info.get("fullname"))
        chosen = filedialog.askdirectory(parent=self, initialdir=out_dir, title="选择保存文件夹")
        if not chosen:
            return
        self._busy = True
        self.cfg = load_config()
        self.var_status.set(f"按范本填空生成 {len(active)} 笔…")
        recs = [dict(r) for r in self.records]
        cfg = self.cfg

        def work():
            err = None
            produced = []
            engine = ""
            try:
                produced, engine = generate_files(recs, chosen, config=cfg)
            except Exception as e:
                err = e
            self.after(0, lambda e=err, p=produced, g=engine, c=chosen: self._gen_done(e, p, g, c))

        threading.Thread(target=work, daemon=True).start()

    def _gen_done(self, err, produced, engine, chosen):
        self._busy = False
        if err:
            self.var_status.set(f"生成失败：{err}")
            messagebox.showerror("生成失败", str(err), parent=self)
            return
        self.var_status.set(f"已生成 {len(produced)} 份（{engine}）→ {chosen}")
        if messagebox.askyesno("完成", f"已按范本生成 {len(produced)} 份。\n是否打开文件夹？", parent=self):
            os.startfile(chosen)


def main():
    FloatBar().mainloop()


if __name__ == "__main__":
    main()
