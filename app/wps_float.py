"""财务人员使用的悬浮条与独立合同确认窗口。"""
from __future__ import annotations
import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from ai_detect import deepseek_settings, detect_records, masked_key
from api_setup import ApiKeyPanel
from batch_workflow import Batch, new_record, row_status
from excel_contract import DATE_FIELDS, FIELDS, BatchExportError, export_xlsx_to_pdf, parse_chain_deals, record_issues, _num, money
from transfer_sheet import PDF_LAYOUT_VERSION
from product_templates import PRODUCTS, profile, detect_product
from branding import BRAND, apply_icon, brand_header
from friendly_errors import explain, safe_detail
from generator import load_config
from office_bridge import default_output_dir, read_active_workbook, read_workbook_file

VERSION = "0.3.3"
BG, INK, ACCENT = "#f4f6f8", "#18382f", "#17634b"


class FloatBar(tk.Tk):
    def __init__(self, withdrawn=False):
        super().__init__()
        self.withdrawn = withdrawn
        if withdrawn:
            self.withdraw()
        self.title("联条合同 " + VERSION + ' · ' + BRAND)
        apply_icon(self)
        self.configure(bg=BG)
        self.attributes("-topmost", True)
        self.resizable(False, False)
        self.events = queue.Queue()
        self.busy = False
        self.review = None
        self.api_window = None
        self.current_id = None
        self.loading = False
        self.batch = Batch()
        self.restore_error = None
        try:
            self.batch = Batch.restore()
        except Exception as error:
            self.restore_error = error
        self.key_status = tk.StringVar()
        self.status = tk.StringVar(value="先打开链条 Excel，再识别；也可以直接选择文件。")
        frame = ttk.Frame(self, padding=12)
        frame.pack(fill="both", expand=True)
        self.brand_header = brand_header(frame, compact=True)
        row = ttk.Frame(frame)
        row.pack(pady=8)
        for text, command in (("识别当前表", self.scan_active), ("选择 Excel 文件", self.scan_file),
                              ("查看待确认合同", self.show_review), ("API 设置", self.show_api)):
            ttk.Button(row, text=text, command=command).pack(side="left", padx=3)
        ttk.Label(frame, textvariable=self.key_status, foreground=ACCENT).pack(anchor="w")
        self.scan_product = tk.StringVar(value='自动识别')
        choose = ttk.Frame(frame)
        choose.pack(fill='x', pady=4)
        ttk.Label(choose, text='本次品类：').pack(side='left')
        ttk.Combobox(choose, textvariable=self.scan_product, values=['自动识别', *PRODUCTS], state='readonly', width=24).pack(side='left')
        ttk.Label(frame, textvariable=self.status, wraplength=540).pack(anchor="w", pady=(6, 0))
        self.refresh_key()
        self.after(100, self.poll)
        self.protocol("WM_DELETE_WINDOW", self.close)
        if self.restore_error:
            self.after(200, lambda: self.error(self.restore_error, "恢复上次草稿"))

    def close(self):
        if self.busy:
            messagebox.showinfo("操作进行中", "请等本次操作完成后再关闭，已保存的文件会保留。", parent=self)
            return
        if not self.commit_editor():
            return
        try:
            self.batch.persist()
        except Exception as error:
            self.error(error, "保存草稿")
            return
        self.destroy()

    def error(self, error, action, saved=""):
        win = tk.Toplevel(self)
        win.title(action + "提示")
        win.geometry("620x300")
        win.attributes("-topmost", True)
        ttk.Label(win, text=explain(error, action, saved), wraplength=570, justify="left", padding=18).pack(fill="x")
        details = tk.Text(win, height=5, wrap="word")
        details.insert("1.0", safe_detail(error))
        details.configure(state="disabled")
        def toggle():
            if details.winfo_manager():
                details.pack_forget()
            else:
                details.pack(fill="both", expand=True, padx=18, pady=6)
        ttk.Button(win, text="展开／收起技术详情", command=toggle).pack(anchor="w", padx=18)
        ttk.Button(win, text="知道了", command=win.destroy).pack(anchor="e", padx=18, pady=12)

    def refresh_key(self):
        try:
            settings = deepseek_settings()
            self.key_status.set("API Key 已保存 " + masked_key(settings["api_key"]) if settings["api_key"]
                                else "尚未保存 API Key；标准条板链条可直接识别。")
        except Exception as error:
            self.key_status.set("API 设置暂时无法读取，请打开设置检查。")
            self.status.set(explain(error, "读取设置"))

    def show_api(self):
        if self.busy:
            return
        if self.api_window and self.api_window.winfo_exists():
            self.api_window.lift()
            return
        win = self.api_window = tk.Toplevel(self)
        if self.withdrawn:
            win.withdraw()
        win.title("API 设置 — 填写与测试 · 问造社")
        win.attributes("-topmost", True)
        brand_header(win)
        panel = ApiKeyPanel(win, on_saved=self.refresh_key)
        panel.pack(fill="both", expand=True, padx=18, pady=18)
        ttk.Label(win, text="“已保存”表示写入本机；“测试通过”表示识别服务可用。", padding=10).pack()

    def pending_key(self):
        if self.api_window and self.api_window.winfo_exists():
            panels = [w for w in self.api_window.winfo_children() if isinstance(w, ApiKeyPanel)]
            if panels and panels[0].var_key.get().strip():
                if not messagebox.askyesno("新 Key 尚未保存", "先保存 API 设置中的新 Key，再继续识别吗？", parent=self):
                    return False
                if not panels[0].save():
                    return False
        return True

    def poll(self):
        try:
            while True:
                callback, args = self.events.get_nowait()
                try:
                    callback(*args)
                except Exception as error:
                    self.busy = False
                    self.error(error, "更新操作结果", "此前已经保存的 Excel 文件仍保留。")
        except queue.Empty:
            pass
        self.after(100, self.poll)

    def background(self, label, function, done):
        if self.busy:
            return
        self.busy = True
        self.status.set(label)
        self.refresh_table()
        def work():
            try:
                result = function()
            except Exception as error:
                self.events.put((self.background_failed, (error, label)))
            else:
                self.events.put((self.background_done, (done, result)))
        threading.Thread(target=work, daemon=True).start()

    def background_done(self, done, result):
        self.busy = False
        done(result)
        self.refresh_table()

    def background_failed(self, error, label):
        self.busy = False
        self.status.set("操作未完成，请查看提示；已保存的 Excel 不受影响。")
        self.refresh_table()
        self.error(error, label)

    def can_scan(self):
        if self.busy or not self.commit_editor() or not self.pending_key():
            return False
        return not self.batch.records or messagebox.askyesno("重新识别", "重新识别会替换当前待确认列表。已生成的 Excel 和 PDF 保留。继续吗？", parent=self)

    def scan_active(self):
        if not self.can_scan():
            return
        try:
            rows, info = read_active_workbook()  # COM stays on the UI thread.
        except Exception as error:
            self.error(error, "读取当前表")
            return
        self.scan_rows(rows, info)

    def scan_file(self):
        if not self.can_scan():
            return
        path = filedialog.askopenfilename(parent=self, title="选择链条 Excel", filetypes=[("Excel 文件", "*.xlsx *.xlsm")])
        if not path:
            return
        chosen_product = self.scan_product.get()
        def read():
            rows, info = read_workbook_file(path)
            return self.extract(rows, info, chosen_product)
        self.background("正在读取并识别链条表…", read, self.scan_done)

    def scan_rows(self, rows, info):
        chosen_product = self.scan_product.get()
        self.background("正在识别链条表…", lambda: self.extract(rows, info, chosen_product), self.scan_done)

    def extract(self, rows, info, chosen_product='自动识别'):
        source = str(info.get("filename", "")) + " " + " ".join(str(v) for row in rows for v in row if isinstance(v, str))
        product = chosen_product if chosen_product in PRODUCTS else detect_product(source)
        if not product:
            raise ValueError("无法确定本次品类，请在悬浮条的“本次品类”中选择后重新识别。")
        deals, _companies = parse_chain_deals(rows, product)
        if not deals:
            cfg = load_config()
            if not deepseek_settings(cfg)["api_key"]:
                raise ValueError("没有识别出标准条板链条。请核对公司、数量、单价行；其他布局可在 API 设置中保存 Key 后再识别。")
            deals, _meta = detect_records(rows, filename=info.get("filename", ""), config=cfg)
        if not deals:
            raise ValueError("表格中未找到买卖记录，请检查是否选择了正确的工作表。")
        for d in deals:
            d['product'] = product
            d['unit'] = profile(product)['unit']
            d.setdefault('specification', '')
            d['original_card'] = ''
            d['current_card'] = ''
        return deals, info

    def scan_done(self, result):
        deals, info = result
        self.batch = Batch([new_record(d, i) for i, d in enumerate(deals, 1)], info)
        self.batch.persist()
        self.current_id = None
        self.status.set(f"识别出 {len(deals)} 份候选合同，请逐份确认。原始表格未修改。")
        self.show_review()

    def show_review(self):
        self.attributes("-topmost", False)
        if self.review and self.review.winfo_exists():
            self.review.lift()
            return
        win = self.review = tk.Toplevel(self)
        if self.withdrawn:
            win.withdraw()
        win.title("三页合同批量确认 — 先保存 Excel，再导出完整套件 PDF")
        height = min(850, self.winfo_screenheight()-90)
        win.geometry(f"1320x{height}")
        win.minsize(960, min(740,height))
        win.protocol("WM_DELETE_WINDOW", self.close_review)
        outer = ttk.Frame(win, padding=14)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="1 确认三页文书信息     2 保存 Excel 并检查     3 导出三页合同 PDF", font=("Microsoft YaHei", 12, "bold")).pack(anchor="w")
        self.summary = tk.StringVar()
        ttk.Label(outer, textvariable=self.summary, foreground=ACCENT).pack(anchor="w", pady=8)
        top = ttk.Frame(outer)
        top.pack(fill="x", pady=(0, 8))
        for label, command in (("全选", lambda: self.select_all(True)), ("全不选", lambda: self.select_all(False)),
                               ("批量合同号／日期", self.show_sequence_dialog),
                               ("下一项待确认", self.next_issue), ("确认全部勾选", self.confirm_selected)):
            ttk.Button(top, text=label, command=command).pack(side="left", padx=(0, 6))
        table = ttk.Frame(outer)
        table.pack(fill="both", expand=True)
        columns = ("selected", "index", "seller", "buyer", "qty", "unit", "price", "amount", "date", "notice_date", "transfer_date", "status")
        self.tree = ttk.Treeview(table, columns=columns, show="headings", selectmode="browse", height=10)
        for col, label, width in zip(columns, ("生成", "序号", "卖方", "买方", "数量", "单位", "含税单价", "含税金额", "合同日期", "签发日期", "过户／截止日", "处理状态"),
                                     (48, 48, 200, 200, 65, 65, 90, 100, 100, 100, 100, 155)):
            self.tree.heading(col, text=label)
            self.tree.column(col, width=width, minwidth=width, stretch=col in ("seller", "buyer", "status"))
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(table, orient="horizontal", command=self.tree.xview)
        horizontal.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        table.rowconfigure(0, weight=1)
        table.columnconfigure(0, weight=1)
        self.tree.tag_configure("pending", foreground="#975512")
        self.tree.tag_configure("failed", foreground="#aa2222")
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Button-1>", self.toggle_row)
        self.tree.bind("<Double-1>", self.focus_cell)
        editor = ttk.LabelFrame(outer, text="选中合同后直接修改；日期支持 2026-12-09 或 26.12.9（两位年份按 2000—2099 年转换）", padding=10)
        editor.pack(fill="x", pady=10)
        self.variables, self.entries = {}, {}
        for i, (field, label) in enumerate(FIELDS.items()):
            r, col = divmod(i, 3)
            ttk.Label(editor, text=label).grid(row=r, column=col*2, sticky="w", padx=4, pady=6)
            var = self.variables[field] = tk.StringVar()
            entry = self.entries[field] = (ttk.Combobox(editor, textvariable=var, values=list(PRODUCTS), state='readonly', width=22)
                                          if field == 'product' else ttk.Entry(editor, textvariable=var, width=28 if field in ("seller", "buyer") else 20))
            if field == 'product':
                entry.bind('<<ComboboxSelected>>', self.change_product)
            entry.grid(row=r, column=col*2+1, sticky="ew", padx=4)
            entry.bind("<Return>", lambda e: self.apply_editor())
        for col in (1, 3, 5):
            editor.columnconfigure(col, weight=1)
        self.question = tk.StringVar(value="选中一份合同，核对后点击确认。")
        ttk.Label(outer, textvariable=self.question, wraplength=1100, foreground="#975512").pack(anchor="w")
        row = ttk.Frame(outer)
        row.pack(fill="x", pady=8)
        self.action_buttons = []
        for label, command in (("保存本份修改", self.apply_editor), ("确认本份／处理空项", self.confirm_current),
                               ("查看本份错误", self.row_error), ("打开本份 Excel", self.open_current)):
            button = ttk.Button(row, text=label, command=command)
            button.pack(side="left", padx=(0, 6))
            self.action_buttons.append(button)
        bottom = ttk.Frame(outer)
        bottom.pack(fill="x", pady=(8, 0))
        for label, command in (("保存合同 Excel", self.save_excel), ("打开保存文件夹", self.open_folder),
                               ("导出合同 PDF／重试失败项", self.export_pdf)):
            button = ttk.Button(bottom, text=label, command=command)
            button.pack(side="left", padx=(0, 8))
            self.action_buttons.append(button)
        ttk.Label(outer, textvariable=self.status, wraplength=1100).pack(anchor="w", pady=(8, 0))
        ttk.Label(outer, text='问造社出品', foreground='#647782', font=('Microsoft YaHei', 8)).pack(anchor='e', pady=(3, 0))
        self.refresh_table()
        if self.batch.records:
            self.tree.selection_set(self.batch.records[0]["id"])

    def close_review(self):
        if self.busy:
            return
        if self.commit_editor():
            self.batch.persist()
            self.review.destroy()
            self.review = None
            self.current_id = None
            self.attributes("-topmost", True)

    def show_sequence_dialog(self):
        if self.busy:
            return
        self.commit_editor()
        selected = self.batch.selected()
        if not selected:
            messagebox.showinfo('先勾选合同', '请勾选需要排列的合同；未勾选的合同不会占用编号和日期。', parent=self.review)
            return
        win = tk.Toplevel(self.review)
        if self.withdrawn:
            win.withdraw()
        win.title('批量填写合同号和签订日期')
        win.geometry('700x560')
        win.minsize(620, 500)
        win.transient(self.review)
        body = ttk.Frame(win, padding=16)
        body.pack(fill='both', expand=True)
        ttk.Label(body, text=f'按列表顺序填写已勾选的 {len(selected)} 份合同，每份日期递增一天。', wraplength=650).pack(anchor='w')
        form = ttk.Frame(body)
        form.pack(fill='x', pady=10)
        start_no = tk.StringVar(value=selected[0].get('contract_no') or '')
        start_day = tk.StringVar(value=selected[0].get('contract_date') or '')
        width = tk.StringVar()
        weekends = tk.BooleanVar(value=True)
        for row, (label, variable) in enumerate((('起始合同号',start_no),('起始签订日期',start_day),('流水号位数（可留空）',width))):
            ttk.Label(form,text=label).grid(row=row,column=0,sticky='w',pady=5)
            ttk.Entry(form,textvariable=variable,width=36).grid(row=row,column=1,sticky='ew',padx=8)
        form.columnconfigure(1,weight=1)
        ttk.Checkbutton(body,text='跳过周六、周日（起始日期在周末时顺延至周一）',variable=weekends).pack(anchor='w')
        ttk.Label(body,text='如 HT202612001 的流水号位数填 3，只递增末尾 001；留空时递增末尾整段数字。\n这里只排列合同号和签订日期；签发日期、过户日期保留原值。',wraplength=650).pack(anchor='w',pady=8)
        tree = ttk.Treeview(body,columns=('index','number','date'),show='headings',height=7)
        for col,label,col_width in (('index','原列表序号',90),('number','排列后的合同号',300),('date','签订日期',150)):
            tree.heading(col,text=label)
            tree.column(col,width=col_width)
        tree.pack(fill='both',expand=True)
        status = tk.StringVar()
        ttk.Label(body,textvariable=status,foreground='#975512',wraplength=650).pack(anchor='w',pady=7)
        buttons = ttk.Frame(body)
        buttons.pack(fill='x')
        def preview(*_args):
            tree.delete(*tree.get_children())
            try:
                plan = self.batch.sequence_preview(start_no.get(),start_day.get(),weekends.get(),width.get().strip())
            except ValueError as error:
                status.set(str(error))
                apply_button.configure(state='disabled')
                return None
            for item in plan[:50]:
                tree.insert('','end',values=(item['index'],item['contract_no'],item['contract_date']))
            status.set(f'将写入 {len(plan)} 份合同'+('，预览显示前 50 份。' if len(plan)>50 else '。')+'写入后仍可逐份手动修改。')
            apply_button.configure(state='normal')
            return plan
        def apply():
            plan = preview()
            if not plan:
                return
            lookup = {r['id']:r for r in selected}
            overwritten = sum(any(str(lookup[item['id']].get(k) or '').strip() and str(lookup[item['id']].get(k)).strip()!=item[k]
                                  for k in ('contract_no','contract_date')) for item in plan)
            if overwritten and not messagebox.askyesno('确认覆盖已有合同号／日期',f'其中 {overwritten} 份已有合同号或日期会被替换。\n其他字段保留，写入后仍能手动修改。\n确定按当前预览排列吗？',parent=win):
                return
            try:
                self.batch.apply_sequence(start_no.get(),start_day.get(),weekends.get(),width.get().strip())
            except Exception as error:
                self.error(error,'批量填写合同号和日期')
                return
            current = self.record()
            if current:
                for key in ('contract_no','contract_date'):
                    self.variables[key].set(current.get(key) or '')
            win.destroy()
            self.refresh_table()
            self.show_question()
            self.status.set(f'已排列 {len(plan)} 份合同的编号及签订日期，可在列表下方逐份修改。请保存新版 Excel 后导出。')
        ttk.Button(buttons,text='取消',command=win.destroy).pack(side='left')
        apply_button=ttk.Button(buttons,text='应用到勾选合同',command=apply)
        apply_button.pack(side='right')
        for variable in (start_no,start_day,width,weekends):
            variable.trace_add('write',preview)
        preview()
        if not self.withdrawn:
            win.grab_set()
        self.sequence_dialog = win
        self.sequence_inputs = dict(number=start_no, date=start_day, width=width, skip_weekends=weekends)
        self.sequence_apply_button = apply_button

    def record(self, record_id=None):
        return next((r for r in self.batch.records if r["id"] == (record_id or self.current_id)), None)

    def commit_editor(self):
        if self.busy or not self.review or not self.review.winfo_exists() or not self.current_id:
            return True
        r = self.record()
        if r is not None:
            values = {k: v.get().strip() for k, v in self.variables.items()}
            self.batch.edit(r, values)
            for field in DATE_FIELDS:
                if r.get(field) != values.get(field):
                    self.variables[field].set(r.get(field) or "")
            self.batch.persist()
        return True

    def apply_editor(self):
        if not self.busy and self.commit_editor():
            self.refresh_table()
            self.show_question()

    def change_product(self, _event=None):
        if self.busy:
            return
        self.variables['unit'].set(profile(self.variables['product'].get())['unit'])
        self.variables['specification'].set('')
        self.apply_editor()
        self.status.set('品类已更换，单位已按模板更新；请重新核对规格型号，原存储卡号需人工填写。')

    def on_select(self, _event=None):
        if self.loading or self.busy:
            return
        sel = self.tree.selection()
        if not sel:
            return
        if sel[0] != self.current_id:
            self.commit_editor()
            self.current_id = sel[0]
            r = self.record()
            for k, var in self.variables.items():
                value = r.get(k)
                var.set("" if value is None else str(value))
        self.show_question()

    def show_question(self):
        r = self.record()
        if r:
            issues = record_issues(r)
            self.question.set(f"第 {r['index']} 份：" + (issues[0][1] if issues else "信息齐全，可以直接保存 Excel。") +
                              f"  来源：原表第 {r.get('source_row', '?')} 行、第 {r.get('source_col', '?')} 列。")

    def focus_cell(self, event):
        if self.busy:
            return
        mapping = {"#3": "seller", "#4": "buyer", "#5": "qty", "#7": "unit_price", "#9": "contract_date", "#10": "notice_date", "#11": "transfer_date"}
        field = mapping.get(self.tree.identify_column(event.x))
        if field:
            self.entries[field].focus_set()

    def toggle_row(self, event):
        if self.busy or self.tree.identify_column(event.x) != "#1":
            return
        r = self.record(self.tree.identify_row(event.y))
        if r:
            self.commit_editor()
            r["selected"] = not r.get("selected")
            self.batch.persist()
            self.refresh_table()
            return "break"

    def select_all(self, selected):
        if self.busy:
            return
        self.commit_editor()
        for r in self.batch.records:
            r["selected"] = selected
        self.batch.persist()
        self.refresh_table()

    def refresh_table(self):
        if not self.review or not self.review.winfo_exists():
            return
        self.loading = True
        for r in self.batch.records:
            qty, price = _num(r.get("qty")), _num(r.get("unit_price"))
            amount = f"{money(qty*price):,.2f}" if qty is not None and price is not None else "待确认"
            values = ("是" if r.get("selected") else "否", r["index"], r.get("seller") or "待填写", r.get("buyer") or "待填写",
                      r.get("qty") if r.get("qty") is not None else "待填写", r.get("unit") or "待填写",
                      r.get("unit_price") if r.get("unit_price") is not None else "待填写", amount,
                      *(r.get(field) or ("已确认留空" if field in r.get("confirmed_blank", []) else "待填写") for field in DATE_FIELDS), row_status(r))
            tag = "failed" if r.get("error") else "pending" if not r.get("reviewed") else ""
            if self.tree.exists(r["id"]):
                self.tree.item(r["id"], values=values, tags=(tag,))
            else:
                self.tree.insert("", "end", iid=r["id"], values=values, tags=(tag,))
        valid = {r["id"] for r in self.batch.records}
        for item in self.tree.get_children():
            if item not in valid:
                self.tree.delete(item)
        selected = self.batch.selected()
        pending = sum(not r.get("reviewed") or bool(record_issues(r)) for r in selected)
        self.summary.set(f"共 {len(self.batch.records)} 份候选合同，已勾选 {len(selected)} 份，待确认 {pending} 份。每份 PDF 包含购销合同、通知书、过户入库单，共三页。")
        for button in self.action_buttons:
            button.configure(state="disabled" if self.busy else "normal")
        for field, entry in self.entries.items():
            entry.configure(state="disabled" if self.busy else "readonly" if field == 'product' else "normal")
        self.loading = False

    def next_issue(self):
        if self.busy:
            return
        self.commit_editor()
        records = self.batch.selected()
        current = next((i for i, r in enumerate(records) if r["id"] == self.current_id), -1)
        for r in records[current + 1:] + records[:current + 1]:
            if not r.get("reviewed") or record_issues(r):
                self.tree.selection_set(r["id"])
                self.tree.see(r["id"])
                self.on_select()
                issues = record_issues(r)
                if issues:
                    self.entries[issues[0][0]].focus_set()
                return
        self.status.set("勾选的合同信息均已确认，可以保存 Excel。")

    def confirm_records(self, records, after_confirm=None):
        if not records or self.busy:
            return
        self.commit_editor()
        blanks = []
        for r in records:
            candidate = {**r, "confirmed_blank": list(FIELDS)}
            issues = record_issues(candidate)
            if issues:
                self.tree.selection_set(r["id"])
                self.tree.see(r["id"])
                self.on_select()
                field, reason = issues[0]
                self.entries[field].focus_set()
                self.entries[field].selection_range(0, "end")
                self.status.set(f"第 {r['index']} 份合同的{FIELDS[field]}需要修改：{reason}")
                self.refresh_table()
                messagebox.showwarning(f"第 {r['index']} 份合同：{FIELDS[field]}需要修改",
                                       f"{reason}\n\n已定位到下方的“{FIELDS[field]}”输入框。修改后可直接点击“保存合同 Excel”。\n其他已填写的信息均保留。",
                                       parent=self.review)
                return
            labels = [FIELDS[k] for k, _reason in record_issues(r)
                      if (r.get(k) is None or str(r[k]).strip() == "") and k not in r.get('confirmed_blank', [])]
            if labels:
                blanks.append(f"第 {r['index']} 份：{'、'.join(labels)}")
        def finish():
            for r in records:
                self.batch.confirm(r)
            self.batch.persist()
            self.refresh_table()
            self.show_question()
            self.status.set(f"已确认 {len(records)} 份合同，空项按你的选择保留。")
            if after_confirm:
                after_confirm()
        if not blanks:
            finish()
            return
        win = tk.Toplevel(self.review)
        win.title("这些信息仍为空，请填写或明确确认留空")
        win.geometry("630x420")
        ttk.Label(win, text="以下空项将原样保留在 Excel 和 PDF 中，不会自动补日期或数字。", wraplength=590, padding=12).pack()
        text = tk.Text(win, wrap="word", height=15)
        text.pack(fill="both", expand=True, padx=12)
        text.insert("1.0", "\n".join(blanks))
        text.configure(state="disabled")
        buttons = ttk.Frame(win, padding=12)
        buttons.pack(fill="x")
        def return_to_edit():
            win.destroy()
            for record in records:
                issues = record_issues(record)
                if issues:
                    self.tree.selection_set(record["id"])
                    self.tree.see(record["id"])
                    self.on_select()
                    self.entries[issues[0][0]].focus_set()
                    break
        def accept_blanks():
            win.destroy()
            finish()
        ttk.Button(buttons, text="返回填写缺项", command=return_to_edit).pack(side="left")
        ttk.Button(buttons, text="确认以上空项留空", command=accept_blanks).pack(side="right")
        win.transient(self.review)
        win.grab_set()

    def confirm_current(self):
        r = self.record()
        if r:
            self.confirm_records([r])

    def confirm_selected(self):
        self.confirm_records(self.batch.selected())

    def row_error(self):
        r = self.record()
        if r and r.get("error"):
            self.error(RuntimeError(r["error"]), f"第 {r['index']} 份合同", "Excel 文件已保留。" if r.get("xlsx") else "其他已保存的合同不受影响。")

    def save_excel(self):
        if self.busy:
            return
        self.commit_editor()
        selected = self.batch.selected()
        if not selected:
            messagebox.showinfo("先选择合同", "请勾选需要生成的合同。", parent=self.review)
            return
        if any(not r.get("reviewed") or record_issues(r) for r in selected):
            self.confirm_records(selected, after_confirm=self.save_excel)
            return
        folder = filedialog.askdirectory(parent=self.review, title="选择合同保存位置（每次保存新建批次文件夹）",
                                         initialdir=os.path.dirname(default_output_dir(self.batch.info.get("fullname"))))
        if folder:
            self.background("正在保存合同 Excel…", lambda: self.batch.save_selected(folder), self.excel_done)

    def excel_done(self, folder):
        failed = [r for r in self.batch.selected() if r.get("error")]
        self.status.set(f"Excel 保存完成：{len(self.batch.selected())-len(failed)} 份成功，{len(failed)} 份未完成。请打开检查、保存并关闭后导出 PDF。")
        if failed:
            self.error(RuntimeError(failed[0]["error"]), f"第 {failed[0]['index']} 份 Excel 保存", "其他成功文件已保留。")

    def open_current(self):
        if self.busy:
            return
        r = self.record()
        if r and r.get("xlsx") and os.path.isfile(r["xlsx"]):
            os.startfile(r["xlsx"])
        else:
            messagebox.showinfo("尚未保存", "请先点击保存合同 Excel。", parent=self.review)

    def open_folder(self):
        r = self.record() or next(iter(self.batch.selected()), None)
        if r and r.get("xlsx") and os.path.isdir(os.path.dirname(r["xlsx"])):
            os.startfile(os.path.dirname(r["xlsx"]))

    def export_pdf(self):
        if self.busy:
            return
        self.commit_editor()
        if not self.batch.selected():
            return
        try:
            ready, changed = self.batch.prepare_export()
        except Exception as error:
            self.error(error, "准备导出 PDF", "原 Excel 和已生成的 PDF 均保留。")
            return
        if changed:
            self.current_id = None
            self.refresh_table()
            self.tree.selection_set(changed[0]["id"])
            self.on_select()
            self.status.set(f"有 {len(changed)} 份 Excel 已修改或尚未确认。已读取实际文件，请核对后再次确认；不会覆盖你在 Excel 中的修改。")
            messagebox.showinfo("请确认实际 Excel 内容", self.status.get(), parent=self.review)
            return
        if not ready:
            self.status.set("勾选合同的 PDF 均已生成，无需重复导出。")
            return
        def work():
            lookup = {r["xlsx"]: r for r in ready}
            def result(value):
                r = lookup[value["xlsx"]]
                r.update(pdf=value["pdf"], error=value["error"], pdf_hash=r["xlsx_hash"] if value["pdf"] else "",
                         pdf_layout_version=PDF_LAYOUT_VERSION if value["pdf"] else "")
                self.batch.persist()
                self.events.put((self.progress, (r["index"],)))
            try:
                export_xlsx_to_pdf(list(lookup), on_result=result)
            except BatchExportError:
                pass
            return ready
        self.background(f"正在导出 {len(ready)} 份三页合同 PDF…", work, self.pdf_done)

    def progress(self, index):
        self.status.set(f"已处理第 {index} 份合同，正在继续…")
        self.refresh_table()

    def pdf_done(self, records):
        failed = [r for r in records if r.get("error")]
        self.status.set(f"本次 PDF 导出：{len(records)-len(failed)} 份成功，{len(failed)} 份未完成。Excel 均保留；可查看错误后仅重试失败项。")
        if failed:
            self.error(RuntimeError(failed[0]["error"]), f"第 {failed[0]['index']} 份 PDF 导出", "Excel 与其他成功 PDF 均保留。")


def main():
    FloatBar().mainloop()


if __name__ == "__main__":
    main()
