"""Frozen-package startup check. Uses a temporary profile and no API requests."""
import json
import os
import tempfile
from pathlib import Path


def run(output):
    result = {"ok": False, "checks": []}
    app = None
    original_appdata = os.environ.get("APPDATA")
    try:
        with tempfile.TemporaryDirectory(prefix="liantiao-startup-") as profile:
            os.environ["APPDATA"] = profile
            import tkinter
            from tkinter import filedialog, messagebox, ttk
            import win32timezone
            import pythoncom
            import win32com.client
            import importlib
            dependencies = ("openpyxl", "pypdf", "docx", "lxml.etree", "PIL.Image", "reportlab.pdfgen.canvas",
                            "win32com.client.dynamic", "win32api", "excel_contract", "legacy_wps_float")
            for dependency in dependencies:
                importlib.import_module(dependency)
            result["dependencies"] = ["tkinter", "win32timezone", "pythoncom", "win32com.client", *dependencies]
            from wps_float import FloatBar, VERSION
            from batch_workflow import new_record
            result["version"] = VERSION
            result["checks"].append("tkinter and Office modules import")
            app = FloatBar(withdrawn=True)
            app.update_idletasks()
            from branding import logo_path, BRAND
            assert logo_path().is_file()
            assert app._brand_icon.width() > 0 and app._brand_icon.height() > 0
            assert app.brand_header.winfo_exists() and BRAND in app.title()
            result['checks'].append('original brand logo loads, window icon and brand header initialize')
            result["tcl_version"] = app.tk.call("info", "patchlevel")
            result["checks"].append("actual FloatBar initializes")
            app.batch.records = [new_record({"seller": "测试卖方有限公司", "buyer": "测试买方有限公司",
                                            "qty": 1, "unit_price": 2, "contract_date": "2026-12-09",
                                            "contract_no": "STARTUP-CHECK", "notice_no": "NOTICE-CHECK",
                                            "notice_date": "26.12.5", "transfer_date": "26.12.6", 'original_card': '001-QA', 'current_card': '000-CURRENT-QA'}, 1)]
            app.show_review()
            app.update_idletasks()
            assert len(app.tree.get_children()) == 1
            assert app.review.winfo_exists()
            result["checks"].append("batch confirmation window and table initialize")
            # Exercise the exact UI path that previously displayed a vague block:
            # shorthand date -> click Save Excel without a separate Confirm click.
            app.on_select()
            app.variables["contract_date"].set("26.12.4")
            app.variables["contract_no"].set("44444")
            old_directory = filedialog.askdirectory
            old_warning = messagebox.showwarning
            old_background = app.background
            warnings = []
            try:
                filedialog.askdirectory = lambda **kwargs: str(Path(profile) / "contracts")
                messagebox.showwarning = lambda title, message, **kwargs: warnings.append((title, message))
                app.background = lambda label, function, done: done(function())
                app.save_excel()
                record = app.batch.records[0]
                assert record["reviewed"] and record["contract_date"] == "2026-12-04"
                assert record["xlsx"] and Path(record["xlsx"]).is_file()
                from openpyxl import load_workbook
                book = load_workbook(record["xlsx"])
                try:
                    assert book["购销合同"]["B54"].value.date().isoformat() == "2026-12-04"
                    assert book.sheetnames == ["购销合同", "货转通知书", "过户入库单"]
                    assert book["货转通知书"]["C37"].value.date().isoformat() == "2026-12-05"
                    assert book["过户入库单"]["H8"].value.date().isoformat() == "2026-12-06"
                    assert book["购销合同"].row_dimensions[54].height >= 27
                finally:
                    book.close()
                app.variables["contract_date"].set("12.3")
                app.save_excel()
                assert warnings and "缺少年份" in warnings[-1][1]
                assert "合同日期" in warnings[-1][0]
                assert app.variables["contract_date"].get() == "12.3"
            finally:
                filedialog.askdirectory = old_directory
                messagebox.showwarning = old_warning
                app.background = old_background
            result["checks"].append("shorthand date and Save Excel work without a separate confirmation click")
            result["checks"].append("missing year explains the exact field and preserves user input")
            result["checks"].append("three editable document sheets with independent dates and full signature row")
            app.variables['product'].set('毫米波雷达')
            app.change_product()
            assert app.variables['unit'].get() == '个'
            assert app.variables['specification'].get() == ''
            app.variables['unit'].set('台')
            app.variables['specification'].set('QA-MODEL-FROZEN')
            app.variables['contract_date'].set('26.12.4')
            try:
                filedialog.askdirectory = lambda **kwargs: str(Path(profile)/'radar')
                app.background = lambda label, function, done: done(function())
                app.save_excel()
                book=load_workbook(app.batch.records[0]['xlsx'])
                try:
                    assert book['购销合同']['D11'].value == '台'
                    assert book['购销合同']['B11'].value == 'QA-MODEL-FROZEN'
                    assert book['过户入库单']['H6'].value == '001-QA'
                    assert book['过户入库单']['B14'].value == '000-CURRENT-QA'
                finally:
                    book.close()
            finally:
                filedialog.askdirectory=old_directory
                app.background=old_background
            result['checks'].append('product switch, custom unit, specification and manual card survive UI save')
            app.show_api()
            from api_setup import ApiKeyPanel
            panel = next(w for w in app.api_window.winfo_children() if isinstance(w, ApiKeyPanel))
            panel.var_key.set("sk-startup-check-only")
            assert panel.save()
            assert panel.var_key.get() == ""
            assert "已保存" in panel.saved_state.get()
            assert "已保存" in app.key_status.get()
            result["checks"].append("Key save shows persistent saved status with empty entry")
            seed=dict(app.batch.records[0])
            app.batch.records.extend([new_record(seed,2),new_record(seed,3)])
            app.refresh_table()
            app.show_sequence_dialog()
            assert app.sequence_dialog.winfo_exists()
            app.sequence_inputs['number'].set('QA009')
            app.sequence_inputs['date'].set('2026-12-18')
            app.sequence_inputs['width'].set('3')
            original_confirm=messagebox.askyesno
            try:
                messagebox.askyesno=lambda *args,**kwargs: True
                app.sequence_apply_button.invoke()
            finally:
                messagebox.askyesno=original_confirm
            assert [r['contract_no'] for r in app.batch.records]==['QA009','QA010','QA011']
            assert [r['contract_date'] for r in app.batch.records]==['2026-12-18','2026-12-21','2026-12-22']
            app.variables['contract_no'].set('MANUAL-QA')
            app.variables['contract_date'].set('2026-12-25')
            app.apply_editor()
            assert app.batch.records[0]['contract_no']=='MANUAL-QA'
            assert app.batch.records[0]['contract_date']=='2026-12-25'
            assert app.batch.records[1]['contract_date']=='2026-12-21'
            result['checks'].append('bulk scheduling dialog, Friday-to-Monday dates, and independent manual edits')
            app.update_idletasks()
            app.destroy()
            app = None
            result["ok"] = True
    except Exception as error:
        result["error"] = f"{type(error).__name__}: {error}"
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        if original_appdata is None:
            os.environ.pop("APPDATA", None)
        else:
            os.environ["APPDATA"] = original_appdata
    Path(output).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if result["ok"] else 1
