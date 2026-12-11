"""读取当前 WPS/Excel 或文件；普通 xlsx 读取不依赖 COM。"""
from __future__ import annotations
import os

PROG_IDS = ("Ket.Application", "ET.Application", "Excel.Application")


def _com_init():
    import pythoncom
    import win32timezone  # noqa: F401 -- explicitly included in the installer.
    pythoncom.CoInitialize()


def _pick_workbook(app):
    wb = getattr(app, "ActiveWorkbook", None)
    if wb is not None:
        return wb
    return app.Workbooks(int(app.Workbooks.Count)) if int(app.Workbooks.Count) else None


def get_spreadsheet_app():
    import win32com.client
    errors = []
    for prog in PROG_IDS:
        try:
            app = win32com.client.GetActiveObject(prog)
            if _pick_workbook(app) is not None:
                return app, prog
            errors.append(f"{prog}: 没有打开工作簿")
        except Exception as error:
            errors.append(f"{prog}: {error}")
    raise RuntimeError("没有检测到已打开的 WPS 表格或 Excel。\n" + "\n".join(errors))


def _used_values(sheet):
    used = sheet.UsedRange
    data = used.Value
    if data is None:
        return []
    if not isinstance(data, (tuple, list)):
        return [[data]]
    if data and isinstance(data[0], (tuple, list)):
        return [list(row) for row in data]
    if int(used.Rows.Count) == 1:
        return [list(data)]
    return [[value] for value in data]


def read_active_workbook():
    import pythoncom
    _com_init()
    try:
        app, prog = get_spreadsheet_app()
        wb = _pick_workbook(app)
        sheet = wb.ActiveSheet
        return _used_values(sheet), {
            "filename": str(wb.Name), "fullname": str(wb.FullName),
            "sheet": str(sheet.Name), "app_name": prog, "saved": bool(wb.Saved),
        }
    finally:
        pythoncom.CoUninitialize()


def read_workbook_file(path):
    from openpyxl import load_workbook
    path = os.path.abspath(path)
    if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm"):
        raise ValueError("请选择 .xlsx 或 .xlsm 文件。旧版 .xls 请先在 WPS 中另存为 .xlsx。")
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        return [list(row) for row in ws.iter_rows(values_only=True)], {
            "filename": os.path.basename(path), "fullname": path,
            "sheet": ws.title, "app_name": "file", "saved": True,
        }
    finally:
        wb.close()


def default_output_dir(fullname):
    folder = os.path.dirname(fullname or "")
    if not os.path.isdir(folder):
        folder = os.path.join(os.path.expanduser("~"), "Desktop")
    return os.path.join(folder, "生成合同")
