"""Excel 三页套件：购销合同、提货权转移通知书、过户入库单。"""
from __future__ import annotations
import math
import os
import re
import tempfile
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties
from app_paths import templates_dir
from generator import clean_company_name, is_company
from office_bridge import PROG_IDS, _com_init
from transfer_sheet import DOCUMENT_SHEETS, PRINT_AREAS, DATE_FORMAT, add_transfer_sheet, apply_print_layout
from product_templates import profile, workbook_cells

TEMPLATE_NAME = "增强纤维条板合同模版.xlsx"
FIELDS = {"seller": "卖方", "buyer": "买方", "qty": "数量", "unit_price": "含税单价", "contract_date": "合同日期", "contract_no": "合同编号",
          "notice_date": "通知书签发日期", "transfer_date": "过户／仓储截止日", "notice_no": "通知书／过户凭证号",
          "original_card": "原存储卡号", "current_card": "现储存卡号（手填）", "product": "品类", "unit": "计量单位", "specification": "规格型号"}
DATE_FIELDS = ("contract_date", "notice_date", "transfer_date")


def template_path():
    path = templates_dir() / TEMPLATE_NAME
    if not path.exists():
        raise FileNotFoundError("找不到合同模板，请重新解压完整安装包。")
    return path


def _num(value):
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(str(value).strip().replace(",", "").replace("，", ""))
        return number if math.isfinite(number) else None
    except (ValueError, TypeError):
        return None


def money(value):
    return float(Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def parse_chain_deals(rows, product="增强纤维条板"):
    deals, companies, seen = [], [], set()
    for row_index, row in enumerate(rows or []):
        names = [(col, clean_company_name(value)[0]) for col, value in enumerate(row or []) if is_company(value)]
        if len(names) < 2:
            continue
        numeric = []
        for below in (rows or [])[row_index + 1:row_index + 5]:
            if sum(is_company(v) for v in below or []) >= 2:
                break
            hits = sum(col < len(below) and _num(below[col]) is not None for col, _ in names)
            if hits >= 2 and hits >= len(names) // 2:
                numeric.append(below)
            if len(numeric) == 2:
                break
        if len(numeric) != 2:
            continue
        for (_, seller), (col, buyer) in zip(names, names[1:]):
            qty = _num(numeric[0][col]) if col < len(numeric[0]) else None
            price = _num(numeric[1][col]) if col < len(numeric[1]) else None
            # Never substitute seller-column values for missing buyer data.
            deals.append({"seller": seller, "buyer": buyer, "qty": qty,
                          "unit_price": money(price) if price is not None else None,
                          "unit": profile(product)['unit'], "product": product,
                          "source_row": row_index + 1, "source_col": col + 1,
                          "contract_date": "", "contract_no": ""})
            for name in (seller, buyer):
                if name not in seen:
                    seen.add(name)
                    companies.append(name)
    return deals, companies


def compose_date(year, month, day):
    parts = [str(v or "").strip() for v in (year, month, day)]
    if not any(parts):
        return None
    if not all(parts):
        raise ValueError("日期需要完整填写年、月、日。")
    return date(*(int(v) for v in parts))


def parse_date(value):
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    if re.fullmatch(r"\d{1,2}[-/.月]\d{1,2}日?", text):
        raise ValueError(f"合同日期“{text}”缺少年份。请补完整年份，例如 2026-12-03。程序不会自动猜年份。")
    match = re.fullmatch(r"(\d{4}|\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", text)
    if not match:
        raise ValueError(f"合同日期“{text}”无法识别。可以填写 2026-12-09、2026.12.9 或 26.12.9；不填时请明确确认留空。")
    try:
        year, month, day = (int(v) for v in match.groups())
        if len(match.group(1)) == 2:
            year += 2000
        return date(year, month, day)
    except ValueError as error:
        raise ValueError(f"合同日期“{text}”不存在，请检查月份和天数。") from error


def cn_date(value):
    d = parse_date(value)
    return f"{d.year}年{d.month}月{d.day}日" if d else ""


def record_issues(deal):
    confirmed = set(deal.get("confirmed_blank") or [])
    issues = []
    for field, label in FIELDS.items():
        if field == 'product':
            from product_templates import PRODUCTS
            if deal.get('product') not in PRODUCTS:
                issues.append((field,'请选择已配置模板的品类，不能把未知品类套用为增强纤维条板。'))
            continue
        if field == 'specification' and not profile(deal.get('product') or '增强纤维条板')['model']:
            continue
        value = deal.get(field)
        if value is None or str(value).strip() == "":
            if field not in confirmed:
                issues.append((field, f"{label}尚未填写，请填写或确认留空。"))
        elif field in ("qty", "unit_price") and (_num(value) is None or _num(value) <= 0):
            issues.append((field, f"{label}需要填写大于零的有效数字。"))
        elif field in DATE_FIELDS:
            try:
                parse_date(value)
            except ValueError as error:
                issues.append((field, str(error).replace("合同日期", label)))
    return issues


def _safe_name(text):
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "", str(text or "")).strip(" .")[:50] or "未填写"


def fill_contract_xlsx(deal, out_path, contract_date=None, fee_date=None):
    p = profile(deal.get('product') or '增强纤维条板')
    c = p['cells']
    wb = load_workbook(p['path'])
    try:
        if p['notice'] != '货转通知书':
            wb[p['notice']].title = '货转通知书'
        ws, notice = wb['购销合同'], wb['货转通知书']
        ws['B4'], ws['B5'] = deal.get('seller') or None, deal.get('buyer') or None
        ws[c['contract_no']] = deal.get('contract_no') or None
        ws[c['product']] = deal.get('product') or '增强纤维条板'
        ws[c['unit']] = deal.get('unit', p['unit']) or None
        if c['specification']:
            ws[c['specification']] = deal.get('specification') or None
            from openpyxl.styles import Alignment
            for coordinate in (c['product'], c['specification']):
                ws[coordinate].alignment = Alignment(vertical='center', wrap_text=True)
            ws.row_dimensions[11].height = max(ws.row_dimensions[11].height or 0, 54)
        from openpyxl.styles import Alignment
        if 'B6:I6' not in str(notice.merged_cells):
            notice.merge_cells('B6:I6')
        notice['B6'].alignment = Alignment(vertical='center',wrap_text=True)
        notice.row_dimensions[6].height = 32
        for field in ('qty','unit_price'):
            ws[c[field]] = _num(deal.get(field))
        d = parse_date(deal.get('contract_date', contract_date))
        for cell in ('B54',c['buyer_date']):
            ws[cell] = d
            ws[cell].number_format = DATE_FORMAT
        qty, price, amount, net, tax = (c[k] for k in ('qty','unit_price','amount','net','tax'))
        ws[amount] = f'=IF(OR({qty}="",{price}=""),"",ROUND({qty}*{price},2))'
        if p['model']:
            for coordinate in (price,amount,net,tax):
                ws[coordinate].number_format = '#,##0.00'
        ws[net] = f'=IF({amount}="","",ROUND({amount}/1.13,2))'
        ws[tax] = f'=IF({amount}="","",{amount}-{net})'
        for dest, source in ((c['subtotal_qty'],qty),(c['subtotal'],amount),(c['capital'],c['subtotal']),('B50','B4'),(c['buyer_sign'],'B5')):
            ws[dest] = f'=IF({source}="","",{source})'
        for dest, source in (('B10','B4'),('B13','B5'),('A24',c['product']),('E24',qty),('G24',c['unit'])):
            notice[dest] = f'=IF(购销合同!{source}="","",购销合同!{source})'
        notice['C24'] = f'=IF(购销合同!{c["specification"]}="","",购销合同!{c["specification"]})' if c['specification'] else (deal.get('specification') or None)
        notice['E26'] = '=IF(E24="","",E24)'
        notice['G26'] = '=IF(G24="","",G24)'
        notice['H4'] = deal.get('notice_no') or None
        notice['C37'] = parse_date(deal.get('notice_date'))
        transfer_date = parse_date(deal.get('transfer_date') or deal.get('fee_date',fee_date))
        for cell in ('C37','D28'):
            notice[cell].number_format = DATE_FORMAT
        add_transfer_sheet(wb, transfer_date, deal, c)
        notice['D28'] = '=IF(过户入库单!H8="","",过户入库单!H8)'
        apply_print_layout(wb, p['model'])
        wb.calculation = CalcProperties(calcId=0, fullCalcOnLoad=True)
        out_path = Path(out_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=out_path.parent,suffix='.xlsx',delete=False) as temp:
            staging=Path(temp.name)
        try:
            wb.save(staging)
            os.replace(staging,out_path)
        finally:
            staging.unlink(missing_ok=True)
        return str(out_path)
    finally:
        wb.close()



def write_contracts(deals, out_dir, contract_date=None, fee_date=None):
    Path(out_dir).mkdir(parents=True, exist_ok=True)
    paths = []
    for i, deal in enumerate(deals, 1):
        path = Path(out_dir) / f"{i:02d}_{_safe_name(deal.get('seller'))}_{_safe_name(deal.get('buyer'))}.xlsx"
        paths.append(fill_contract_xlsx(deal, path, contract_date, fee_date))
    return paths


def read_contract_inputs(path):
    wb = load_workbook(path, data_only=False, read_only=True)
    try:
        ws = wb["购销合同"]
        c = workbook_cells(wb)
        values = {name: ws[cell].value for name, cell in (
            ("seller", "B4"), ("buyer", "B5"), ("qty", c["qty"]),
            ("unit_price", c["unit_price"]), ("contract_date", "B54"), ("contract_no", c["contract_no"]))}
        values.update(product=ws[c['product']].value,unit=ws[c['unit']].value,specification=ws[c['specification']].value if c['specification'] else wb['货转通知书']['C24'].value)
        missing = [name for name in DOCUMENT_SHEETS if name not in wb.sheetnames]
        if missing:
            raise ValueError("这是旧版单页／两页 Excel，缺少“过户入库单”。请点击保存合同 Excel 另存三页新版，原文件会保留。")
        notice = wb["货转通知书"]
        values.update(notice_date=notice["C37"].value, notice_no=notice["H4"].value,
                      transfer_date=wb["过户入库单"]["H8"].value, original_card=wb["过户入库单"]["H6"].value,
                      current_card=wb["过户入库单"]["B14"].value)
        for field, value in values.items():
            if isinstance(value, str) and value.startswith("="):
                raise ValueError(f"{FIELDS[field]}目前是公式，请在 Excel 中填入确定的值再导出。")
        return values
    finally:
        wb.close()


class BatchExportError(RuntimeError):
    def __init__(self, results):
        self.results = results
        failed = [r for r in results if r.get("error")]
        super().__init__(f"{len(failed)} 份合同尚未导出。Excel 文件均保留，请查看每份合同的提示后重试。")


def _open_spreadsheet():
    import win32com.client
    errors = []
    for prog in PROG_IDS:
        try:
            app = win32com.client.DispatchEx(prog)
            return app, int(app.Workbooks.Count) == 0
        except Exception as error:
            errors.append(f"{prog}: {error}")
    raise RuntimeError("没有找到 WPS 表格或 Excel。Excel 已保存，可安装 WPS 后重试。\n" + "\n".join(errors))


def _export_one(app, xlsx):
    from pypdf import PdfReader, PdfWriter
    xlsx = os.path.abspath(xlsx)
    final = Path(xlsx).with_suffix(".pdf")
    if os.path.exists(os.path.join(os.path.dirname(xlsx), "~$" + os.path.basename(xlsx))):
        raise PermissionError("该合同 Excel 正在打开。请先保存并关闭，再导出 PDF。")
    for i in range(1, int(app.Workbooks.Count) + 1):
        current = app.Workbooks(i)
        if os.path.normcase(os.path.abspath(str(current.FullName))) == os.path.normcase(xlsx):
            raise PermissionError("该合同 Excel 正在打开。请先保存并关闭，再导出 PDF。")
    with tempfile.NamedTemporaryFile(dir=final.parent, prefix=".合同导出_", suffix=".pdf", delete=False) as temp:
        staging = Path(temp.name)
    wb = None
    try:
        wb = app.Workbooks.Open(xlsx, UpdateLinks=0, ReadOnly=True)
        for name in DOCUMENT_SHEETS:
            try:
                wb.Worksheets(name)
            except Exception as error:
                raise ValueError(f"Excel 缺少“{name}”，这是旧版文件。请另存新版三页 Excel 后再导出，原文件不受影响。") from error
        app.Calculate()
        ws = wb.Worksheets("购销合同")
        model = str(ws.Range('B10').Value) == '型号'
        for cell in (('H11','F11','G11','C13') if model else ('I12','G12','H12','D14')):
            if str(ws.Range(cell).Text).startswith(("#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#N/A")):
                raise ValueError("合同金额公式计算失败，请在 Excel 中检查数量、单价和金额。")
        titles = ("购销合同", "货物提货权转移通知书", "过户入库单")
        # Export each worksheet separately, then merge without redrawing. This
        # avoids engine-dependent sheet selection and excludes unrelated tabs.
        with tempfile.TemporaryDirectory(dir=final.parent, prefix=".合同分页面_") as directory:
            with PdfWriter() as writer:
                for index, (name, area, title) in enumerate(zip(DOCUMENT_SHEETS, PRINT_AREAS, titles), 1):
                    sheet = wb.Worksheets(name)
                    sheet.PageSetup.PrintArea = 'A1:H55' if index == 1 and model else area
                    sheet.PageSetup.Zoom = False
                    sheet.PageSetup.FitToPagesWide = 1
                    sheet.PageSetup.FitToPagesTall = 1
                    if index == 1:
                        for row, height in ((50, 32), (52, 22), (54, 27), (55, 10)):
                            sheet.Rows(row).RowHeight = max(float(sheet.Rows(row).RowHeight or 0), height)
                    part = Path(directory) / f"{index}.pdf"
                    sheet.ExportAsFixedFormat(0, str(part))
                    with part.open("rb") as part_stream:
                        reader = PdfReader(part_stream)
                        if len(reader.pages) != 1:
                            raise ValueError(f"“{name}”分页异常，应为一页。请检查该工作表的打印预览。")
                        text = "".join((reader.pages[0].extract_text() or "").split())
                        if title not in text:
                            raise ValueError(f"“{name}”正文缺失，请检查该工作表的打印范围。")
                        writer.append(reader)
                with staging.open("wb") as target:
                    writer.write(target)
        with staging.open("rb") as stream:
            reader = PdfReader(stream)
            if len(reader.pages) != 3:
                raise ValueError("三页合同套件合并失败，请重新导出。原 Excel 保留。")
        os.replace(staging, final)
        return str(final)
    finally:
        if wb is not None:
            wb.Close(False)
        staging.unlink(missing_ok=True)


def export_xlsx_to_pdf(xlsx_paths, on_result=None):
    """逐份输出；失败不丢失成功项，异常携带每份文件的结果。"""
    import pythoncom
    _com_init()
    app, owned, old_alerts, results = None, False, None, []
    try:
        app, owned = _open_spreadsheet()
        old_alerts = app.DisplayAlerts
        app.DisplayAlerts = False
        for path in xlsx_paths:
            result = {"xlsx": str(path), "pdf": "", "error": ""}
            try:
                result["pdf"] = _export_one(app, path)
            except Exception as error:
                result["error"] = str(error)
            results.append(result)
            if on_result:
                on_result(result)
        if any(r["error"] for r in results):
            raise BatchExportError(results)
        return [r["pdf"] for r in results]
    finally:
        if app is not None:
            try:
                if old_alerts is not None:
                    app.DisplayAlerts = old_alerts
                if owned and int(app.Workbooks.Count) == 0:
                    app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
