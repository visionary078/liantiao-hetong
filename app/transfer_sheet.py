"""Excel 过户入库单：字段与注意事项沿用旧版三页 Word 范本。"""
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.page import PageMargins

DOCUMENT_SHEETS = ("购销合同", "货转通知书", "过户入库单")
PRINT_AREAS = ("A1:J55", "A1:I39", "A1:J38")
PDF_LAYOUT_VERSION = "multi-product-manual-both-cards-2"
DATE_FORMAT = 'yyyy"年"m"月"d"日"'


def add_transfer_sheet(book, transfer_date=None, deal=None, cells=None):
    deal = deal or {}
    cells = cells or dict(product='A12', qty='D12', unit='E12', amount='I12', specification=None)
    sheet = book.create_sheet("过户入库单")
    widths = (5, 6, 14, 6, 8, 8, 6, 10, 11, 10)
    for col, width in zip("ABCDEFGHIJ", widths):
        sheet.column_dimensions[col].width = width
    for row in range(1, 39):
        sheet.row_dimensions[row].height = 20
        for col in range(1, 11):
            cell = sheet.cell(row, col)
            cell.font = Font(name="宋体", size=11, color="000000")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    def put(area, value, size=11, bold=False, center=False):
        sheet.merge_cells(area)
        cell = sheet[area.split(":")[0]]
        cell.value = value
        cell.font = Font(name="宋体", size=size, bold=bold, color="000000")
        cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center", wrap_text=True)
    def link(cell, sheet_name, source):
        return f'=IF(\'{sheet_name}\'!{source}="","",\'{sheet_name}\'!{source})'
    put("A1:J1", link("A1", "货转通知书", "B5"), 18, True, True)
    put("A2:J2", "过户入库单", 20, True, True)
    sheet.row_dimensions[1].height = 32
    sheet.row_dimensions[2].height = 34
    put("A4:B5", "转入方：")
    put("C4:E5", link("C4", "购销合同", "B5"))
    put("F4:G5", "过户凭证：")
    put("H4:J5", link("H4", "货转通知书", "H4"))
    put("A6:E6", "（现货权人）")
    put("F6:G7", "原存储卡号：")
    put("H6:J7", str(deal['original_card']) if deal.get('original_card') not in (None,'') else None)
    sheet['H6'].number_format = '@'
    put("A8:B9", "转出方：")
    put("C8:E9", link("C8", "购销合同", "B4"))
    put("F8:G9", "过户日期：")
    put("H8:J9", transfer_date)
    sheet["H8"].number_format = DATE_FORMAT
    put("A10:E10", "（原货权人）")
    for area, label in (("A12:A13", "序号"), ("B12:D13", "现储存卡号【货主】"), ("E12:F13", "品名"),
                        ("G12:H13", "数量"), ("I12:I13", "单位"), ("J12:J13", "备注")):
        put(area, label, bold=True, center=True)
    product_formula = f'=购销合同!{cells["product"]}&IF(货转通知书!C24="","",CHAR(10)&货转通知书!C24)'
    values = (("A14:A16", 1), ("B14:D16", str(deal['current_card']) if deal.get('current_card') not in (None,'') else None),
              ("E14:F16", product_formula), ("G14:H16", link("G14", "购销合同", cells['qty'])),
              ("I14:I16", link("I14", "购销合同", cells['unit'])),
              ("J14:J16", f'=IF(购销合同!{cells["amount"]}="","",ROUNDUP(购销合同!{cells["amount"]}/300000,0)&"件")'))
    if deal.get('product') in ('毫米波雷达','高精度图像处理模组'):
        values = (*values[:-1], ('J14:J16', None))
    for area, value in values:
        put(area, value, center=True)
    sheet['B14'].number_format = '@'
    for row in range(17, 21):
        for start, end in (("B", "D"), ("E", "F"), ("G", "H")):
            sheet.merge_cells(f"{start}{row}:{end}{row}")
    put("A21:F21", "合计", center=True)
    put("G21:H21", link("G21", "购销合同", cells['qty']), center=True)
    sheet["I21"] = link("I21", "购销合同", cells['unit'])
    sheet.row_dimensions[21].height = 24
    thin = Side(style="thin", color="000000")
    for row in sheet.iter_rows(min_row=12, max_row=21, min_col=1, max_col=10):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    put("A24:J25", '=IF(货转通知书!B5="","仓库盖章：","仓库盖章："&货转通知书!B5)')
    put("A27:J27", "注意事项：", bold=True)
    for area, text in (
        ("A28:J29", "1、本确认单经仓库盖章后有效。"),
        ("A30:J31", "2、本确认单需电脑打印，一经手写或涂改无效。"),
        ("A32:J33", "3、本《过户入库单》作为转入客户的物权凭证。"),
        ("A34:J36", "4、此报表数据仅提供给存货方作为核对库存用，不得作为任何质押融资权利凭证。"),
    ):
        put(area, text)
    sheet.page_margins = PageMargins(left=.5, right=.5, top=.6, bottom=.6, header=.2, footer=.2)
    return sheet


def apply_print_layout(book, model=False):
    # Final signature row needs both a full text line and space below the print boundary.
    contract = book["购销合同"]
    for area in (("B50:E50", "G50:H50") if model else ("B50:F50", "H50:J50")):
        if area not in str(contract.merged_cells):
            contract.merge_cells(area)
        contract[area.split(":")[0]].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for row, height in ((50, 32), (52, 22), (54, 27), (55, 10)):
        contract.row_dimensions[row].height = max(contract.row_dimensions[row].height or 0, height)
    notice = book["货转通知书"]
    for row in (28, 37):
        notice.row_dimensions[row].height = max(notice.row_dimensions[row].height or 0, 27)
    for name, area in zip(DOCUMENT_SHEETS, PRINT_AREAS):
        sheet = book[name]
        sheet.print_area = 'A1:H55' if model and name == '购销合同' else area
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = "portrait"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
