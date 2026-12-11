"""品类模板及填写坐标，单位从各自模板读取，禁止跨品类套用。"""
from app_paths import templates_dir
from openpyxl import load_workbook
from functools import lru_cache

PRODUCTS = {
    "增强纤维条板": "增强纤维条板合同模版.xlsx",
    "复合纤维材料": "复合纤维材料合同模版.xlsx",
    "毫米波雷达": "毫米波雷达合同模板.xlsx",
    "高精度图像处理模组": "高精度图像处理模组模版.xlsx",
}


@lru_cache(maxsize=8)
def profile(product="增强纤维条板"):
    if product not in PRODUCTS:
        raise ValueError(f"尚未配置“{product}”的 Excel 模板，请选择已支持的品类。")
    path = templates_dir() / PRODUCTS[product]
    book = load_workbook(path, read_only=True)
    try:
        model = book['购销合同']['B10'].value == '型号'
        cells = dict(product='A11', specification='B11', qty='C11', unit='D11', unit_price='E11',
                     net='F11', tax='G11', amount='H11', subtotal_qty='C12', subtotal='H12', capital='C13',
                     contract_no='G3' if product == '毫米波雷达' else 'H3', buyer_sign='G50', buyer_date='G54') if model else dict(
                     product='A12', specification=None, qty='D12', unit='E12', unit_price='F12', net='G12', tax='H12',
                     amount='I12', subtotal_qty='D13', subtotal='I13', capital='D14', contract_no='I3', buyer_sign='H50', buyer_date='H54')
        return {'path': path, 'cells': cells, 'model': model,
                'unit': book['购销合同'][cells['unit']].value or '',
                'notice': '货转' if '货转' in book.sheetnames else '货转通知书'}
    finally:
        book.close()


def detect_product(text):
    for name in sorted(PRODUCTS, key=len, reverse=True):
        if name in text:
            return name
    return ''


def workbook_cells(book):
    product = book['购销合同']['A11'].value
    if product not in PRODUCTS:
        product = book['购销合同']['A12'].value
    return profile(product)['cells']
