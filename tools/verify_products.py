"""在独立测试目录验证四个品类的真实三页 PDF，不使用业务数据。"""
import sys,json
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'app'))
from product_templates import PRODUCTS,profile
from excel_contract import fill_contract_xlsx,export_xlsx_to_pdf
from pypdf import PdfReader

root=Path('outputs/products-0.3.0').resolve();root.mkdir(parents=True,exist_ok=True)
paths=[]
for i,product in enumerate(PRODUCTS,1):
    deal=dict(product=product,unit=profile(product)['unit'],seller='测试卖方有限公司',buyer='测试买方有限公司',
              qty=12,unit_price=1000,contract_date='26.12.11',notice_date='26.12.12',transfer_date='26.12.31',
              contract_no=f'QA-{i}',notice_no=f'NOTICE-{i}',specification='QA-MODEL-01',original_card=f'000{i}-CARD',current_card=f'000{i}-CURRENT')
    path=root/(product+'.xlsx');fill_contract_xlsx(deal,path);paths.append(str(path))
pdfs=export_xlsx_to_pdf(paths)
for i,(product,pdf) in enumerate(zip(PRODUCTS,pdfs),1):
    r=PdfReader(pdf);assert len(r.pages)==3
    texts=[''.join((page.extract_text() or '').split()) for page in r.pages]
    for text in texts:
        assert product in text and profile(product)['unit'] in text,(product,text)
    assert f'000{i}-CARD' in texts[2]
    assert f'000{i}-CURRENT' in texts[2]
    assert 'QA-MODEL-01' in texts[1] and 'QA-MODEL-01' in texts[2]
    if profile(product)['model']:assert 'QA-MODEL-01' in texts[0]
(root/'result.json').write_text(json.dumps({'passed':True,'pdfs':pdfs},ensure_ascii=False,indent=2),encoding='utf-8')
print('PASS: four products, 12 PDF pages, correct units, specifications and manual card numbers')
