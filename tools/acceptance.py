"""真实样本验收：只写输出目录，不修改原表；必须实际通过 Office 导出。"""
import argparse
import json
import os
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'app'))
from openpyxl import load_workbook
from pypdf import PdfReader
from batch_workflow import Batch, file_hash, new_record
from excel_contract import parse_chain_deals, export_xlsx_to_pdf
from office_bridge import read_workbook_file


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--sample', required=True)
    p.add_argument('--output', required=True)
    p.add_argument('--prepare-only', action='store_true')
    args = p.parse_args()
    out = Path(args.output).resolve()
    out.mkdir(parents=True, exist_ok=True)
    source_hash = file_hash(args.sample)
    rows, info = read_workbook_file(args.sample)
    deals, _ = parse_chain_deals(rows)
    assert len(deals) == 23, f'Expected 23 deals, got {len(deals)}'
    batch = Batch([new_record({**d, 'contract_date': f'2026-12-{i:02d}', 'contract_no': f'QA-{i:02d}',
                              'notice_date': f'2026-12-{i+10:02d}', 'transfer_date': '2026-12-31', 'notice_no': f'NOTICE-{i:02d}'}, i)
                   for i, d in enumerate(deals[:10], 1)], info, state_path=out/'draft.json')
    for r in batch.records: batch.confirm(r)
    folder = batch.save_selected(out)
    assert not any(r.get('error') for r in batch.records)
    # Manual modification in Excel must survive through the PDF stage.
    r = batch.records[0]
    w = load_workbook(r['xlsx'])
    w['购销合同']['D12'] = 54
    w.save(r['xlsx']); w.close()
    ready, changed = batch.prepare_export()
    assert len(changed) == 1 and changed[0]['qty'] == 54
    batch.confirm(changed[0])
    ready, changed = batch.prepare_export()
    assert len(ready) == 10 and not changed
    paths = [r['xlsx'] for r in ready]
    if args.prepare_only:
        print(json.dumps({'contracts': len(paths), 'folder': folder}, ensure_ascii=False))
        return
    pdfs = export_xlsx_to_pdf(paths)
    checked = []
    for r, pdf in zip(ready, pdfs):
        with open(pdf, 'rb') as stream:
            reader = PdfReader(stream)
            assert len(reader.pages) == 3
            text = reader.pages[0].extract_text() or ''
            notice = ''.join((reader.pages[1].extract_text() or '').split())
            transfer = ''.join((reader.pages[2].extract_text() or '').split())
        compact = ''.join(text.split())
        assert r['seller'] in compact and r['buyer'] in compact, pdf
        assert r['contract_no'] in compact, pdf
        expected_date = f"2026年12月{r['index']}日"
        assert compact.count(expected_date) >= 2, (pdf, expected_date, compact[-300:])
        assert '提货权转移通知书' in notice and '过户入库单' in transfer, pdf
        assert f"2026年12月{r['index']+10}日" in notice, pdf
        assert '2026年12月31日' in notice and '2026年12月31日' in transfer, pdf
        for body in (compact, notice, transfer):
            assert r['seller'] in body and r['buyer'] in body, (pdf, body)
            assert not any(e in body for e in ('#REF!', '#VALUE!', '1900年')), pdf
        checked.append({'pdf': pdf, 'pages': 3, 'date': expected_date, 'bytes': Path(pdf).stat().st_size})
    assert file_hash(args.sample) == source_hash
    # Verify original template and all 10 date choices without editing user files.
    result = {'source_unchanged': True, 'candidate_deals': 23, 'pdf_count': len(pdfs), 'checked': checked}
    (out/'verification.json').write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main()
