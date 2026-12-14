import copy
import json
import os
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
from openpyxl import load_workbook
from pypdf import PdfWriter
import ai_detect
import api_setup
import generator
from batch_workflow import Batch, file_hash, new_record
from excel_contract import (BatchExportError, _export_one, fill_contract_xlsx, parse_chain_deals,
                            parse_date, read_contract_inputs, record_issues, export_xlsx_to_pdf)
from friendly_errors import explain, safe_detail
from office_bridge import _used_values


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.deal = {"seller": "测试甲有限公司", "buyer": "测试乙有限公司", "qty": 55,
                     "unit_price": 36000, "contract_date": "2026-12-09", "contract_no": "TEST01",
                     "notice_date": "2026-12-10", "transfer_date": "2026-12-31", "notice_no": "NOTICE01",
                     "original_card": "CARD-001", "current_card": "NEW-CARD-001", "product": "增强纤维条板", "unit": "立方米"}

    def tearDown(self):
        self.temp.cleanup()

    def batch(self, deals=None):
        return Batch([new_record(d, i) for i, d in enumerate(deals or [self.deal], 1)], state_path=self.root / "draft.json")

    def test_parser_uses_buyer_column_and_keeps_missing(self):
        rows = [["测试甲有限公司", "测试乙有限公司", "测试丙有限公司"], [55, None, 40], [36000, 36100, 36200]]
        deals, _ = parse_chain_deals(rows)
        self.assertEqual(len(deals), 2)
        self.assertIsNone(deals[0]["qty"])
        self.assertEqual(deals[0]["unit_price"], 36100)
        self.assertEqual(deals[1]["qty"], 40)

    def test_com_shapes(self):
        for value, rows, expected in [(((1, 2),), 1, [[1, 2]]), (((1,), (2,)), 2, [[1], [2]]), (3, 1, [[3]])]:
            sheet = SimpleNamespace(UsedRange=SimpleNamespace(Value=value, Rows=SimpleNamespace(Count=rows)))
            self.assertEqual(_used_values(sheet), expected)

    def test_invalid_dates_and_numbers_cannot_be_confirmed(self):
        b = self.batch()
        for field, value in (("contract_date", "2026-02-30"), ("qty", "NaN"), ("qty", "abc"), ("unit_price", "-1")):
            r = new_record({**self.deal, field: value}, 1)
            with self.assertRaises(ValueError):
                b.confirm(r)

    def test_finance_date_formats_normalize_to_same_day(self):
        for value in ('26.12.4', '2026.12.4', '2026/12/4', '2026-12-04', '2026年12月4日'):
            self.assertEqual(parse_date(value), date(2026, 12, 4))
        self.assertEqual(parse_date('00.2.29'), date(2000, 2, 29))

    def test_missing_year_names_exact_problem(self):
        for value in ('12.3', '12/3', '12月3日'):
            with self.assertRaisesRegex(ValueError, '缺少年份'):
                parse_date(value)

    def test_shorthand_edit_and_confirm_use_canonical_date(self):
        b = self.batch()
        r = b.records[0]
        b.edit(r, {'contract_date': '26.12.4'})
        self.assertEqual(r['contract_date'], '2026-12-04')
        b.confirm(r)
        self.assertFalse(b.edit(r, {'contract_date': '26.12.4'}))
        self.assertTrue(r['reviewed'])

    def test_status_identifies_actual_pending_fields(self):
        from batch_workflow import row_status
        r = new_record({**self.deal, 'contract_date': '12.3'}, 1)
        self.assertIn('合同日期', row_status(r))
        r['contract_date'] = '26.12.4'
        self.assertIn('可保存', row_status(r))

    def test_blank_requires_explicit_confirmation(self):
        b = self.batch([{**self.deal, "contract_date": "", "contract_no": ""}])
        self.assertTrue(record_issues(b.records[0]))
        b.confirm(b.records[0])
        self.assertFalse(record_issues(b.records[0]))
        self.assertIn("contract_date", b.records[0]["confirmed_blank"])

    def test_independent_dates_and_both_signatures(self):
        b = self.batch([{**self.deal, "contract_date": f"2026-12-{i:02d}"} for i in range(1, 11)])
        for r in b.records:
            b.confirm(r)
        folder = Path(b.save_selected(self.root))
        self.assertEqual(len(list(folder.glob("*.xlsx"))), 10)
        for i, r in enumerate(b.records, 1):
            w = load_workbook(r["xlsx"])
            try:
                s = w["购销合同"]
                self.assertEqual(s["B54"].value.date(), date(2026, 12, i))
                self.assertEqual(s["H54"].value.date(), date(2026, 12, i))
                self.assertEqual(s["E12"].value, "立方米")
                self.assertIn('ROUND', s["I12"].value)
                self.assertEqual(w["货转通知书"]["C37"].value.date(), date(2026, 12, 10))
                self.assertEqual(w["过户入库单"]["H8"].value.date(), date(2026, 12, 31))
                self.assertIn('过户入库单!H8', w["货转通知书"]["D28"].value)
            finally:
                w.close()

    def test_template_preserved_except_target_cells(self):
        from excel_contract import template_path
        out = self.root / "out.xlsx"
        fill_contract_xlsx(self.deal, out)
        a, b = load_workbook(template_path()), load_workbook(out)
        try:
            for name in a.sheetnames:
                self.assertTrue(set(str(r) for r in a[name].merged_cells.ranges).issubset(set(str(r) for r in b[name].merged_cells.ranges)))
                self.assertEqual(a[name].page_margins, b[name].page_margins)
            for coordinate in ("A7", "A24", "A33", "A45", "A48"):
                self.assertEqual(a["购销合同"][coordinate].value, b["购销合同"][coordinate].value)
                self.assertEqual(copy.copy(a["购销合同"][coordinate].font), copy.copy(b["购销合同"][coordinate].font))
        finally:
            a.close(); b.close()

    def test_edits_invalidate_confirmation(self):
        b = self.batch()
        r = b.records[0]
        b.confirm(r)
        b.edit(r, {"qty": "40"})
        self.assertFalse(r["reviewed"])
        with self.assertRaises(ValueError):
            b.save_selected(self.root)

    def test_external_edit_reloads_without_overwriting(self):
        b = self.batch()
        r = b.records[0]
        b.confirm(r)
        b.save_selected(self.root)
        w = load_workbook(r["xlsx"])
        w["购销合同"]["B5"] = "人工修改买方有限公司"
        w.save(r["xlsx"]); w.close()
        digest = file_hash(r["xlsx"])
        ready, changed = b.prepare_export()
        self.assertFalse(ready)
        self.assertEqual(changed[0]["buyer"], "人工修改买方有限公司")
        self.assertEqual(file_hash(r["xlsx"]), digest)
        b.confirm(r)
        self.assertEqual(b.prepare_export()[0], [r])

    def test_successful_pdf_skipped_but_failed_retried(self):
        b = self.batch([self.deal, self.deal])
        for r in b.records: b.confirm(r)
        b.save_selected(self.root)
        r = b.records[0]
        pdf = Path(r["xlsx"]).with_suffix('.pdf'); pdf.write_bytes(b'%PDF')
        from transfer_sheet import PDF_LAYOUT_VERSION
        r.update(pdf=str(pdf), pdf_hash=r["xlsx_hash"], pdf_layout_version=PDF_LAYOUT_VERSION)
        self.assertEqual(b.prepare_export()[0], [b.records[1]])

    def test_draft_restores_selection_and_blank_confirmation(self):
        b = self.batch([{**self.deal, "contract_date": ""}])
        b.confirm(b.records[0]); b.records[0]["selected"] = False; b.persist()
        restored = Batch.restore(b.state_path)
        self.assertEqual(restored.records, b.records)

    def test_repeated_save_does_not_overwrite(self):
        b = self.batch()
        b.confirm(b.records[0]); first = b.save_selected(self.root)
        second = b.save_selected(self.root)
        self.assertNotEqual(first, second)
        self.assertTrue(list(Path(first).glob('*.xlsx')))

    def test_key_save_writes_only_user_config_and_keeps_provider(self):
        target = self.root / 'config.json'
        before = Path('app/config.json').read_bytes()
        with patch.object(generator, 'config_file', return_value=target):
            api_setup.persist_key('sk-synthetic-test-key', 'https://api.siliconflow.cn/v1', 'test-model')
            settings = ai_detect.deepseek_settings()
            self.assertEqual(settings['api_key'], 'sk-synthetic-test-key')
            self.assertEqual(settings['model'], 'test-model')
        self.assertEqual(Path('app/config.json').read_bytes(), before)

    def test_mask_and_interior_whitespace_rejected(self):
        for value in ('sk-abc****xyz', 'sk-abc\ndef', 'sk-ab c'):
            with self.assertRaises(ValueError): api_setup.persist_key(value)

    def test_connection_test_uses_actual_model_request(self):
        with patch.object(ai_detect, '_chat', return_value=({'records': []}, 'test-model')) as call:
            result = ai_detect.test_deepseek('sk-test', config={'deepseek': {'api_key': ''}}, model='test-model')
            self.assertIn('通过', result)
            self.assertEqual(call.call_args.args[0]['api_key'], 'sk-test')
            self.assertEqual(call.call_args.args[0]['model'], 'test-model')

    def test_friendly_errors_and_redaction(self):
        self.assertIn('关闭', explain(PermissionError('busy')))
        self.assertIn('通道', explain(RuntimeError('HTTP 401')))
        self.assertNotIn('sk-secret123', safe_detail('failed: sk-secret123'))

    def test_stale_pdf_is_not_success(self):
        path = self.root / 'contract.xlsx'; path.write_bytes(b'test')
        final = path.with_suffix('.pdf'); final.write_bytes(b'old pdf')
        sheet = SimpleNamespace(PageSetup=SimpleNamespace(), Range=lambda c: SimpleNamespace(Text='1'))
        # Simulate an engine returning success without writing its temporary PDF.
        sheet.ExportAsFixedFormat = lambda *args: None
        wb = SimpleNamespace(Worksheets=lambda n: sheet, Close=lambda *args: None)
        app = SimpleNamespace(Workbooks=SimpleNamespace(Count=0, Open=lambda *args, **kwargs: wb), Calculate=lambda: None)
        with self.assertRaises(Exception): _export_one(app, path)
        self.assertEqual(final.read_bytes(), b'old pdf')

    def test_batch_export_continues_after_failure_and_restores_alerts(self):
        app = SimpleNamespace(DisplayAlerts=True, Workbooks=SimpleNamespace(Count=1))
        results = []
        with patch('excel_contract._open_spreadsheet', return_value=(app, False)), \
             patch('excel_contract._export_one', side_effect=[PermissionError('busy'), 'second.pdf']):
            with self.assertRaises(BatchExportError) as error:
                export_xlsx_to_pdf(['first.xlsx', 'second.xlsx'], on_result=results.append)
        self.assertEqual(len(results), 2)
        self.assertEqual(error.exception.results[1]['pdf'], 'second.pdf')
        self.assertTrue(app.DisplayAlerts)

    def test_install_update_keeps_user_configuration(self):
        import install_app
        source, dest = self.root/'package', self.root/'installed'
        source.mkdir(); dest.mkdir()
        (source/'LiantiaoHetong.exe').write_bytes(b'new program')
        (source/'_internal').mkdir()
        (source/'_internal'/'component.txt').write_text('new component')
        (dest/'_internal').mkdir()
        (dest/'_internal'/'component.txt').write_text('old component')
        profile = self.root/'profile'; profile.mkdir()
        keyfile = profile/'config.json'; keyfile.write_text('{"private":"keep"}')
        with patch.object(install_app, 'app_dir', return_value=source), \
             patch.object(install_app, 'install_dir', return_value=dest), \
             patch.object(install_app, 'user_data_dir', return_value=profile), \
             patch.object(install_app, '_shortcuts', return_value=[]):
            install_app.install()
        self.assertEqual((dest/'_internal'/'component.txt').read_text(), 'new component')
        self.assertEqual(keyfile.read_text(), '{"private":"keep"}')

    def test_three_editable_sheets_and_signature_space(self):
        path = self.root/'three.xlsx'
        fill_contract_xlsx(self.deal, path)
        w = load_workbook(path)
        try:
            self.assertEqual(w.sheetnames, ['购销合同', '货转通知书', '过户入库单'])
            self.assertGreaterEqual(w['购销合同'].row_dimensions[54].height, 27)
            self.assertIn('$J$55', str(w['购销合同'].print_area))
            self.assertEqual(w['货转通知书']['H4'].value, 'NOTICE01')
            self.assertEqual(w['过户入库单']['B14'].value, 'NEW-CARD-001')
            self.assertIn('手写或涂改无效', w['过户入库单']['A30'].value)
        finally:
            w.close()

    def test_blank_dates_stay_blank_across_all_three_pages(self):
        deal = {**self.deal, 'contract_date': '', 'notice_date': '', 'transfer_date': ''}
        b = self.batch([deal]); b.confirm(b.records[0]); b.save_selected(self.root)
        w = load_workbook(b.records[0]['xlsx'])
        try:
            for sheet, cell in [('购销合同','B54'), ('购销合同','H54'), ('货转通知书','C37'), ('过户入库单','H8')]:
                self.assertIsNone(w[sheet][cell].value)
        finally:
            w.close()

    def test_external_notice_and_transfer_dates_are_read_back(self):
        b = self.batch(); r=b.records[0]; b.confirm(r); b.save_selected(self.root)
        w=load_workbook(r['xlsx']);w['货转通知书']['C37']='26.12.11';w['过户入库单']['H8']='26.12.30';w.save(r['xlsx']);w.close()
        ready, changed=b.prepare_export()
        self.assertFalse(ready);b.confirm(changed[0])
        self.assertEqual(r['notice_date'],'2026-12-11')
        self.assertEqual(r['transfer_date'],'2026-12-30')

    def test_old_draft_requires_new_excel_without_removing_old_files(self):
        b=self.batch();r=b.records[0]
        old=self.root/'old.xlsx';old.write_bytes(b'keep original')
        r.update(xlsx=str(old), dirty=False, reviewed=True)
        r.pop('layout_version');b.persist()
        restored=Batch.restore(b.state_path)
        self.assertTrue(restored.records[0]['dirty'])
        self.assertFalse(restored.records[0]['reviewed'])
        self.assertEqual(old.read_bytes(),b'keep original')

    def test_all_product_templates_units_and_specs(self):
        from product_templates import PRODUCTS, profile
        for product, unit in zip(PRODUCTS, ('立方米','吨','个','套')):
            p=profile(product);c=p['cells'];path=self.root/(product+'.xlsx')
            deal={**self.deal,'product':product,'unit':unit,'specification':'TEST-MODEL-01','original_card':'00012-CARD'}
            fill_contract_xlsx(deal,path)
            values=read_contract_inputs(path)
            self.assertEqual(values['unit'],unit)
            self.assertEqual(values['specification'],'TEST-MODEL-01')
            self.assertEqual(values['original_card'],'00012-CARD')
            w=load_workbook(path)
            try:
                self.assertEqual(w['过户入库单']['H6'].value,'00012-CARD')
                self.assertIn(c['qty'],w['货转通知书']['E24'].value)
                self.assertIn(c['unit'],w['货转通知书']['G24'].value)
                self.assertEqual(w['购销合同'][c['contract_no']].value,'TEST01')
            finally:w.close()

    def test_card_blank_never_becomes_seller_and_model_not_inherited(self):
        path=self.root/'blank.xlsx'
        fill_contract_xlsx({**self.deal,'original_card':'','product':'毫米波雷达','unit':'台','specification':''},path)
        w=load_workbook(path)
        try:
            self.assertIsNone(w['过户入库单']['H6'].value)
            self.assertIsNone(w['购销合同']['B11'].value)
            self.assertEqual(w['购销合同']['D11'].value,'台')
        finally:w.close()
        r=new_record({**self.deal,'product':'毫米波雷达','specification':'','original_card':''},1)
        fields={k for k,_ in record_issues(r)}
        self.assertIn('original_card',fields);self.assertIn('specification',fields)

    def test_current_card_is_manual_blank_and_keeps_leading_zeros(self):
        path=self.root/'cards.xlsx'
        fill_contract_xlsx({**self.deal,'current_card':'000027-A'},path)
        self.assertEqual(read_contract_inputs(path)['current_card'],'000027-A')
        w=load_workbook(path)
        try:
            self.assertEqual(w['过户入库单']['B14'].number_format,'@')
            self.assertIn('购销合同!B5',w['过户入库单']['C4'].value.replace("'",''))
            self.assertEqual(w['过户入库单']['H6'].value,'CARD-001')
        finally:w.close()
        fill_contract_xlsx({**self.deal,'current_card':''},path)
        self.assertIsNone(read_contract_inputs(path)['current_card'])
        r=new_record({**self.deal,'current_card':''},1)
        self.assertIn('current_card',{k for k,_ in record_issues(r)})

    def test_external_current_card_edit_is_loaded_without_replacing_company(self):
        b=self.batch();r=b.records[0];b.confirm(r);b.save_selected(self.root)
        w=load_workbook(r['xlsx']);w['过户入库单']['B14']='00000888';w.save(r['xlsx']);w.close()
        _,changed=b.prepare_export()
        self.assertEqual(changed[0]['current_card'],'00000888')
        self.assertEqual(changed[0]['buyer'],self.deal['buyer'])


if __name__ == '__main__':
    unittest.main()
