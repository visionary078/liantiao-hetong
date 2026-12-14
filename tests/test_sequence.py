import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'app'))
from batch_workflow import Batch, new_record


class SequenceTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        deals=[new_record(dict(seller='甲公司',buyer='乙公司',qty=1,unit_price=2,notice_date='2026-12-31',transfer_date='2026-12-31'),i) for i in range(1,5)]
        self.batch=Batch(deals,state_path=Path(self.temp.name)/'draft.json')

    def tearDown(self):self.temp.cleanup()

    def test_friday_skips_weekend_and_keeps_leading_zeros(self):
        p=self.batch.apply_sequence('HT202612009','2026-12-18',True,3)
        self.assertEqual([r['contract_no'] for r in p],['HT202612009','HT202612010','HT202612011','HT202612012'])
        self.assertEqual([r['contract_date'] for r in p],['2026-12-18','2026-12-21','2026-12-22','2026-12-23'])
        self.assertTrue(all(r['notice_date']=='2026-12-31' and r['transfer_date']=='2026-12-31' for r in self.batch.records))

    def test_start_weekend_moves_to_monday_and_calendar_option(self):
        self.assertEqual(self.batch.sequence_preview('001','26.12.19')[0]['contract_date'],'2026-12-21')
        p=self.batch.sequence_preview('001','2026-12-18',False)
        self.assertEqual(p[1]['contract_date'],'2026-12-19')

    def test_unchecked_records_do_not_take_sequence_slots(self):
        self.batch.records[1]['selected']=False
        p=self.batch.apply_sequence('A001','2026-12-18')
        self.assertEqual([r['index'] for r in p],[1,3,4])
        self.assertEqual(self.batch.records[2]['contract_no'],'A002')
        self.assertNotIn('contract_no',self.batch.records[1])

    def test_month_year_and_leap_day_boundaries(self):
        p=self.batch.sequence_preview('001','2026-12-31',False)
        self.assertEqual(p[1]['contract_date'],'2027-01-01')
        p=self.batch.sequence_preview('001','2028-02-28',False)
        self.assertEqual(p[1]['contract_date'],'2028-02-29')

    def test_invalid_input_and_overflow_leave_records_untouched(self):
        import copy
        before=copy.deepcopy(self.batch.records)
        for number,day,width in [('A','2026-12-18',None),('001','',None),('001','2026-02-30',None),('HT999','2026-12-18',3),('001','2026-12-18',4),('001','2026-12-18','1.5')]:
            with self.assertRaises(ValueError):self.batch.apply_sequence(number,day,True,width)
        self.assertEqual(self.batch.records,before)
        self.assertFalse(self.batch.state_path.exists())

    def test_collisions_with_unchecked_records_are_reported(self):
        self.batch.records[3].update(selected=False,contract_no='A002')
        with self.assertRaisesRegex(ValueError,'重复'):self.batch.apply_sequence('A001','2026-12-18')

    def test_preview_no_mutation_manual_edit_and_reload(self):
        self.batch.sequence_preview('QA009','2026-12-18')
        self.assertNotIn('contract_no',self.batch.records[0])
        self.batch.apply_sequence('QA009','2026-12-18')
        self.batch.edit(self.batch.records[1],dict(contract_no='MANUAL',contract_date='2026-12-25'))
        self.batch.persist()
        b=Batch.restore(self.batch.state_path)
        self.assertEqual(b.records[1]['contract_no'],'MANUAL')
        self.assertEqual(b.records[1]['contract_date'],'2026-12-25')
        self.assertEqual(b.records[2]['contract_no'],'QA011')
        self.assertFalse(b.records[0]['reviewed']);self.assertTrue(b.records[0]['dirty'])

    def test_write_failure_rolls_back_in_memory(self):
        import copy
        before=copy.deepcopy(self.batch.records)
        with patch.object(self.batch,'persist',side_effect=PermissionError('denied')):
            with self.assertRaises(PermissionError):self.batch.apply_sequence('001','2026-12-18')
        self.assertEqual(self.batch.records,before)

    def test_excel_dates_and_numbers_follow_manual_override(self):
        from openpyxl import load_workbook
        self.batch.apply_sequence('QA001','2026-12-18')
        self.batch.edit(self.batch.records[1],dict(contract_no='FINAL-01',contract_date='2026-12-25'))
        for r in self.batch.records:self.batch.confirm(r)
        self.batch.save_selected(Path(self.temp.name)/'output')
        book=load_workbook(self.batch.records[1]['xlsx'])
        try:
            self.assertEqual(book['购销合同']['I3'].value,'FINAL-01')
            self.assertEqual(book['购销合同']['B54'].value.date().isoformat(),'2026-12-25')
            self.assertEqual(book['购销合同']['H54'].value.date().isoformat(),'2026-12-25')
        finally:book.close()
