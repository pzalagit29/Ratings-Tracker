import sys, unittest, io, zipfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import tracker_engine as e
from xlsx_utils import read_tracker, export_workbook

class TrackerCoreTests(unittest.TestCase):
    def test_downgrade_policy(self):
        self.assertTrue(e.is_eligible_downgrade('A','A-')[0])
        self.assertTrue(e.is_eligible_downgrade('BBB-','BB+')[0])
        self.assertFalse(e.is_eligible_downgrade('BB+','BB')[0])
        self.assertTrue(e.is_eligible_downgrade('A3','A4+')[0])
        self.assertFalse(e.is_eligible_downgrade('A4+','A4')[0])
    def test_amount_column_mapping(self):
        self.assertEqual(e.row_to_values({'Amount (Rs in Cr)':'125.5'})[8], '125.5')
    def test_master_roundtrip_and_review_log(self):
        master=Path('/mnt/data/Ratings Tracker.xlsx').read_bytes()
        before=read_tracker(master)
        out=export_workbook(master, [], [{'source':'test.msg','subject':'test','email_date':'2026-12-31','url':'','status':'Out of scope','missing':'','research_url':'','notes':'test audit'}], daily=False)
        self.assertEqual(len(before['rows']),len(read_tracker(out)['rows']))
        with zipfile.ZipFile(io.BytesIO(out)) as z:
            self.assertIn('xl/workbook.xml',z.namelist())
            self.assertTrue(any('worksheets/sheet' in n for n in z.namelist()))
if __name__=='__main__': unittest.main()
