"""Repeated HWP methods may agree on sole NO; amounts/mixed states stay distinct."""
import unittest
from openpyxl import Workbook
from prepare_crf import extract,clear_caches

class HwpNotationBlockTests(unittest.TestCase):
    def setUp(self):
        self.b=Workbook();self.addCleanup(self.b.close);self.addCleanup(clear_caches)
        self.s=self.b.active;self.s.title='Table4.Gs1'
        for h,r in [(7,10),(17,20)]:
            self.s.cell(h,2,'GREENHOUSE GAS SOURCE AND SINK');self.s.cell(h,7,'Net emissions/ removals')
            self.s.cell(h+2,7,'(kt CO2)');self.s.cell(r,2,'4.G. TOTAL HWP from domestic harvest')
        self.sel={'Table':'Table4.Gs1','Input_row':'4.G. TOTAL HWP','Input_column':'Net emissions/ removals','Unit ':'kt CO2'}
    def go(self):return extract(self.s,self.s,self.sel,2024)
    def test_agreed_no_preserves_notation_and_all_source_cells(self):
        self.s['G10']='NO';self.s['G20']='NO'
        self.assertEqual(self.go(),('NO','G10;G20','Notation; Agreed_NO_HWP_reporting_blocks'))
    def test_no_and_numeric_zero_are_not_collapsed(self):
        self.s['G10']='NO';self.s['G20']=0
        self.assertEqual(self.go(),(None,'','Ambiguous_HWP_reporting_blocks'))
    def test_matching_numeric_totals_are_still_ambiguous(self):
        self.s['G10']=-7.;self.s['G20']=-7.
        self.assertEqual(self.go(),(None,'','Ambiguous_HWP_reporting_blocks'))
    def test_combined_notation_is_not_accepted_as_no(self):
        self.s['G10']='NO';self.s['G20']='NA,NO'
        self.assertEqual(self.go(),(None,'','Ambiguous_HWP_reporting_blocks'))
    def test_all_no_still_requires_confirmed_units(self):
        self.s['G10']='NO';self.s['G20']='NO';self.s['G19']='unknown'
        self.assertEqual(self.go(),(None,'G10;G20','Unit_not_confirmed; HWP_reporting_blocks'))
