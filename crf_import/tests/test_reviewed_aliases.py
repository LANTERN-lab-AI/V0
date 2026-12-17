"""Exact legacy-label compatibility; no guessed code-only/fuzzy matching."""
import unittest
from openpyxl import Workbook
from prepare_crf import extract,row_matches,clear_caches

class ReviewedAliasTests(unittest.TestCase):
    def setUp(self):
        self.b=Workbook();self.addCleanup(self.b.close);self.addCleanup(clear_caches)
        self.s=self.b.active;self.s.title='Table4(III)'
        self.s['B8']='Land-use category';self.s['C8']='Area';self.s['C9']='(kha)'
        self.label='4(III).C.2.c. Wetlands converted to cropland'
        self.correct='4(III).C.2.c. Wetlands converted to grasslands'
        self.sel={'Table':'Table4(III)','Input_row':self.label,'Input_column':'Area','Unit ':'kha'}
    def test_reviewed_label_retains_identifier_and_reports_source_alias(self):
        self.s['B10']=self.correct;self.s['C10']=.78
        value,address,status=extract(self.s,self.s,self.sel,2024)
        self.assertEqual((value,address),(.78,'C10'));self.assertIn('Reviewed_row_label_alias',status)
        self.assertEqual(self.sel['Input_row'],self.label)
    def test_original_and_alternative_both_present_remain_ambiguous(self):
        self.s['B10']=self.correct;self.s['C10']=.78;self.s['B11']=self.label;self.s['C11']=9
        self.assertEqual(extract(self.s,self.s,self.sel,2024),(None,'','Ambiguous_row_label'))
    def test_same_code_with_unreviewed_label_does_not_match(self):
        self.s['B10']='4(III).C.2.c. Wetlands converted to settlements';self.s['C10']=9
        self.assertEqual(row_matches(self.s,self.label),[])
    def test_alias_is_table_specific(self):
        self.s.title='Unrelated';self.s['B10']=self.correct
        self.assertEqual(row_matches(self.s,self.label),[])
