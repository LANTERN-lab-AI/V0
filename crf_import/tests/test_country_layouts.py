"""Observed extra layouts, explicit year labels and conservative source handling."""
import unittest
from unittest.mock import patch
from openpyxl import Workbook
from prepare_crf import extract,column_matches,clear_caches,year_number,value_status,source_identity,norm
from reconciliation import build

class CountryLayoutTests(unittest.TestCase):
    def setUp(self):self.b=Workbook();self.addCleanup(self.b.close);self.addCleanup(clear_caches)
    def hwp(self):
        s=self.b.active;s.title='Table4.Gs1 '
        for h,u,d in [(7,9,10),(25,27,28)]:
            s.cell(h,2,'GREENHOUSE GAS SOURCE AND SINK');s.cell(h,7,'Net emissions/ removals')
            s.cell(h+1,7,'from HWP in use');s.cell(u,7,'(kt CO2)');s.cell(d,2,'4.G. TOTAL HWP from domestic harvest')
        return s
    def test_trailing_sheet_space_and_one_populated_reporting_block(self):
        s=self.hwp();s['G28']=-7.5
        sel={'Table':'Table4.Gs1','Input_row':'4.G. TOTAL HWP','Input_column':'Net emissions/ removals','Unit ':'kt CO2'}
        v,address,status=extract(s,s,sel,2024);self.assertEqual(v,-7.5);self.assertEqual(address,'G28');self.assertTrue(status.startswith('Numeric'))
    def test_two_populated_hwp_blocks_remain_ambiguous(self):
        s=self.hwp();s['G10']=-1.;s['G28']=-7.5
        v,_,status=extract(s,s,{'Table':'Table4.Gs1','Input_row':'4.G. TOTAL HWP','Input_column':'Net emissions/ removals','Unit ':'kt CO2'},2024)
        self.assertIsNone(v);self.assertEqual(status,'Ambiguous_HWP_reporting_blocks')
    def test_total_header_does_not_spread_into_empty_extra_columns(self):
        s=self.b.active;s.title='Table4(I)';s['B8']='Land-use category';s['L7']='Total Emissions (4)';s['I9']='(kt)';s['O1']='Additional information'
        self.assertEqual(column_matches(s,'Total Emissions','Table4(I)'),[12])
    def test_footnoted_year_does_not_expand_grouped_year_placeholders(self):
        self.assertEqual(year_number('1990 (1) '),1990);self.assertIsNone(year_number('(Years 1991 to 2019)'))
    def test_numeric_text_and_missing_markers(self):
        self.assertEqual(value_status('0',False),(0.,'Numeric_text'));self.assertEqual(value_status('-1.2e-3',False),(-.0012,'Numeric_text'))
        self.assertEqual(value_status('',False),(None,'Blank_source_cell'))
        self.assertEqual(value_status('–',False),(None,'Reported_missing_marker'))
        self.assertIsNone(value_status('1,234',False)[0])
    def test_reported_euu_identifier_recorded_without_relabelling_output(self):
        s=self.b.active;s.title='Table4';s['I3']='Country';s['J3']='EUU'
        with self.assertLogs(level='WARNING'):identity=source_identity(self.b,'EUA')
        self.assertEqual(identity['country'],'EUU')
        with self.assertRaisesRegex(ValueError,'source header'):source_identity(self.b,'CAN')
    def test_reported_bridges_work_without_a_projection_pool_mapping(self):
        labels=['4.A. Forest land','4.B. Cropland','4.C. Grassland','4.D. Wetlands','4.E. Settlements','4.F. Other land','4.G. Harvested wood products','4.H. Other']
        cat=[dict(Table='Table4',Input_row=x,Input_column='Total GHG emissions/removals',**{'Unit ':'kt CO2e'}) for x in labels+['4. Total LULUCF']]
        cat.append(dict(Table='Table10s1',Input_row='4. Land use, land-use change and forestry',Input_column='',**{'Unit ':'kt CO2 equivalents (kt)'}))
        vals={(i,2024):v for i,v in enumerate([1.,2.,3.,4.,5.,6.,7.,8.,36.,36.])}
        with patch('reconciliation.read_mapping',return_value=None):r=build('BLR',cat,[2024],vals,'missing.xlsx',norm)[0]
        self.assertEqual(r['Status'],'Mapping unavailable');self.assertEqual(r['Category_Sum_Status'],'Within tolerance');self.assertEqual(r['Table4_Total_Status'],'Within tolerance')
