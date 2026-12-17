"""Integration checks for the supplied Canada 1996/2011 files (not bundled)."""
import csv,json,os,tempfile,unittest
from pathlib import Path
from openpyxl import load_workbook
from prepare_crf import annual_year,run,read_catalog,extract,clear_caches
from layouts import source_coordinates,set_bounds
ROOT=Path(__file__).resolve().parents[1]
# Pin the older hand-made mapping so these source checks do not depend on the live LANTERN workbook.
LEGACY_MAPPING=ROOT/'lulucf_pool_config_legacy.xlsx'
SOURCE=Path(os.environ.get('CRF_SAMPLE_DIR',ROOT/'sample_sources'))

class CanadaSourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.files={y:next(iter(SOURCE.glob(f'CAN-CRT-2025-V0.5-{y}-*_approved.xlsx')),None) for y in [1996,2011]}
        if not all(cls.files.values()):raise unittest.SkipTest('Set CRF_SAMPLE_DIR to the folder containing the two original Canada workbooks.')
        cls.temp=tempfile.TemporaryDirectory();cls.addClassCleanup(cls.temp.cleanup)
        p=Path(cls.temp.name);m=p/'manifest.csv'
        with m.open('w',newline='') as f:
            w=csv.writer(f);w.writerow(['File','Year']);w.writerows((v.name,k) for k,v in cls.files.items())
        cls.output=p/'Data_view_CAN.xlsx'
        cls.summary=run('CAN',SOURCE,cls.output,ROOT/'crf_catalog.csv',manifest=m,
                reconciliation_config=LEGACY_MAPPING)
        with cls.output.with_suffix('.audit.csv').open(encoding='utf-8-sig') as f:cls.audit=list(csv.DictReader(f))
        cls.books={y:load_workbook(f,read_only=True,data_only=True) for y,f in cls.files.items()}
        for b in cls.books.values():cls.addClassCleanup(b.close)
    def test_inventory_year_is_not_submission_year(self):
        for y,b in self.books.items():self.assertEqual(annual_year(b,self.files[y]),y)
    def test_explicit_forest_and_total_source_coordinates(self):
        checks=[('Table4','4. Total LULUCF','Net CO2 emissions/removals','C10'),
                ('Table4','4. Total LULUCF','Total GHG emissions/removals','I10'),
                ('Table4','4.A. Forest land','Net CO2 emissions/removals','C11'),
                ('Table4.A','4.A. Total forest land','Total area','D10'),
                ('Table4.A','4.A. Total forest land','Carbon stock change in living biomass - Net change','P10'),
                ('Table4.A','4.A. Total forest land','Net carbon stock change in soils - Mineral soils','S10'),
                ('Table4.A','4.A. Total forest land','NET CO2 EMISSIONS/ REMOVALS','U10'),
                ('Table4.B','4.B. Total cropland','Net carbon stock change in soils - Mineral soils','Q10')]
        for year,b in self.books.items():
            for table,row,column,address in checks:
                matches=[r for r in self.audit if r['Year']==str(year) and r['Table']==table and r['Input_row']==row and r['Input_column']==column]
                self.assertEqual(len(matches),1,(year,table,row,column));r=matches[0]
                self.assertEqual(r['Cell'],address);self.assertEqual(r['Status'],'Numeric')
                self.assertAlmostEqual(float(r['Output_Value']),b[table][address].value,places=8)
    def test_every_populated_audited_value_matches_its_source_cells(self):
        checks=0
        byname={p.name:self.books[y] for y,p in self.files.items()}
        for r in self.audit:
            if not r['Cell'] or not r['Output_Value']:continue
            b=byname[r['File']];parts=[b[r['Sheet']][a].value for a in r['Cell'].split(';')]
            if r['Status'].startswith('Numeric'):
                self.assertTrue(all(isinstance(v,(int,float)) for v in parts))
                self.assertAlmostEqual(float(r['Output_Value']),sum(parts),places=8)
            else:self.assertEqual(r['Output_Value'],str(parts[0]).strip())
            checks+=1
        self.assertGreater(checks,3000)
    def test_hwp_parts_sum_to_reported_hwp(self):
        for year,b in self.books.items():
            r=next(r for r in self.audit if r['Year']==str(year) and r['Table']=='Table4.Gs1')
            value=b['Table4.Gs1']['G12'].value+b['Table4.Gs1']['G24'].value
            self.assertEqual(r['Cell'],'G12;G24');self.assertAlmostEqual(float(r['Output_Value']),value,places=8)
            self.assertAlmostEqual(value,b['Table4']['C29'].value,places=8)
    def test_summary_and_detailed_year_coverage(self):
        self.assertEqual(self.summary['Annual_source_years'],[1996,2011]);self.assertEqual(self.summary['Years'],list(range(1990,2012)))
        self.assertGreater(self.summary['Status_counts']['Missing_annual_workbook'],0)
        self.assertFalse(self.summary['Unit_assumption_enabled'])
        summary=[r for r in self.audit if r['Table']=='Table10s1' and r['Input_row']=='4. Land use, land-use change and forestry']
        self.assertEqual(len(summary),22)
        latest=self.books[2011]['Table10s1']
        for r in summary:
            self.assertIn('-2011-',r['File']);self.assertAlmostEqual(float(r['Output_Value']),latest[r['Cell']].value,places=8)
    def test_source_forest_difference_is_preserved(self):
        for year,b in self.books.items():
            self.assertNotEqual(b['Table4']['C11'].value,b['Table4.A']['U10'].value)
            rows=[r for r in self.audit if r['Year']==str(year)]
            total=next(r for r in rows if r['Table']=='Table4' and r['Input_row']=='4.A. Forest land' and r['Input_column']=='Net CO2 emissions/removals')
            detail=next(r for r in rows if r['Table']=='Table4.A' and r['Input_row']=='4.A. Total forest land' and r['Input_column']=='NET CO2 EMISSIONS/ REMOVALS')
            self.assertAlmostEqual(float(total['Output_Value'])-float(detail['Output_Value']),b['Table4']['C11'].value-b['Table4.A']['U10'].value,places=8)
