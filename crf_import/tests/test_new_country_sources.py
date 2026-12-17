"""Integration checks against ten original BLR, ISL and EUA workbooks."""
import csv,json,math,os,tempfile,unittest
from collections import defaultdict
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
from prepare_crf import run
ROOT=Path(__file__).resolve().parents[1]
# Pin the older hand-made mapping so these source checks do not depend on the live LANTERN workbook.
LEGACY_MAPPING=ROOT/'lulucf_pool_config_legacy.xlsx'
SOURCE=Path(os.environ.get('CRF_SAMPLE_DIR',ROOT/'sample_sources'))
EXPECTED={'BLR':{y:f'BLR-CRT-2026-V1.0-{y}.xlsx' for y in [1990,1999,2004,2024]},
          'ISL':{y:f'ISL-CRT-2026-V2.0-{y}.xlsx' for y in [1997,2011,2024]},
          'EUA':{y:f'EUA_CRT_{y}.xlsx' for y in [1996,2005,2024]}}

class NewCountrySourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not all((SOURCE/n).is_file() for files in EXPECTED.values() for n in files.values()):
            raise unittest.SkipTest('Set CRF_SAMPLE_DIR to the folder with the ten supplied BLR/ISL/EUA originals.')
        cls.tmp=tempfile.TemporaryDirectory();cls.addClassCleanup(cls.tmp.cleanup)
        cls.outputs=Path(os.environ.get('CRF_NEW_COUNTRY_RESULTS',cls.tmp.name));cls.outputs.mkdir(parents=True,exist_ok=True)
        cls.summaries={};cls.audit={};cls.paths={};cls.source_values={}
        for country,files in EXPECTED.items():
            manifest=Path(cls.tmp.name)/(country+'.csv')
            with manifest.open('w',newline='') as f:
                w=csv.writer(f);w.writerow(['File','Year']);w.writerows((n,y) for y,n in files.items())
            out=cls.outputs/f'Data_view_{country}.xlsx';cls.paths[country]=out
            cls.summaries[country]=run(country,SOURCE,out,ROOT/'crf_catalog.csv',manifest=manifest,start_year=1990,end_year=2024,
                reconciliation_config=LEGACY_MAPPING)
            with out.with_suffix('.audit.csv').open(encoding='utf-8-sig') as f:cls.audit[country]=list(csv.DictReader(f))
            requests=defaultdict(lambda:defaultdict(set))
            for r in cls.audit[country]:
                if r['Cell']:requests[r['File']][r['Sheet']].update(r['Cell'].split(';'))
            for name in files.values():
                b=load_workbook(SOURCE/name,read_only=True,data_only=True)
                for title,addresses in requests[name].items():
                    coords=[coordinate_to_tuple(a) for a in addresses]
                    for rr in b[title].iter_rows(max_row=max(r for r,c in coords),max_col=max(c for r,c in coords)):
                        for cell in rr:
                            if cell.value is not None and cell.coordinate in addresses:cls.source_values[name,title,cell.coordinate]=cell.value
                b.close()
    def test_every_populated_audit_value_matches_original_cells(self):
        checked=0
        for country,records in self.audit.items():
            for r in records:
                if not r['Cell'] or r['Output_Value']=='':continue
                parts=[self.source_values.get((r['File'],r['Sheet'],a)) for a in r['Cell'].split(';')]
                if r['Status'].startswith('Numeric'):
                    self.assertTrue(math.isclose(float(r['Output_Value']),sum(float(v) for v in parts),rel_tol=1e-12,abs_tol=1e-8))
                else:self.assertEqual(r['Output_Value'],str(parts[0]).strip())
                checked+=1
        self.assertGreater(checked,15000)
    def test_all_saved_values_and_year_limits(self):
        for country in EXPECTED:
            audit={(r['Table'],r['Input_row'],r['Input_column'],r['Unit'],int(r['Year'])):r for r in self.audit[country]}
            b=load_workbook(self.paths[country],read_only=True,data_only=True)
            self.assertEqual(b.sheetnames,['Data','Reconciliation']);rr=b['Data'].iter_rows(values_only=True)
            for _ in range(4):next(rr)
            h=next(rr);self.assertEqual(h[8:],tuple(range(1990,2025)))
            for row in rr:
                self.assertEqual(row[2],country)
                for col,y in enumerate(h[8:],8):
                    value=row[col] if col<len(row) else None;r=audit.get((row[4],row[5],row[6] or '',row[7] or '',y))
                    if not r or r['Output_Value']=='':self.assertIsNone(value)
                    elif r['Status'].startswith('Numeric'):self.assertTrue(math.isclose(value,float(r['Output_Value']),rel_tol=1e-12,abs_tol=1e-8))
                    else:self.assertEqual(str(value),r['Output_Value'])
            b.close()
    def test_forest_area_and_absolute_stock_changes_match_coordinates(self):
        for country,files in EXPECTED.items():
            for year,name in files.items():
                for column,address in [('Total area','D10'),('Carbon stock change in living biomass - Net change','P10'),('NET CO2 EMISSIONS/ REMOVALS','U10')]:
                    r=next(r for r in self.audit[country] if r['Year']==str(year) and r['Table']=='Table4.A' and r['Input_row']=='4.A. Total forest land' and r['Input_column']==column)
                    self.assertEqual(r['Cell'],address);self.assertTrue(r['Status'].startswith('Numeric'))
    def test_iceland_and_eua_hwp_but_no_invented_belarus_hwp(self):
        for c,files in EXPECTED.items():
            for year,name in files.items():
                r=next(r for r in self.audit[c] if r['Year']==str(year) and r['Table']=='Table4.Gs1')
                if c=='BLR':self.assertEqual(r['Output_Value'],'');self.assertEqual(r['Status'],'Incomplete_HWP_sum')
                else:
                    self.assertTrue(r['Status'].startswith('Numeric'))
                    b=load_workbook(SOURCE/name,read_only=True,data_only=True)
                    self.assertTrue(math.isclose(float(r['Output_Value']),b['Table4']['C29'].value,rel_tol=1e-12,abs_tol=1e-8));b.close()
                    if c=='EUA':self.assertEqual(r['Sheet'],'Table4.Gs1 ');self.assertEqual(r['Cell'],'G28')
    def test_eua_country_alias_and_empty_summary_not_filled(self):
        info=self.summaries['EUA'];self.assertEqual({s['Reported_country'] for s in info['Sources']},{'EUU'})
        summary=[r for r in self.audit['EUA'] if r['Table']=='Table10s1'];self.assertTrue(all(r['Output_Value']=='' for r in summary))
        self.assertTrue(any(r['Year']=='1990' and r['Status']=='Blank_source_cell' for r in summary))
        self.assertTrue(any(r['Year']=='2024' and r['Status']=='Missing_summary_year' for r in summary))
    def test_new_reported_total_checks_and_mapping_limits(self):
        for c in EXPECTED:
            b=load_workbook(self.paths[c],read_only=True,data_only=True);rr=b['Reconciliation'].iter_rows(values_only=True);h=next(rr)
            national=[dict(zip(h,r)) for r in rr if r[0]=='National'];self.assertEqual(len(national),35)
            self.assertTrue(all(r['Status']=='Mapping unavailable' for r in national))
            for r in national:
                if r['Year'] in EXPECTED[c]:
                    self.assertEqual(r['Table4_Total_Status'],'Reference unavailable' if c=='EUA' else 'Within tolerance')
                    if c=='ISL':
                        self.assertEqual(r['Category_Sum_Status'],'Incomplete reported categories')
                        self.assertIn('4.F. Other land: Reported NA,NO',r['Category_Sum_Missing'])
                        self.assertIn('4.H. Other: Reported NA',r['Category_Sum_Missing'])
                        self.assertIsNone(r['Reported_Category_Sum_ktCO2e'])
            b.close()
