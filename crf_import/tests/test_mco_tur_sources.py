"""Integration checks against ten distinct original MCO and TUR workbooks."""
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
EXPECTED={c:{y:f'{c}-CRT-2026-V1.0-{y}'+('(1)' if y==2024 else '')+'.xlsx' for y in years}
          for c,years in [('MCO',[1990,1993,2007,2012,2024]),('TUR',[1993,1996,2009,2011,2024])]}

class McoTurSourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not all((SOURCE/n).is_file() for files in EXPECTED.values() for n in files.values()):
            raise unittest.SkipTest('Set CRF_SAMPLE_DIR to the folder with the ten distinct MCO/TUR originals.')
        cls.tmp=tempfile.TemporaryDirectory();cls.addClassCleanup(cls.tmp.cleanup)
        cls.outputs=Path(os.environ.get('CRF_MCO_TUR_RESULTS',cls.tmp.name));cls.outputs.mkdir(parents=True,exist_ok=True)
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
                    self.assertEqual(r['Cell'],address)
                    if country=='MCO':self.assertEqual(r['Output_Value'],'NO');self.assertEqual(r['Status'],'Notation')
                    else:self.assertTrue(r['Status'].startswith('Numeric'))
    def lookup(self,country,year,table,row,column):
        records=[r for r in self.audit[country] if r['Year']==str(year) and r['Table']==table and r['Input_row']==row and r['Input_column']==column]
        self.assertEqual(len(records),1);return records[0]
    def test_hwp_agreed_no_and_numeric_amounts(self):
        for c,files in EXPECTED.items():
            for y,name in files.items():
                r=self.lookup(c,y,'Table4.Gs1','4.G. TOTAL HWP','Net emissions/ removals')
                if c=='MCO':
                    self.assertEqual(r['Cell'],'G10;G20');self.assertEqual(r['Output_Value'],'NO')
                    self.assertEqual(r['Status'],'Notation; Agreed_NO_HWP_reporting_blocks')
                    for address in ['G10','G20']:self.assertEqual(self.source_values[name,'Table4.Gs1',address],'NO')
                    self.assertEqual(self.source_values[name,'Table4','C29'],'NO')
                else:
                    self.assertEqual(r['Cell'],'G11');self.assertTrue(r['Status'].startswith('Numeric'))
                    self.assertTrue(math.isclose(float(r['Output_Value']),self.source_values[name,'Table4','C29'],rel_tol=1e-12,abs_tol=1e-8))
    def test_national_checks_keep_mapping_and_notation_limits_visible(self):
        for c in EXPECTED:
            rows=[r for r in self.audit[c] if r['Table']=='Table10s1' and r['Input_row']=='4. Land use, land-use change and forestry']
            self.assertEqual(len(rows),35);self.assertTrue(all(r['Status']=='Numeric' and r['File'].endswith('2024(1).xlsx') for r in rows))
            b=load_workbook(self.paths[c],read_only=True,data_only=True);rr=b['Reconciliation'].iter_rows(values_only=True);h=next(rr)
            ns=[dict(zip(h,r)) for r in rr if r[0]=='National'];self.assertEqual(len(ns),35)
            for r in ns:
                if r['Year'] in EXPECTED[c]:
                    self.assertEqual(r['Table4_Total_Status'],'Within tolerance')
                    self.assertAlmostEqual(r['Table4_Total_Difference_ktCO2e'],0,places=7)
                    self.assertEqual(r['Category_Sum_Status'],'Within tolerance' if c=='MCO' else 'Incomplete reported categories')
                    if c=='TUR':self.assertIn('Other_GHG: Reported IE',r['Category_Sum_Missing'])
                self.assertIsNone(r['Calculated_ktCO2e'])
                self.assertEqual(r['Status'],'Incomplete inputs' if c=='TUR' else 'Mapping unavailable')
            b.close()
    def test_no_false_required_hwp_warnings_for_supplied_years(self):
        for c,summary in self.summaries.items():
            self.assertEqual(summary['Annual_source_years'],sorted(EXPECTED[c]))
            self.assertFalse(any(r['Input_Name']=='harvested wood products total' and r['Year'] in EXPECTED[c] for r in summary['Required_input_warnings']))
    def test_2024_duplicates_and_filename_suffix(self):
        import hashlib
        from prepare_crf import annual_year
        for c in EXPECTED:
            p=SOURCE/EXPECTED[c][2024];original=SOURCE/f'{c}-CRT-2026-V1.0-2024.xlsx'
            if original.exists():self.assertEqual(hashlib.sha256(p.read_bytes()).digest(),hashlib.sha256(original.read_bytes()).digest())
            b=load_workbook(p,read_only=True,data_only=True)
            self.assertEqual(annual_year(b,p,None,None),2024);b.close()
