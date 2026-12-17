"""Integration checks against six original RUS and CHE workbooks."""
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
EXPECTED={c:{y:f'{c}-CRT-2026-V1.0-{y}.xlsx' for y in years}
          for c,years in [('RUS',[1997,2006,2024]),('CHE',[1995,2005,2024])]}

class RusCheSourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not all((SOURCE/n).is_file() for files in EXPECTED.values() for n in files.values()):
            raise unittest.SkipTest('Set CRF_SAMPLE_DIR to the folder with the six supplied RUS/CHE originals.')
        cls.tmp=tempfile.TemporaryDirectory();cls.addClassCleanup(cls.tmp.cleanup)
        cls.outputs=Path(os.environ.get('CRF_RUS_CHE_RESULTS',cls.tmp.name));cls.outputs.mkdir(parents=True,exist_ok=True)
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
        self.assertGreater(checked,11000)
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
    def lookup(self,country,year,table,row,column):
        records=[r for r in self.audit[country] if r['Year']==str(year) and r['Table']==table and r['Input_row']==row and r['Input_column']==column]
        self.assertEqual(len(records),1);return records[0]
    def test_both_hwp_sources_match_native_table4(self):
        for c,files in EXPECTED.items():
            for y,name in files.items():
                r=self.lookup(c,y,'Table4.Gs1','4.G. TOTAL HWP','Net emissions/ removals')
                self.assertEqual(r['Cell'],'G11');self.assertTrue(r['Status'].startswith('Numeric'))
                self.assertTrue(math.isclose(float(r['Output_Value']),self.source_values[name,'Table4','C29'],rel_tol=1e-12,abs_tol=1e-8))
    def test_table10_history_and_native_national_bridges(self):
        for c in EXPECTED:
            rows=[r for r in self.audit[c] if r['Table']=='Table10s1' and r['Input_row']=='4. Land use, land-use change and forestry']
            self.assertEqual(len(rows),35);self.assertTrue(all(r['Status']=='Numeric' and r['File'].endswith('-2024.xlsx') for r in rows))
            b=load_workbook(self.paths[c],read_only=True,data_only=True);rr=b['Reconciliation'].iter_rows(values_only=True);h=next(rr)
            ns=[dict(zip(h,r)) for r in rr if r[0]=='National'];self.assertEqual(len(ns),35)
            for r in ns:
                if r['Year'] in EXPECTED[c]:
                    self.assertEqual(r['Table4_Total_Status'],'Within tolerance');self.assertEqual(r['Category_Sum_Status'],'Within tolerance')
                    self.assertAlmostEqual(r['Table4_Total_Difference_ktCO2e'],0,places=7)
                self.assertIsNone(r['Calculated_ktCO2e'])
                self.assertEqual(r['Status'],'Incomplete inputs' if c=='RUS' else 'Mapping unavailable')
            b.close()
    def test_reviewed_source_aliases_and_missing_subcategories(self):
        checks=[('4(III).C.2.c. Wetlands converted to cropland','C31',.78),
                ('4(III).D.2.a. Forest land converted to grasslands','C37',.673),
                ('4(III).E.2.e. Other land converted to cropland','C49',.153)]
        for label,address,value in checks:
            r=self.lookup('CHE',2024,'Table4(III)',label,'Area')
            self.assertEqual(r['Cell'],address);self.assertAlmostEqual(float(r['Output_Value']),value)
            self.assertIn('Reviewed_row_label_alias',r['Status'])
        # The RUS Table4(I) omits all country subcategories; no parent values
        # or numbers from another country may be propagated into these cells.
        rows=[r for r in self.audit['RUS'] if r['Table']=='Table4(I)' and r['Status']=='Missing_row_label']
        self.assertEqual(len(rows),630);self.assertTrue(all(r['Output_Value']=='' and r['Cell']=='' for r in rows))
        for c in EXPECTED:
            rs=[r for r in self.audit[c] if r['Table']=='Table4(IV)' and r['Input_row']=='4(IV).H. Other' and r['File']]
            self.assertTrue(rs);self.assertTrue(all('Reviewed_row_label_alias' in r['Status'] for r in rs))
    def test_mixed_notation_in_russia_is_preserved_and_blocks_pool_sum(self):
        for y in EXPECTED['RUS']:
            r=self.lookup('RUS',y,'Table4.A','4.A. Total forest land','Net carbon stock change in soils - Organic soils')
            self.assertEqual(r['Cell'],'T10');self.assertEqual(r['Output_Value'],'IE,NA,NO');self.assertEqual(r['Status'],'Notation')
        b=load_workbook(self.paths['RUS'],read_only=True,data_only=True);rr=b['Reconciliation'].iter_rows(values_only=True);h=next(rr)
        n=next(dict(zip(h,r)) for r in rr if r[0]=='National' and r[1]==2024)
        self.assertIn('A5: Reported IE,NA,NO',n['Missing_Inputs']);self.assertIn('HWP_GHG:CH4: Missing value',n['Missing_Inputs']);self.assertIsNone(n['Calculated_ktCO2e']);b.close()
