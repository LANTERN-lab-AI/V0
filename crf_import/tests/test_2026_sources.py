"""Regression checks against seven 2026 Canada/Australia CRT source workbooks."""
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

class Sources2026Tests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.files={c:sorted(SOURCE.glob(c+'-CRT-2026-*.xlsx')) for c in ['CAN','AUS']}
        if len(cls.files['CAN'])!=4 or len(cls.files['AUS'])!=3:
            raise unittest.SkipTest('Set CRF_SAMPLE_DIR to the folder containing the seven supplied 2026 CRT files.')
        cls.tmp=tempfile.TemporaryDirectory();cls.addClassCleanup(cls.tmp.cleanup)
        cls.outputs=Path(os.environ.get('CRF_VALIDATION_DIR',cls.tmp.name));cls.outputs.mkdir(parents=True,exist_ok=True)
        cls.summary={};cls.audit={};cls.source_values={};cls.paths={}
        for country,files in cls.files.items():
            m=Path(cls.tmp.name)/(country+'.csv')
            with m.open('w',newline='') as f:
                w=csv.writer(f);w.writerow(['File','Year']);w.writerows((p.name,int(p.stem.rsplit('-',1)[1])) for p in files)
            out=cls.outputs/('Data_view_'+country+'.xlsx');cls.paths[country]=out
            cls.summary[country]=run(country,SOURCE,out,ROOT/'crf_catalog.csv',manifest=m,
                                     start_year=1990,end_year=2024,overwrite=True,
                reconciliation_config=LEGACY_MAPPING)
            with out.with_suffix('.audit.csv').open(encoding='utf-8-sig') as f:cls.audit[country]=list(csv.DictReader(f))
            # Independent source reads: collect requested cell coordinates once per
            # sheet. Do not reuse the importer's matching/layout functions.
            requests=defaultdict(lambda:defaultdict(set))
            for r in cls.audit[country]:
                if r['Cell']:
                    requests[r['File']][r['Sheet']].update(r['Cell'].split(';'))
            for p in files:
                b=load_workbook(p,read_only=True,data_only=True)
                for title,cells in requests[p.name].items():
                    coords=[coordinate_to_tuple(a) for a in cells]
                    for rr in b[title].iter_rows(max_row=max(r for r,c in coords),max_col=max(c for r,c in coords)):
                        for cell in rr:
                            if cell.value is not None and cell.coordinate in cells:
                                cls.source_values[p.name,title,cell.coordinate]=cell.value
                b.close()
    def lookup(self,country,year,table,row,column):
        records=[r for r in self.audit[country] if r['Year']==str(year) and r['Table']==table and r['Input_row']==row and r['Input_column']==column]
        self.assertEqual(len(records),1,(country,year,table,row,column));return records[0]
    def test_explicit_year_columns_and_missing_annual_coverage(self):
        expected={'CAN':[1996,2005,2008,2024],'AUS':[1992,2006,2024]}
        for c in ['CAN','AUS']:
            info=self.summary[c];self.assertEqual(info['Years'],list(range(1990,2025)))
            self.assertEqual(info['Annual_source_years'],expected[c])
            self.assertEqual(info['Missing_annual_years'],sorted(set(range(1990,2025))-set(expected[c])))
            self.assertFalse(info['Unit_assumption_enabled']);self.assertEqual(info['Summary_source_year'],2024)
            self.assertFalse(any(s.startswith('Unit_not_confirmed') for s in info['Status_counts']))
    def test_all_populated_audit_values_equal_original_source(self):
        checked=0
        for c in ['CAN','AUS']:
            for r in self.audit[c]:
                if not r['Cell'] or r['Output_Value']=='':continue
                parts=[self.source_values.get((r['File'],r['Sheet'],a)) for a in r['Cell'].split(';')]
                if r['Status'].startswith('Numeric'):
                    self.assertTrue(all(isinstance(v,(int,float)) for v in parts))
                    self.assertTrue(math.isclose(float(r['Output_Value']),sum(parts),rel_tol=1e-12,abs_tol=1e-8))
                else:self.assertEqual(r['Output_Value'],str(parts[0]).strip())
                checked+=1
        self.assertGreater(checked,13000)
    def test_explicit_source_coordinate_checks(self):
        checks=[('Table4','4. Total LULUCF','Total GHG emissions/removals','I10'),
                ('Table4.A','4.A. Total forest land','Total area','D10'),
                ('Table4.A','4.A. Total forest land','Carbon stock change in living biomass - Net change','P10'),
                ('Table4.A','4.A. Total forest land','NET CO2 EMISSIONS/ REMOVALS','U10')]
        for c,info in self.summary.items():
            for y in info['Annual_source_years']:
                for table,row,col,address in checks:
                    r=self.lookup(c,y,table,row,col);self.assertEqual(r['Cell'],address);self.assertTrue(r['Status'].startswith('Numeric'))
    def test_single_total_and_split_hwp_both_reconcile(self):
        for c,info in self.summary.items():
            for y in info['Annual_source_years']:
                r=self.lookup(c,y,'Table4.Gs1','4.G. TOTAL HWP','Net emissions/ removals')
                expected='G12;G24' if c=='CAN' else 'G10'
                self.assertEqual(r['Cell'],expected);self.assertTrue(r['Status'].startswith('Numeric'))
                p=next(p for p in self.files[c] if p.name==r['File'])
                b=load_workbook(p,read_only=True,data_only=True)
                self.assertTrue(math.isclose(float(r['Output_Value']),b['Table4']['C29'].value,rel_tol=1e-12,abs_tol=1e-8));b.close()
    def test_saved_data_matches_every_audited_value(self):
        checked=0
        for c in ['CAN','AUS']:
            audit={(r['Table'],r['Input_row'],r['Input_column'],r['Unit'],int(r['Year'])):r for r in self.audit[c]}
            b=load_workbook(self.paths[c],read_only=True,data_only=True);rows=b['Data'].iter_rows(values_only=True)
            for _ in range(4):next(rows)
            headers=next(rows);self.assertEqual(headers[8:],tuple(range(1990,2025)))
            for row in rows:
                self.assertEqual(row[2],c)
                for i,y in enumerate(headers[8:],8):
                    r=audit.get((row[4],row[5],row[6] or '',row[7] or '',y));v=row[i] if i<len(row) else None
                    if r is None or r['Output_Value']=='':self.assertIsNone(v)
                    elif r['Status'].startswith('Numeric'):
                        self.assertTrue(math.isclose(v,float(r['Output_Value']),rel_tol=1e-12,abs_tol=1e-8));checked+=1
                    else:self.assertEqual(str(v),r['Output_Value']);checked+=1
            b.close()
        self.assertGreater(checked,13000)
    def test_latest_table10s1_covers_all_requested_years(self):
        for c in ['CAN','AUS']:
            r=[r for r in self.audit[c] if r['Table']=='Table10s1' and r['Input_row']=='4. Land use, land-use change and forestry']
            self.assertEqual(len(r),35);self.assertTrue(all('-2024.xlsx' in a['File'] for a in r))
            self.assertTrue(all(a['Status']=='Numeric' for a in r))

    def test_reconciliation_tab_yearly_checks_and_missing_inputs(self):
        for c in ['CAN','AUS']:
            b=load_workbook(self.paths[c],read_only=True,data_only=True)
            self.assertEqual(b.sheetnames,['Data','Reconciliation'])
            rr=b['Reconciliation'].iter_rows(values_only=True);h=next(rr)
            national=[dict(zip(h,r)) for r in rr if r[0]=='National']
            self.assertEqual([r['Year'] for r in national],list(range(1990,2025)))
            for r in national:
                if r['Year'] in self.summary[c]['Annual_source_years']:
                    self.assertEqual(r['Category_Sum_Status'],'Within tolerance')
                    self.assertAlmostEqual(r['Category_Sum_Difference_ktCO2e'],0,places=7)
                else:self.assertEqual(r['Status'],'Incomplete inputs')
            b.close()
