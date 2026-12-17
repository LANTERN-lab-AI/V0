"""Synthetic layout fixtures; these do not substitute for a real CRT validation."""
import csv,gzip,json,sys,tempfile,unittest
from pathlib import Path
from openpyxl import Workbook,load_workbook
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from prepare_crf import run,extract,norm,annual_year,read_catalog,HEADERS,clear_caches


def fixture(path,year=2023):
    b=Workbook();s=b.active;s.title='Table4.A';s['B1']='Inventory year';s['I1']=year
    s['B7']='Land-use category';s['C7']='Total area';s['C9']='kha'
    s.merge_cells('D7:E7');s['D7']='Net carbon stock change in soils'
    s['D8']='Mineral soils';s['E8']='Organic soils';s['D9']='kt C';s['E9']='kt C'
    s['B10']='4.A. Total forest land';s['C10']=10;s['D10']=-3;s['E10']='NO'
    s['B11']='A blank category';s['B12']='A formula category';s['C12']='=1+2'
    t=b.create_sheet('Table10s1');t['B1']='Inventory year';t['I1']=year
    t['B7']='GREENHOUSE GAS SOURCE AND SINK CATEGORIES';t['C7']=1990;t['D7']=2023
    t['C8']='kt CO2 equivalents (kt)';t['D8']='kt CO2 equivalents (kt)'
    t['B10']='4. Land use, land-use change and forestry';t['C10']=2000;t['D10']=-5
    u=b.create_sheet('Unmapped source');u['A1']='Country-specific new category';u['B2']='NE'
    b.save(path);b.close()


def selector(row='4.A. Total forest land',column='Total area',unit='kha',table='Table4.A'):
    return dict(Sector='LULUCF',Table=table,Input_row=row,Input_column=column,**{'Unit ':unit})


class ImporterTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup);self.p=Path(self.tmp.name)
        self.source=self.p/'source';self.source.mkdir();fixture(self.source/'CAN_2025_2023.xlsx')
        self.catalog=self.p/'catalog.csv'
        self.rows=[selector(),selector(column='Net carbon stock change in soils - Mineral soils',unit='kt C'),
            selector(column='Net carbon stock change in soils - Organic soils',unit='kt C'),
            selector(row='A missing category'),selector(row='A blank category'),selector(row='A formula category'),
            selector(row='4. Land use, land-use change and forestry',column='',unit='kt CO2 equivalents (kt)',table='Table10s1')]
        with self.catalog.open('w',newline='') as f:
            w=csv.DictWriter(f,fieldnames=HEADERS[2:]);w.writeheader();w.writerows(self.rows)
        self.output=self.p/'output/Data_view_CAN.xlsx';self.addCleanup(clear_caches)
    def go(self,**kw):return run('CAN',self.source,self.output,self.catalog,**kw)
    def test_full_import_summary_and_raw_provenance(self):
        info=self.go();self.assertEqual(info['Years'],[1990,2023]);self.assertEqual(info['Rows'],7)
        b=load_workbook(self.output,data_only=True);self.addCleanup(b.close);s=b['Data']
        self.assertEqual([s.cell(5,c).value for c in range(2,11)],[*HEADERS,1990,2023])
        self.assertEqual(s['J6'].value,10);self.assertEqual(s['J7'].value,-3);self.assertEqual(s['J8'].value,'NO')
        self.assertEqual(s['I12'].value,2000);self.assertEqual(s['J12'].value,-5)
        self.assertEqual(s['C6'].value,'CAN');self.assertIsNone(s['J9'].value)
        with self.output.with_suffix('.audit.csv').open(encoding='utf-8-sig') as f:audit=list(csv.DictReader(f))
        self.assertTrue(any(r['Status']=='Missing_row_label' for r in audit))
        self.assertTrue(any(r['Status']=='Blank_source_cell' for r in audit))
        self.assertTrue(any(r['Status']=='Formula_without_cached_value' for r in audit))
        with gzip.open(self.output.with_suffix('.raw_cells.csv.gz'),'rt') as f:raw=list(csv.DictReader(f))
        self.assertTrue(any(r['Sheet']=='Unmapped source' and r['Cached_Value']=='NE' for r in raw))
        self.assertTrue(any(r['Source_Type']=='f' and r['Source_Value']=='=1+2' for r in raw))
        self.assertEqual(len(info['Sources'][0]['SHA256']),64)
    def test_duplicate_year_rejected_without_partial_outputs(self):
        fixture(self.source/'another.xlsx')
        with self.assertRaisesRegex(ValueError,'Multiple workbooks'):self.go()
        self.assertFalse(self.output.exists());self.assertFalse(self.output.with_suffix('.raw_cells.csv.gz').exists())
    def test_manifest_selects_one_version(self):
        fixture(self.source/'another.xlsx')
        m=self.p/'manifest.csv';m.write_text('File,Year\nCAN_2025_2023.xlsx,2023\n')
        self.assertEqual(self.go(manifest=m)['Annual_source_years'],[2023])
    def test_unit_mismatch_blocks_value(self):
        b=load_workbook(self.source/'CAN_2025_2023.xlsx');b['Table4.A']['C9']='ha';b.save(self.source/'CAN_2025_2023.xlsx');b.close()
        info=self.go();self.assertTrue(any(k.startswith('Unit_not_confirmed') for k in info['Status_counts']))
        b=load_workbook(self.output);self.assertIsNone(b['Data']['J6'].value);b.close()
    def test_explicit_mapping_and_scale(self):
        p=self.p/'override.csv';p.write_text('Table,Input_row,Input_column,Unit,Year,Sheet,Cell,Multiplier\nTable4.A,4.A. Total forest land,Total area,kha,2023,Table4.A,C10,0.001\n')
        self.go(overrides=p);b=load_workbook(self.output);self.assertEqual(b['Data']['J6'].value,.01);b.close()
    def test_missing_notation_never_zero_and_zero_retained(self):
        p=self.source/'CAN_2025_2023.xlsx';b=load_workbook(p);b['Table4.A']['C10']=0;b.save(p);b.close()
        self.go();b=load_workbook(self.output);s=b['Data'];self.assertEqual(s['J6'].value,0);self.assertIsNone(s['J9'].value);b.close()
    def test_duplicate_labels_not_first_picked(self):
        p=self.source/'CAN_2025_2023.xlsx';b=load_workbook(p);b['Table4.A']['B13']='4.A. Total forest land';b['Table4.A']['C13']=100;b.save(p);b.close()
        info=self.go();self.assertIn('Ambiguous_row_label',info['Status_counts'])
    def test_output_and_overwrite_guards(self):
        self.go()
        # Normal runs now replace all generated outputs without a flag.
        source=self.source/'CAN_2025_2023.xlsx';before=source.read_bytes()
        for suffix in ['.xlsx','.audit.csv','.raw_cells.csv.gz','.summary.json']:
            self.output.with_suffix(suffix).write_bytes(b'old generated result')
        self.go()
        from openpyxl import load_workbook
        book=load_workbook(self.output,read_only=True);self.assertIn('Reconciliation',book.sheetnames);book.close()
        self.assertEqual(source.read_bytes(),before)
        with self.assertRaisesRegex(ValueError,'already exists'):self.go(overwrite=False)
        with self.assertRaisesRegex(ValueError,'outside'):run('CAN',self.source,self.source/'out.xlsx',self.catalog)
    def test_year_ambiguity_and_footnote_normalisation(self):
        b=Workbook();s=b.active;s['A1']='Submission 2025'
        with self.assertRaisesRegex(ValueError,'ambiguous'):annual_year(b,Path('CAN_2025_2023.xlsx'))
        self.assertEqual(annual_year(b,Path('CAN_2025_2023.xlsx'),submission_year=2025),2023)
        self.assertEqual(norm(' Forest land (managed) (1)\n'), 'forest land (managed)');b.close()
    def test_explicit_sum_does_not_treat_notation_as_zero(self):
        b=load_workbook(self.source/'CAN_2025_2023.xlsx');s=b['Table4.A']
        val,_,status=extract(s,s,selector(),2023,{'Cell':'C10;D10'})
        self.assertEqual(val,7)
        val,_,status=extract(s,s,selector(),2023,{'Cell':'C10;E10'})
        self.assertIsNone(val);self.assertEqual(status,'Incomplete_explicit_sum; Explicit_mapping_and_unit_scale');b.close()

if __name__=='__main__':unittest.main()
