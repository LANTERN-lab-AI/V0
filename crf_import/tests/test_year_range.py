"""Inclusive year limits for annual details, summary series and the CLI."""
import csv,json,subprocess,sys,unittest
from pathlib import Path
from openpyxl import load_workbook
import test_importer as fixtures
from test_importer import fixture
from prepare_crf import run,annual_year

class YearRangeTests(unittest.TestCase):
    setUp=fixtures.ImporterTests.setUp
    go=fixtures.ImporterTests.go
    def test_inclusive_range_and_absent_annual_year(self):
        info=self.go(start_year=2022,end_year=2024)
        self.assertEqual(info['Years'],[2022,2023,2024]);self.assertEqual(info['Annual_source_years'],[2023])
        self.assertEqual(info['Missing_annual_years'],[2022,2024])
        b=load_workbook(self.output,read_only=True);headers=next(b['Data'].iter_rows(min_row=5,max_row=5,values_only=True));b.close()
        self.assertEqual(headers[8:],(2022,2023,2024))
        self.assertIn('Missing_summary_year',info['Status_counts'])
    def test_latest_summary_can_be_outside_annual_range(self):
        info=self.go(start_year=1990,end_year=1990)
        self.assertEqual(info['Years'],[1990]);self.assertEqual(info['Annual_source_years'],[])
        self.assertEqual(info['Summary_source_year'],2023);self.assertEqual(info['Source_years_outside_range'],[2023])
        b=load_workbook(self.output);s=b['Data'];self.assertIsNone(s['I6'].value);self.assertEqual(s['I12'].value,2000);b.close()
    def test_outside_annual_files_do_not_add_output_years(self):
        fixture(self.source/'CAN_2020.xlsx',year=2020)
        info=self.go(start_year=2023,end_year=2023)
        self.assertEqual(info['Years'],[2023]);self.assertEqual(info['Annual_source_years'],[2023])
        self.assertEqual(info['Source_years_outside_range'],[2020])
        self.assertEqual(len(info['Sources']),2)
    def test_invalid_year_limits(self):
        for kw in [dict(start_year=2025,end_year=2024),dict(start_year=1990),dict(end_year=2024),
                   dict(start_year=True,end_year=2024),dict(start_year=1990,end_year=2201),dict(start_year=1990.5,end_year=2024)]:
            with self.subTest(kw=kw),self.assertRaises(ValueError):self.go(**kw)
        self.assertFalse(self.output.exists())
    def test_cli_year_switches(self):
        p=subprocess.run([sys.executable,str(Path(__file__).resolve().parents[1]/'prepare_crf.py'),
                          '--country','CAN','--input-dir',str(self.source),'--output',str(self.output),
                          '--catalog',str(self.catalog),'--start-year','2023','--end-year','2023','--no-pool-config'],
                         capture_output=True,text=True)
        self.assertEqual(p.returncode,0,p.stderr)
        # Repeating the same CLI command needs no --overwrite switch.
        again=subprocess.run(p.args,capture_output=True,text=True)
        self.assertEqual(again.returncode,0,again.stderr)
        protected=subprocess.run([*p.args,'--no-overwrite'],capture_output=True,text=True)
        self.assertNotEqual(protected.returncode,0);self.assertIn('already exists',protected.stderr)
        info=json.loads(self.output.with_suffix('.summary.json').read_text());self.assertEqual(info['Years'],[2023])
    def test_structured_filename_without_trailing_timestamp(self):
        from openpyxl import Workbook
        b=Workbook()
        self.assertEqual(annual_year(b,Path('CAN-CRT-2026-V2.0-1996.xlsx')),1996)
        b.close()


    def test_mixed_submission_versions_rejected(self):
        (self.source/'CAN_2025_2023.xlsx').unlink()
        fixture(self.source/'CAN-CRT-2025-V1.0-2020.xlsx',year=2020)
        fixture(self.source/'CAN-CRT-2026-V2.0-2023.xlsx',year=2023)
        with self.assertRaisesRegex(ValueError,'mix submission'):self.go(start_year=1990,end_year=2024)
