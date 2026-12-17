"""Readable, configurable warnings without changing inventory observations."""
import csv,json,unittest
from pathlib import Path
import test_importer as fixtures
from test_importer import selector
from prepare_crf import norm
from required_inputs import missing_required_inputs,read_requirements


def requirement(allow=True):
    return dict(Name='forest land area',Sector='LULUCF',Table='Table4.A',Input_row='4.A. Total forest land',Input_column='Total area',Unit='kha',Allow_NO=allow)

class RequiredInputTests(unittest.TestCase):
    setUp=fixtures.ImporterTests.setUp
    go=fixtures.ImporterTests.go
    def config(self):
        path=self.p/'requirements.csv'
        with path.open('w',newline='') as f:
            w=csv.DictWriter(f,fieldnames=['Enabled','ISO3','Name','Sector','Table','Input_row','Input_column','Unit','Allow_NO'])
            w.writeheader();r=requirement();r.update(Enabled=True,ISO3='*');w.writerow(r)
        return path
    def direct(self,value,allow=True,status='Numeric',catalog=None):
        catalog=[selector()] if catalog is None else catalog
        audit=[['CAN','file.xlsx',2021,'Table4.A','4.A. Total forest land','Total area','kha','Table4.A','C10',status,value]]
        return missing_required_inputs('CAN',[requirement(allow)],catalog,[2021],{(0,2021):value},audit,norm,emit=False)
    def test_numeric_zero_does_not_warn(self):self.assertEqual(self.direct(0),[])
    def test_allowed_no_does_not_warn(self):self.assertEqual(self.direct('NO',True,'Notation'),[])
    def test_reported_ne_and_disallowed_no_warn_distinctly(self):
        a=self.direct('NE',True,'Notation');self.assertEqual(len(a),1);self.assertIn("'NE'",a[0]['Reason'])
        self.assertEqual(self.direct('NO',False,'Notation')[0]['Status'],'Reported_non_numeric_value')
    def test_missing_selector_and_unit_failures_are_explained(self):
        self.assertEqual(self.direct(None,catalog=[])[0]['Status'],'Required_selector_missing')
        r=self.direct(None,status='Unit_not_confirmed; Numeric')[0];self.assertIn('unit',r['Reason'])
    def test_warning_names_country_input_and_year(self):
        cfg=self.config()
        with self.assertLogs('crf.required_inputs',level='WARNING') as captured:
            result=self.go(start_year=2021,end_year=2023,requirements_path=cfg)
        self.assertIn('CAN: cannot find usable forest land area for year 2021 (annual workbook missing).','\n'.join(captured.output))
        self.assertEqual(result['Required_input_warning_count'],2)
        self.assertEqual([r['Year'] for r in result['Required_input_warnings']],[2021,2022])
        saved=json.loads(self.output.with_suffix('.summary.json').read_text())
        self.assertEqual(saved['Required_input_warnings'],result['Required_input_warnings'])
    def test_configuration_country_and_enabled_filters(self):
        cfg=self.config()
        with cfg.open('a') as f:
            f.write('False,*,disabled,LULUCF,Table4.A,missing,Total area,kha,True\n')
            f.write('True,AUS,Australian input,LULUCF,Table4.A,missing,Total area,kha,True\n')
        self.assertEqual(len(read_requirements(cfg,'CAN')),1)
        self.assertEqual(len(read_requirements(cfg,'AUS')),2)
    def test_duplicate_requirements_do_not_repeat_messages(self):
        r=requirement();a=[['CAN','',2021,'Table4.A','4.A. Total forest land','Total area','kha','','','Missing_annual_workbook',None]]
        issues=missing_required_inputs('CAN',[r,r],[selector()],[2021],{},a,norm,emit=False)
        self.assertEqual(len(issues),1)
    def test_blank_and_uncached_formula_reasons(self):
        self.assertEqual(self.direct(None,status='Blank_source_cell')[0]['Reason'],'source cell is blank')
        self.assertEqual(self.direct(None,status='Formula_without_cached_value')[0]['Reason'],'formula has no saved result')
