"""Units, closure, missing-input behavior and no forced residual in the new tab."""
import copy,unittest
from unittest.mock import patch
from reconciliation import build
from prepare_crf import norm


def fixture():
    def selector(table,row,col,unit):return dict(Sector='LULUCF',Table=table,Input_row=row,Input_column=col,**{'Unit ':unit})
    catalog=[selector('Table4.A','Forest','Factor','t C/ha'),selector('Table4.A','Forest','Area','kha'),
             selector('Table4','Forest','CH4','kt CH4'),selector('Table4','Forest','N2O','kt N2O'),
             selector('Table10s1','Forest','','kt CO2 equivalents (kt)'),
             selector('Table10s1','4. Land use, land-use change and forestry','','kt CO2 equivalents (kt)')]
    total=5*2*(-44/12)+28+.1*265
    values={(i,2021):v for i,v in enumerate([2,5,1,.1,total,total])}
    mapping={
      'LULUCF_Totals':[dict(Target_ID='Forest_CO2',Inputs=''),dict(Target_ID='LULUCF_CO2',Inputs='Forest_CO2')],
      'LULUCF_Components':[dict(Target_ID='Forest_CO2',Component_ID='A1',Component_Name='Carbon pool',Table='Table4.A',Input_row='Forest',Input_column='Factor',Expected_Unit='t C/ha',Quantity_Type='Carbon_stock_change_per_area',Zero_Policy='Source_NO',Required=True,Area_Table='Table4.A',Area_Row='Forest',Area_Column='Area',Area_Unit='kha')],
      'LULUCF_CO2_Supplements':[],
      'LULUCF_GWP':[dict(Gas='CH4',GWP100=28),dict(Gas='N2O',GWP100=265)],
      'LULUCF_Gases':[dict(Target_ID='Forest_GHG',Gas=g,Table='Table4',Input_row='Forest',Input_column=g,Expected_Unit='kt '+g,Zero_Policy='Source_NO') for g in ['CH4','N2O']],
      'LULUCF_GHG_Targets':[dict(Target_ID='Forest_GHG',CO2_Target_ID='Forest_CO2',Inputs='',Reference_Table='Table10s1',Reference_Row='Forest',Reference_Column='',Reference_Unit='kt CO2 equivalents (kt)',Tolerance_Mt=1e-6),dict(Target_ID='LULUCF_GHG',CO2_Target_ID='LULUCF_CO2',Inputs='Forest_GHG',Reference_Table='Table10s1',Reference_Row='4. Land use, land-use change and forestry',Reference_Column='',Reference_Unit='kt CO2 equivalents (kt)',Tolerance_Mt=1e-6)]}
    return catalog,values,mapping,total

class ReconciliationTests(unittest.TestCase):
    def setUp(self):self.catalog,self.values,self.mapping,self.total=fixture()
    def go(self):
        with patch('reconciliation.read_mapping',return_value=self.mapping):return build('AUS',self.catalog,[2021],self.values,'mapping.xlsx',norm)
    def national(self):return next(r for r in self.go() if r['Level']=='National')
    def test_area_factor_carbon_sign_and_gwp_conversion(self):
        rows=self.go();n=next(r for r in rows if r['Level']=='National')
        self.assertAlmostEqual(n['Calculated_ktCO2e'],self.total);self.assertAlmostEqual(n['Difference_ktCO2e'],0);self.assertEqual(n['Status'],'Within tolerance')
        c=next(r for r in rows if r['Component']=='A1');self.assertEqual(c['Activity_Value'],5);self.assertEqual(c['Factor_Value'],2);self.assertAlmostEqual(c['Calculated_ktCO2e'],-110/3)
    def test_missing_area_blocks_total_not_partial_pass(self):
        self.values[1,2021]=None;n=self.national();self.assertIsNone(n['Calculated_ktCO2e']);self.assertIsNone(n['Difference_ktCO2e']);self.assertEqual(n['Status'],'Incomplete inputs');self.assertIn('A1',n['Missing_Inputs']);self.assertAlmostEqual(n['Available_Contribution_Sum'],54.5)
    def test_explicit_no_policy_and_zero_reference(self):
        for i in [0,2,3]:self.values[i,2021]='NO'
        for i in [4,5]:self.values[i,2021]=0
        n=self.national();self.assertEqual(n['Calculated_ktCO2e'],0);self.assertEqual(n['Status'],'Within tolerance');self.assertIsNone(n['Difference_pct']);self.assertIn('Reported NO',n['Zero_Assumptions'])
    def test_mixed_notation_is_not_silently_zero(self):
        self.values[0,2021]='IE,NA,NO';self.assertEqual(self.national()['Status'],'Incomplete inputs')
    def test_difference_is_not_filled_with_residual(self):
        self.values[5,2021]+=1;n=self.national();self.assertAlmostEqual(n['Difference_ktCO2e'],-1);self.assertAlmostEqual(n['Calculated_ktCO2e'],self.total);self.assertEqual(n['Status'],'Difference requires review')
    def test_missing_gas_mapping_blocks_ghg_comparison(self):
        self.mapping['LULUCF_Gases'].pop();n=self.national();self.assertEqual(n['Status'],'Incomplete inputs');self.assertIn('N2O',n['Missing_Inputs'])
    def test_overlapping_children_rejected(self):
        self.mapping['LULUCF_GHG_Targets'][1]['Inputs']='Forest_GHG,Forest_GHG'
        with self.assertRaisesRegex(ValueError,'Overlapping'):self.go()
    def test_unmapped_country_is_explicit(self):
        with patch('reconciliation.read_mapping',return_value=None):rows=build('XYZ',self.catalog,[2021],self.values,'missing.xlsx',norm)
        self.assertEqual(rows[0]['Status'],'Mapping unavailable');self.assertEqual(rows[0]['Reported_Table10s1'],self.total)
    def test_unavailable_reference_is_not_pass(self):
        self.values[5,2021]=None;self.assertEqual(self.national()['Status'],'Reference unavailable')

    def test_reported_category_bridge_is_separate_from_pool_completeness(self):
        self.catalog.append(dict(Sector='LULUCF',Table='Table4',Input_row='Forest',Input_column='Total GHG emissions/removals',**{'Unit ':'kt CO2e'}))
        self.values[len(self.catalog)-1,2021]=self.total
        self.values[1,2021]=None
        n=self.national();self.assertEqual(n['Category_Sum_Status'],'Within tolerance');self.assertEqual(n['Status'],'Incomplete inputs')
        self.assertAlmostEqual(n['Available_Sum_Difference_ktCO2e'],54.5-self.total)


class CO2OnlyHWPGasTests(unittest.TestCase):
    def test_required_false_gas_is_structural_zero_not_missing(self):
        catalog,values,mapping,total=fixture()
        for g in mapping['LULUCF_Gases']:g['Required']=False
        values[2,2021]=values[3,2021]=None
        with patch('reconciliation.read_mapping',return_value=mapping):rows=build('AUS',catalog,[2021],values,'mapping.xlsx',norm)
        gas=[r for r in rows if r['Component'] in ('Forest_GHG:CH4','Forest_GHG:N2O')]
        self.assertTrue(all(r['Calculated_ktCO2e']==0 and r['Status']=='Complete' for r in gas))
        n=next(r for r in rows if r['Level']=='National');self.assertAlmostEqual(n['Calculated_ktCO2e'],total-28-26.5)
