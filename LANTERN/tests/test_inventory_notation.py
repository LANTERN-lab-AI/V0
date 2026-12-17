import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import numpy as np
import pandas as pd
from model_core import Config,load_source,run_adapter,METHODS
from pool_drivers import _activity,_synthetic

class Runner:
    covariates=None
    def __init__(self):self.contexts=[]
    def predict(self,context,start,end):
        self.contexts.append(context.copy())
        return pd.DataFrame([dict(series_uid=u,Year=y,P25=1.,P50=2.,P75=3.,Point=2.)
                            for u in context.series_uid.unique() for y in range(start,end+1)])

class InventoryNotationTests(unittest.TestCase):
    def load(self,cap=2023,value='NO'):
        source=pd.DataFrame([{'ID':'pool','ISO3 code':'AUS','Sector':'LULUCF','Unit':'kt C',
            'Table':'Table4.A','Input_row':'4.A. Total forest land','Input_column':'Pool',
            2022:2.,2023:3.,2024:value}])
        setting=SimpleNamespace(Sheet='Data',Header_Row=5,History_Cap=cap)
        config=Config(Path('config.xlsx'),pd.DataFrame([{'ISO3':'AUS','Country':'Australia'}]),None,None,None)
        with patch('model_core.resolve_dataset',return_value=(Path('input.xlsx'),setting)),patch('model_core.pd.read_excel',return_value=source):
            return load_source(config,'V4')
    def run_model(self,raw,years,start=2025,pipeline='V4'):
        row=dict(ISO3='AUS',Country='Australia',Pipeline=pipeline,Sectors='LULUCF',Projection_Start=start,Projection_End=start+1,Min_Observations=2,GWP_Override='')
        row.update({m:m=='Last_observation_carried_forward' for m in METHODS})
        runner=Runner();result=run_adapter(raw,years,pd.DataFrame([row]),runner)
        return result,runner
    def test_capped_text_2024_does_not_crash_or_enter_context(self):
        with self.assertLogs('model_core',level='WARNING') as logs:raw,years=self.load()
        self.assertIn('2024',' '.join(logs.output));self.assertEqual(raw.iloc[0]['2024'],'NO')
        result,runner=self.run_model(raw,years)
        self.assertEqual(result['status'].iloc[0].Numeric_Observations,2)
        self.assertTrue(np.isnan(runner.contexts[0].iloc[-1].target))
        self.assertEqual(len(result['forecasts']),2)
    def test_capped_numeric_2024_cannot_leak_either(self):
        raw,years=self.load(value=999.)
        result,runner=self.run_model(raw,years)
        self.assertTrue(np.isnan(runner.contexts[0].iloc[-1].target))
        self.assertEqual(result['status'].iloc[0].Last_Observed_Year,2023)
    def test_include_2024_numeric_with_raised_cap(self):
        raw,years=self.load(cap=2024,value=4.)
        result,runner=self.run_model(raw,years)
        self.assertEqual(runner.contexts[0].iloc[-1].target,4.)
        self.assertEqual(result['status'].iloc[0].Numeric_Observations,3)
    def test_included_notation_preserved_but_not_zero_filled(self):
        for text in ['NO','NE','NA','IE','C','IE,NO','',None]:
            with self.subTest(text=text):
                raw,years=self.load(cap=2024,value=text);result,runner=self.run_model(raw,years)
                self.assertTrue(np.isnan(runner.contexts[0].iloc[-1].target))
                if text is not None:self.assertEqual(raw.iloc[0].Notation_By_Year[2024],text)
    def test_defensive_adapter_handles_unconverted_allowed_notation(self):
        raw,years=self.load(cap=2024,value=4.);raw['2024']=raw['2024'].astype(object);raw.loc[0,'2024']='NO'
        result,runner=self.run_model(raw,years)
        self.assertTrue(np.isnan(runner.contexts[0].iloc[-1].target))
    def test_projection_cutoff_still_excludes_later_numeric(self):
        raw,years=self.load(cap=2024,value=999.)
        result,runner=self.run_model(raw,years,start=2024)
        self.assertEqual(runner.contexts[0].timestamp.max().year,2023)
        self.assertEqual(result['status'].iloc[0].Ignored_Later_Observations,1)
    def test_extended_statistical_route_respects_cap(self):
        raw,years=self.load(value=999.)
        result,runner=self.run_model(raw,years,pipeline='Extended')
        self.assertEqual(result['forecasts'].Value.tolist(),[3.,3.]);self.assertEqual(runner.contexts,[])
    def test_synthetic_driver_does_not_use_copied_capped_text(self):
        raw,years=self.load()
        driver=_synthetic(raw.iloc[0],'Activity:AUS:test','kha','Activity', [2.,3.],years)
        result,runner=self.run_model(pd.DataFrame([driver]),years)
        self.assertTrue(np.isnan(runner.contexts[0].iloc[-1].target))
    def test_existing_activity_zero_policy_is_unchanged(self):
        raw,years=self.load(cap=2024);raw['Unit']='kha';raw['Input_column']='Total area'
        setting=dict(Activity_Table='Table4.A',Activity_Row='4.A. Total forest land',Activity_Column='Total area',Activity_Unit='kha')
        yes,_=_activity(raw,setting,years,'Source_NO');no,_=_activity(raw,setting,years,'Never')
        self.assertEqual(yes['2024'],0.);self.assertTrue(np.isnan(no['2024']))
        raw.at[0,'Notation_By_Year']={2024:'IE,NO'}
        mixed,_=_activity(raw,setting,years,'Source_NO');self.assertTrue(np.isnan(mixed['2024']))

if __name__=='__main__':unittest.main()
