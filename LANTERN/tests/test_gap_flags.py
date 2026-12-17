import unittest
import numpy as np
import pandas as pd
import gap_flags as gf
from output_writer import MAIN_LAYOUT, CSV_LAYOUT, frozen


def source_row(**kw):
    row = dict(ISO3='XXX', Table='Table4', Input_row='4. Total LULUCF', Input_column='Total GHG emissions/removals',
               Unit='kt CO2e', Aggregation_Factor=.001, Series_UID='V4:ROW_000010', Notation_By_Year={})
    row.update(kw)
    return row


class GapFlagTests(unittest.TestCase):
    def test_flag_thresholds_either_limit(self):
        t = gf.THRESHOLDS
        self.assertEqual(gf._flag(.05, 100., t)[1], 'OK')          # 0.05 % and 0.05 Mt
        self.assertEqual(gf._flag(.2, 100., t)[1], 'Review')       # above 0.1 Mt
        self.assertEqual(gf._flag(.02, 1., t)[1], 'Review')        # above 1 %
        self.assertEqual(gf._flag(2., 1000., t)[1], 'Alert')       # above 1 Mt
        self.assertEqual(gf._flag(np.nan, 1., t)[1], 'Not assessed')

    def test_national_fallback_uses_direct_projection_in_mt(self):
        raw = pd.DataFrame([source_row(**{'2023': 5000.})])
        ghg = pd.DataFrame([dict(ISO3='XXX', Target_ID='LULUCF_GHG', Year=2023, Data_Type='historical', Method='Historical',
                                 Value=np.nan, P25=np.nan, P50=np.nan, P75=np.nan, Coverage_Status='Unavailable: missing X',
                                 Gap_Treatment='Unavailable'),
                            dict(ISO3='XXX', Target_ID='LULUCF_GHG', Year=2025, Data_Type='forecast', Method='Chronos2',
                                 Value=np.nan, P25=np.nan, P50=np.nan, P75=np.nan, Coverage_Status='Unavailable: missing X',
                                 Gap_Treatment='Unavailable')])
        forecasts = pd.DataFrame([dict(Series_UID='V4:ROW_000010', Year=2025, Method='Chronos2', Value=6000.,
                                       P25=5000., P50=6000., P75=7000.)])
        tables = {'LULUCF_GHG_Totals': ghg}
        used = gf.national_fallback(tables, raw, forecasts)
        self.assertEqual(len(used), 2)
        self.assertEqual(ghg.Value.tolist(), [5., 6.])
        self.assertEqual(ghg.loc[1, ['P25', 'P75']].tolist(), [5., 7.])
        self.assertTrue(ghg.Coverage_Status.str.startswith('Fallback').all())
        self.assertEqual(set(ghg.Gap_Treatment), {'Fallback: direct national projection'})

    def test_classify_years(self):
        rec = pd.Series({'2020': 1., '2021': np.nan, '2022': np.nan, '2023': np.nan,
                         'Notation_By_Year': {2021: 'NE,NO', 2022: 'IE,NA'}})
        numeric, ne, zero, blank = gf._classify(rec, [2020, 2021, 2022, 2023], 'Source_notation_NE')
        self.assertEqual((numeric, ne, zero, blank), ([2020], [2021], [2022], [2023]))
        self.assertEqual(gf._years_text([1990, 1991, 1992, 1995]), '1990-1992, 1995')

    def test_main_workbook_layout_is_frozen(self):
        frame = pd.DataFrame(columns=['NE_Components', *MAIN_LAYOUT['Historical_and_all_forecast_reg'], 'Gap_Treatment'])
        self.assertEqual(list(frozen(frame, MAIN_LAYOUT['Historical_and_all_forecast_reg']).columns),
                         MAIN_LAYOUT['Historical_and_all_forecast_reg'])
        no_scenario = pd.DataFrame(columns=CSV_LAYOUT[2:] + ['Extra'])
        self.assertEqual(list(frozen(no_scenario, CSV_LAYOUT).columns), CSV_LAYOUT[2:])


if __name__ == '__main__':
    unittest.main()
