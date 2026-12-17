"""Pool-config generation: choices are explicit, reconciled and reproducible."""
import shutil
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook
import pool_config_builder as pcb

YEARS = [2020, 2021]
C = -44 / 12
NAMES = {'A': ('4.A. Forest land', '4.A. Total forest land'), 'B': ('4.B. Cropland', '4.B. Total cropland'),
         'C': ('4.C. Grassland', '4.C. Total grassland'), 'D': ('4.D. Wetlands', '4.D. Total wetlands'),
         'E': ('4.E. Settlements', '4.E.  Total settlements'), 'F': ('4.F. Other land', '4.F. Total other land')}


class Fixture:
    """A complete, internally consistent synthetic country (AR5, every pool = 1 kt C)."""

    def __init__(self, gwp=(28, 265)):
        self.catalog, self.values = [], {}
        self.gwp = gwp
        nat_co2 = nat_ghg = 0.
        for letter, (label, total) in NAMES.items():
            table = 'Table4.' + letter
            co2 = 0.
            for pool in pcb.POOLS[letter]:
                absolute, per_area, area = pool
                self.set(table, total, absolute, 'kt C', 1.)
                self.set(table, total, per_area, 't C/ha', .01)
                self.set(table, total, area, 'kha', 100.)
                co2 += C
            co2 = co2 if letter != 'F' else co2
            self.set('Table4', label, 'Net CO2 emissions/removals', 'kt CO2', co2)
            ghg = self.gases(label, co2)
            nat_co2 += co2
            nat_ghg += ghg
        self.set('Table4.Gs1', '4.G. TOTAL HWP', 'Net emissions/ removals', 'kt CO2', -5.)
        self.set('Table4', '4.G. Harvested wood products', 'Net CO2 emissions/removals', 'kt CO2', -5.)
        self.set('Table10s1', '4.G. Harvested wood products', '', 'kt CO2 equivalents (kt)', -5.)
        for gas in ['CH4', 'N2O']:
            self.set('Table4', '4.G. Harvested wood products', gas, 'kt ' + gas, None)
        self.set('Table4', '4.H. Other', 'Net CO2 emissions/removals', 'kt CO2', 'NO')
        for gas in ['CH4', 'N2O']:
            self.set('Table4', '4.H. Other', gas, 'kt ' + gas, 'NO')
        self.set('Table10s1', '4.H. Other', '', 'kt CO2 equivalents (kt)', 'NO')
        self.set('Table4', '4. Total LULUCF', 'Net CO2 emissions/removals', 'kt CO2', nat_co2 - 5.)
        self.set('Table10s1', '4. Land use, land-use change and forestry', '', 'kt CO2 equivalents (kt)', nat_ghg - 5.)

    def gases(self, label, co2):
        self.set('Table4', label, 'CH4', 'kt CH4', .1)
        self.set('Table4', label, 'N2O', 'kt N2O', .01)
        ghg = co2 + .1 * self.gwp[0] + .01 * self.gwp[1]
        self.set('Table10s1', label, '', 'kt CO2 equivalents (kt)', ghg)
        return ghg

    def index(self, table, row, column, unit):
        for i, r in enumerate(self.catalog):
            if (r['Table'], r['Input_row'], r['Input_column'], r['Unit ']) == (table, row, column, unit):
                return i
        self.catalog.append({'Sector': 'LULUCF', 'Table': table, 'Input_row': row, 'Input_column': column, 'Unit ': unit})
        return len(self.catalog) - 1

    def set(self, table, row, column, unit, value, years=YEARS):
        i = self.index(table, row, column, unit)
        for y in years:
            if value is None:
                self.values.pop((i, y), None)
            else:
                self.values[i, y] = value

    def get(self, table, row, column, unit, year=2020):
        return self.values.get((self.index(table, row, column, unit), year))

    def build(self, lantern_dir=None):
        return pcb.build('XXX', self.catalog, YEARS, self.values, lantern_dir or tempfile.mkdtemp())


def by(rows, sheet, **match):
    return [r for r in rows[sheet] if all(r.get(k) == v for k, v in match.items())]


class BuilderTests(unittest.TestCase):
    def test_standard_country_is_complete_and_reconciled(self):
        rows, report = Fixture().build()
        self.assertEqual(len(rows['LULUCF_Totals']), 9)
        self.assertEqual(len(rows['LULUCF_Components']), 5 + 4 * 5 + 2)
        self.assertEqual(len(rows['LULUCF_GHG_Targets']), 9)
        self.assertEqual(len(rows['LULUCF_Gases']), 16)
        self.assertEqual(rows['LULUCF_CO2_Supplements'], [])
        self.assertTrue(all(v == 'Historical reconciliation passed' for v in report['Status'].values()), report['Status'])
        self.assertTrue(all(r['Zero_Policy'] == 'Source_notation' for r in rows['LULUCF_Components']))
        e = by(rows, 'LULUCF_Components', Component_ID='E1')[0]
        self.assertEqual(e['Input_row'], '4.E.  Total settlements')   # exact source text kept
        hwp = by(rows, 'LULUCF_Gases', Target_ID='HWP_GHG')
        self.assertEqual({r['Required'] for r in hwp}, {False})       # no HWP gases reported

    def test_combined_notation_zero_ne_flagged_and_blank_blocks(self):
        f = Fixture()
        f.set('Table4.B', '4.B. Total cropland', pcb.ORGANIC[0], 'kt C', 'IE,NA,NO')
        f.set('Table4', '4.B. Cropland', 'Net CO2 emissions/removals', 'kt CO2', 3 * C)
        f.set('Table4.C', '4.C. Total grassland', pcb.ORGANIC[0], 'kt C', 'NE,NO')
        f.set('Table4.C', '4.C. Total grassland', pcb.ORGANIC[1], 't C/ha', 'NE,NO')
        f.set('Table4', '4.C. Grassland', 'Net CO2 emissions/removals', 'kt CO2', 3 * C)
        f.set('Table4.E', '4.E.  Total settlements', pcb.ORGANIC[0], 'kt C', None)   # blank
        f.set('Table4.E', '4.E.  Total settlements', pcb.ORGANIC[1], 't C/ha', None)
        rows, report = f.build()
        self.assertEqual(report['Status']['Cropland_CO2'], 'Historical reconciliation passed')
        self.assertEqual(by(rows, 'LULUCF_Components', Component_ID='B4')[0]['Zero_Policy'], 'Source_notation')
        self.assertEqual(report['Status']['Grassland_CO2'], 'Historical reconciliation passed; NE assumed zero: C4')
        c4 = by(rows, 'LULUCF_Components', Component_ID='C4')[0]
        self.assertEqual(c4['Zero_Policy'], 'Source_notation_NE')
        self.assertIn('NE (not estimated) in 2020-2021', c4['Note'])
        self.assertIn('NE assumed zero: C4', report['Status']['LULUCF_GHG'])
        self.assertTrue(report['Status']['Settlements_CO2'].startswith('Provisional: incomplete inputs in 2 of 2'))
        self.assertEqual({(g['Item'], g['NE_Years'], g['Blank_Years']) for g in report['Data_Gaps']},
                         {('C4', '2020-2021', ''), ('E4', '', '2020-2021')})

    def test_unreported_category_dropped_only_when_national_total_proves_it(self):
        f = Fixture()
        for col, unit in [('Net CO2 emissions/removals', 'kt CO2'), ('CH4', 'kt CH4'), ('N2O', 'kt N2O')]:
            f.set('Table4', '4.H. Other', col, unit, None)
        f.set('Table10s1', '4.H. Other', '', 'kt CO2 equivalents (kt)', None)
        totals = {l: f.get('Table10s1', l, '', 'kt CO2 equivalents (kt)') for l, _ in NAMES.values()}
        for label, value in totals.items():
            f.set('Table4', label, 'Total GHG emissions/removals', 'kt CO2e', value)
        f.set('Table4', '4.G. Harvested wood products', 'Total GHG emissions/removals', 'kt CO2e', -5.)
        national = f.get('Table10s1', '4. Land use, land-use change and forestry', '', 'kt CO2 equivalents (kt)')
        f.set('Table4', '4. Total LULUCF', 'Total GHG emissions/removals', 'kt CO2e', national)
        rows, report = f.build()
        self.assertNotIn('Other_CO2', [r['Target_ID'] for r in rows['LULUCF_Totals']])
        self.assertNotIn('Other_GHG', by(rows, 'LULUCF_GHG_Targets', Target_ID='LULUCF_GHG')[0]['Inputs'])
        self.assertEqual(report['Status']['LULUCF_GHG'], 'Historical reconciliation passed')
        f.set('Table4', '4. Total LULUCF', 'Total GHG emissions/removals', 'kt CO2e', national + 3.)
        rows, _ = f.build()
        self.assertIn('Other_CO2', [r['Target_ID'] for r in rows['LULUCF_Totals']])   # not proven: kept

    def test_per_area_product_used_only_when_absolute_is_unavailable(self):
        f = Fixture()
        f.set('Table4.A', '4.A. Total forest land', pcb.ORGANIC[0], 'kt C', 'NE')
        rows, report = f.build()
        a5 = by(rows, 'LULUCF_Components', Component_ID='A5')[0]
        self.assertEqual((a5['Quantity_Type'], a5['Expected_Unit'], a5['Area_Column']),
                         ('Carbon_stock_change_per_area', 't C/ha', 'Area of organic soil'))
        self.assertEqual(report['Status']['Forest_CO2'], 'Historical reconciliation passed')
        a1 = by(rows, 'LULUCF_Components', Component_ID='A1')[0]
        self.assertEqual(a1['Quantity_Type'], 'Carbon_stock_change')    # absolute kept elsewhere

    def test_supplement_added_only_when_it_closes_the_gap(self):
        f = Fixture()
        f.set('Table4(II)', '4(II).D. Wetlands', 'CO2', 'kt', 7.)
        f.set('Table4', '4.D. Wetlands', 'Net CO2 emissions/removals', 'kt CO2', 4 * C + 7.)
        f.set('Table4(II)', '4(II).A. Forest land', 'CO2', 'kt', 3.)   # would double count
        rows, report = f.build()
        sup = rows['LULUCF_CO2_Supplements']
        self.assertEqual([(s['Target_ID'], s['Component_ID'], s['Kind']) for s in sup],
                         [('Wetlands_CO2', 'S_ORG_1', 'Reported_CO2')])
        self.assertEqual(report['Status']['Wetlands_CO2'], 'Historical reconciliation passed')
        self.assertEqual(report['Status']['Forest_CO2'], 'Historical reconciliation passed')

    def test_burning_prefers_reported_mass_then_activity_times_factor(self):
        row = '4(IV).B.2.a. Controlled burning'
        f = Fixture()
        f.set('Table4(IV)', row, 'Values', '', 1000.)
        f.set('Table4(IV)', row, 'CO2', 't/activity data unit', 2.)
        f.set('Table4(IV)', row, 'CO2', 'kt', 2.)                         # reported mass agrees
        f.set('Table4', '4.B. Cropland', 'Net CO2 emissions/removals', 'kt CO2', 4 * C + 2.)
        rows, _ = f.build()
        self.assertEqual(rows['LULUCF_CO2_Supplements'][0]['Kind'], 'Reported_CO2')
        f.set('Table4(IV)', row, 'CO2', 'kt', 'IE')                       # only the product remains
        rows, report = f.build()
        s = rows['LULUCF_CO2_Supplements'][0]
        self.assertEqual((s['Kind'], s['Activity_Column'], s['Activity_Unit']), ('Activity_times_CO2_EF', 'Values', ''))
        self.assertEqual(report['Status']['Cropland_CO2'], 'Historical reconciliation passed')

    def test_unexplained_difference_is_provisional_not_forced(self):
        f = Fixture()
        f.set('Table4', '4.E. Settlements', 'Net CO2 emissions/removals', 'kt CO2', 4 * C + 1., years=[2021])
        rows, report = f.build()
        self.assertIn('difference in 1 of 2 years (max -1.000 kt in 2021)', report['Status']['Settlements_CO2'])
        self.assertEqual(rows['LULUCF_CO2_Supplements'], [])

    def test_gwp_detected_from_table10s1(self):
        _, report = Fixture(gwp=(25, 298)).build()
        rows, _ = Fixture(gwp=(25, 298)).build()
        self.assertEqual({(r['Gas'], r['GWP100'], r['GWP_Basis']) for r in rows['LULUCF_GWP']},
                         {('CH4', 25, 'AR4 GWP100'), ('N2O', 298, 'AR4 GWP100')})
        self.assertEqual(report['Status']['LULUCF_GHG'], 'Historical reconciliation passed')

    def test_lantern_exclusion_is_respected(self):
        lantern = Path(tempfile.mkdtemp())
        (lantern / 'lulucf_accounting_exclusions.csv').write_text(
            'ISO3,Target_ID,Component_ID,Policy,Reason\nXXX,Wetlands_CO2,D4,Reviewed,Included elsewhere\n')
        f = Fixture()
        f.set('Table4.D', '4.D. Total wetlands', pcb.ORGANIC[0], 'kt C', 'IE,NE')
        f.set('Table4', '4.D. Wetlands', 'Net CO2 emissions/removals', 'kt CO2', 3 * C)
        rows, report = f.build(lantern)
        self.assertEqual(report['Status']['Wetlands_CO2'], 'Historical reconciliation passed')
        self.assertIn('lulucf_accounting_exclusions.csv', by(rows, 'LULUCF_Components', Component_ID='D4')[0]['Note'])


class WorkbookTests(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp())
        self.path = self.dir / 'lulucf_pool_config.xlsx'
        book = Workbook()
        book.active.title = 'LULUCF_Totals'
        book.active.append(['ISO3', 'Target_ID', 'Label', 'Enabled', 'Total_Method', 'Output_Unit', 'Inputs',
                            'Reference_Table', 'Reference_Row', 'Reference_Column', 'Tolerance_Mt'])
        book.active.append(['AUS', 'Forest_CO2', 'Forest', True, 'Both', 'MtCO2/year', None, 'Table4',
                            '4.A. Forest land', 'Net CO2 emissions/removals', 1e-6])
        book.active.append(['XXX', 'Old_target', 'Old', True, 'Both', 'MtCO2/year', None, 'Table4', 'x', 'y', 1e-6])
        book.save(self.path)

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_replaces_only_this_country_backs_up_and_is_idempotent(self):
        f = Fixture()
        result = pcb.generate('XXX', f.catalog, YEARS, f.values, self.path, self.dir / 'report.xlsx',
                              legacy_path=None, lantern_dir=self.dir)
        self.assertTrue(Path(result['Pool_config_backup']).is_file())
        book = load_workbook(self.path)
        totals = list(book['LULUCF_Totals'].iter_rows(values_only=True))
        self.assertIn('Mapping_Status', totals[0])
        self.assertEqual([r[1] for r in totals[1:] if r[0] == 'AUS'], ['Forest_CO2'])
        self.assertNotIn('Old_target', [r[1] for r in totals[1:]])
        self.assertEqual(len([r for r in totals[1:] if r[0] == 'XXX']), 9)
        self.assertIn('LULUCF_CO2_Supplements', book.sheetnames)
        report = load_workbook(self.dir / 'report.xlsx')
        self.assertIn('Changes', report.sheetnames)
        again = pcb.generate('XXX', f.catalog, YEARS, f.values, self.path, None, legacy_path=None,
                             lantern_dir=self.dir, backup=False)
        self.assertEqual(again['Pool_config_changes'], 0)

    def test_stale_supplement_activity_rows_are_removed(self):
        csv_path = self.dir / 'lulucf_activity_config.csv'
        csv_path.write_text('ISO3,Component_ID,Activity_Table,Activity_Row,Activity_Column,Activity_Unit,Activity_Basis\n'
                            'XXX,A1,Table4.A,4.A. Total forest land,Total area,kha,Area\n'
                            'XXX,S_BURN_1,Table4(IV),4(IV).A.1.a. Controlled burning,Values,,Same-row activity\n'
                            'XXX,Z9,Table4.A,,Total area,kha,Gone\n'
                            'AUS,S_BURN_1,Table4(IV),x,Values,,Other country\n')
        f = Fixture()
        result = pcb.generate('XXX', f.catalog, YEARS, f.values, self.path, None, legacy_path=None, lantern_dir=self.dir)
        self.assertEqual(result['Activity_config_rows_removed'], ['S_BURN_1', 'Z9'])
        kept = [line.split(',')[:2] for line in csv_path.read_text().splitlines()[1:]]
        self.assertEqual(kept, [['XXX', 'A1'], ['AUS', 'S_BURN_1']])

    def test_dry_run_leaves_workbook_unchanged(self):
        before = self.path.read_bytes()
        f = Fixture()
        pcb.generate('XXX', f.catalog, YEARS, f.values, self.path, self.dir / 'r.xlsx', legacy_path=None,
                     dry_run=True, lantern_dir=self.dir)
        self.assertEqual(self.path.read_bytes(), before)

    def test_open_in_excel_is_refused(self):
        (self.dir / '~$lulucf_pool_config.xlsx').write_text('')
        f = Fixture()
        with self.assertRaisesRegex(RuntimeError, 'open in Excel'):
            pcb.generate('XXX', f.catalog, YEARS, f.values, self.path, None, legacy_path=None, lantern_dir=self.dir)


if __name__ == '__main__':
    unittest.main()
