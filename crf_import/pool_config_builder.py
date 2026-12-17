"""Generate the LANTERN pool/gas mapping (lulucf_pool_config.xlsx) for one country.

The mapping is built from the same extracted CRT selectors and values that
prepare_crf.py writes to the Data sheet. Nothing is fitted: every choice below
is an explicit selection of reported rows, and a choice is only made when it
reproduces the country's own reported totals.

What is generated for each country
    LULUCF_Totals        8 category CO2 targets (A-F, HWP, Other) + national CO2
    LULUCF_Components    Table4.A-F carbon pools, HWP and 4.H Other
    LULUCF_CO2_Supplements  extra reported CO2 (Table4(II) organic soils,
                         Table4(IV) burning) only where it closes a gap
    LULUCF_GHG_Targets   category GHG targets + national GHG
    LULUCF_Gases         CH4 and N2O per category from Table4
    LULUCF_GWP           CH4/N2O GWP100 detected from Table10s1

Data-driven decisions (all recorded in the report workbook)
    * A carbon pool uses its absolute annual stock change (kt C). If that row is
      not numeric but the per-area factor (t C/ha) and its area (kha) are, the
      area x factor product is offered as an alternative (the AUS forest
      organic-soil case).
    * For each land category, every combination of these alternatives and of
      the candidate supplements is reconciled against the reported Table4 net
      CO2 for every historical year. The combination with the fewest
      non-reconciling years wins; ties go to the smaller absolute difference
      and then to the simpler mapping (absolute rows, fewer supplements).
    * The GWP set (AR5, AR4, AR6, AR5 with feedback) is the one that best
      reproduces Table10s1 from Table4 CO2, CH4 and N2O.
    * HWP CH4/N2O are Required only when the source reports a number or a
      NO/NA/IE key (Zero_Policy Source_notation, see LANTERN/notation.py).
    * Mapping_Status says "Historical reconciliation passed" only when every
      year with a reported reference is within Tolerance_Mt; otherwise the
      target is written as Provisional with the largest difference.

Components excluded in LANTERN/lulucf_accounting_exclusions.csv (for example
the reviewed AUS wetlands D4 row) remain in the mapping but are left out of the
reconciliation here, exactly as LANTERN treats them.

Run standalone on an existing prepared Data_view workbook:
    python pool_config_builder.py --country CAN
    python pool_config_builder.py --all --dry-run
"""
from __future__ import annotations
import argparse
import csv
import datetime as dt
import itertools
import json
import logging
import math
import re
import shutil
import unicodedata
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from reconciliation import zero_notation

LOG = logging.getLogger('crf.pool_config')
ROOT = Path(__file__).resolve().parent
LANTERN_DIR = ROOT.parent / 'LANTERN'
POOL_CONFIG = LANTERN_DIR / 'lulucf_pool_config.xlsx'
LEGACY_CONFIG = ROOT / 'lulucf_pool_config_legacy.xlsx'
PREPARED_DIR = ROOT / 'prepared'

ZERO_POLICY = 'Source_notation'      # rows without NE: NO/NA/IE-only cells are zero (LANTERN/notation.py)
NE_POLICY = 'Source_notation_NE'     # rows with NE in any year: NE (not estimated) is also zero, and flagged
REFERENCE_POLICY = 'Source_notation' # reported totals: same rule as LANTERN's references
THRESHOLDS = {'Review_Pct': 1., 'Review_Mt': .1, 'Alert_Pct': 5., 'Alert_Mt': 1.}  # LANTERN Closure_Flag
TOLERANCE_MT = 1e-6              # LANTERN tolerance; 0.001 kt
TOLERANCE_KT = TOLERANCE_MT * 1000
KT_C_TO_KT_CO2 = -44 / 12        # stock gain is a removal (negative CO2)
MAX_COMBINATIONS = 4096

# Land categories: letter, target prefix, Table4 label, Table4(II)/(IV) labels.
CATEGORIES = [
    ('A', 'Forest', '4.A. Forest land'),
    ('B', 'Cropland', '4.B. Cropland'),
    ('C', 'Grassland', '4.C. Grassland'),
    ('D', 'Wetlands', '4.D. Wetlands'),
    ('E', 'Settlements', '4.E. Settlements'),
    ('F', 'Other_land', '4.F. Other land'),
]
EXTRA_TARGETS = [('HWP', '4.G. Harvested wood products'), ('Other', '4.H. Other')]

# Pool: absolute column (kt C), per-area column (t C/ha), matching area column (kha).
LIVING = ('Carbon stock change in living biomass - Net change',
          'Carbon stock change in living biomass per area - Net change', 'Total area')
DEAD_WOOD = ('Net carbon stock change in dead wood', 'Net carbon stock change in dead wood per area', 'Total area')
LITTER = ('Net carbon stock change in litter', 'Net carbon stock change in litter per area', 'Total area')
DOM = ('Net carbon stock change in dead organic matter',
       'Net carbon stock change in dead organic matter per area', 'Total area')
MINERAL = ('Net carbon stock change in soils - Mineral soils',
           'Net carbon stock change in soils per area - Mineral soils', 'Area of mineral soil')
ORGANIC = ('Net carbon stock change in soils - Organic soils',
           'Net carbon stock change in soils per area - Organic soils', 'Area of organic soil')
POOLS = {'A': [LIVING, DEAD_WOOD, LITTER, MINERAL, ORGANIC]}
POOLS.update({letter: [LIVING, DOM, MINERAL, ORGANIC] for letter in 'BCDEF'})

GWP_SETS = [  # name, CH4, N2O, source. AR5 first: it is the ETF/CRT convention.
    ('AR5 GWP100', 28, 265, 'https://www.ipcc.ch/report/ar5/wg1/ (Table 8.7, without climate-carbon feedback)'),
    ('AR4 GWP100', 25, 298, 'https://www.ipcc.ch/report/ar4/wg1/ (Table 2.14)'),
    ('AR6 GWP100', 27, 273, 'https://www.ipcc.ch/report/ar6/wg1/ (Table 7.15, non-fossil CH4)'),
    ('AR5 GWP100 with climate-carbon feedback', 34, 298, 'https://www.ipcc.ch/report/ar5/wg1/ (Table 8.7)'),
]

HEADERS = {
    'LULUCF_Totals': ['ISO3', 'Target_ID', 'Label', 'Enabled', 'Total_Method', 'Output_Unit', 'Inputs',
                      'Reference_Table', 'Reference_Row', 'Reference_Column', 'Tolerance_Mt', 'Mapping_Status'],
    'LULUCF_Components': ['ISO3', 'Target_ID', 'Component_ID', 'Component_Name', 'Table', 'Input_row',
                          'Input_column', 'Expected_Unit', 'Quantity_Type', 'Include', 'Required', 'Zero_Policy',
                          'Note', 'Area_Table', 'Area_Row', 'Area_Column', 'Area_Unit'],
    'LULUCF_GHG_Targets': ['ISO3', 'Target_ID', 'CO2_Target_ID', 'Label', 'Enabled', 'Inputs', 'Reference_Table',
                           'Reference_Row', 'Reference_Column', 'Reference_Unit', 'Tolerance_Mt', 'Mapping_Status',
                           'Review_Pct', 'Review_Mt', 'Alert_Pct', 'Alert_Mt'],
    'LULUCF_Gases': ['ISO3', 'Target_ID', 'Gas', 'Table', 'Input_row', 'Input_column', 'Expected_Unit',
                     'Required', 'Zero_Policy', 'Note'],
    'LULUCF_GWP': ['ISO3', 'Gas', 'GWP100', 'GWP_Basis', 'Source_URL', 'Note'],
    'LULUCF_CO2_Supplements': ['ISO3', 'Target_ID', 'Component_ID', 'Kind', 'Table', 'Input_row', 'Input_column',
                               'Expected_Unit', 'Zero_Policy', 'Activity_Table', 'Activity_Row', 'Activity_Column',
                               'Activity_Unit', 'Note'],
}
# Rows are compared by these keys in the change report. Supplements are keyed
# by their source selection, so renumbered IDs are not reported as changes.
KEYS = {'LULUCF_Totals': ['Target_ID'], 'LULUCF_Components': ['Component_ID'],
        'LULUCF_GHG_Targets': ['Target_ID'], 'LULUCF_Gases': ['Target_ID', 'Gas'], 'LULUCF_GWP': ['Gas'],
        'LULUCF_CO2_Supplements': ['Target_ID', 'Kind', 'Table', 'Input_row', 'Input_column', 'Expected_Unit']}
IGNORED_IN_DIFF = {'Note', 'Source_URL'}


# --------------------------------------------------------------------------
# Source access
# --------------------------------------------------------------------------
def norm(value):
    """Same normalisation as prepare_crf.norm (kept here so this module has no
    import-time dependency on the importer)."""
    if value is None:
        return ''
    text = unicodedata.normalize('NFKC', str(value)).replace('−', '-').replace('–', '-')
    text = re.sub(r'_x[0-9a-fA-F]{4}_', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    text = re.sub(r'\s*\(\d+(?:[,.]\s*\d+)*\)', '', text).strip()
    text = re.sub(r'\s*([-／/])\s*', r'\1', text)
    return text.casefold().rstrip('.').strip()


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


class Source:
    """Exact selector lookup over the extracted catalog and values."""

    def __init__(self, catalog, years, values):
        self.catalog, self.years, self.values = catalog, sorted(int(y) for y in years), values
        self.index = {}
        for i, r in enumerate(catalog):
            key = tuple(norm(r.get(k, '')) for k in ['Table', 'Input_row', 'Input_column', 'Unit '])
            self.index.setdefault(key, []).append(i)

    def find(self, table, row, column, unit):
        """Return the catalog record (exact original text) or None."""
        hits = self.index.get(tuple(norm(v) for v in [table, row, column, unit]), [])
        if len(hits) > 1:
            raise ValueError(f'Ambiguous source selector: {table} / {row} / {column} / {unit}')
        return self.catalog[hits[0]] if hits else None

    def raw(self, record, year):
        if record is None:
            return None
        hits = self.index[tuple(norm(record.get(k, '')) for k in ['Table', 'Input_row', 'Input_column', 'Unit '])]
        return self.values.get((hits[0], year))

    def number(self, record, year, policy=NE_POLICY):
        """Numeric value; zero notation keys under `policy` are 0; anything else None."""
        v = self.raw(record, year)
        if is_number(v):
            return float(v)
        if zero_notation(v, policy):
            return 0.
        return None

    def numeric_years(self, record):
        return [y for y in self.years if is_number(self.raw(record, y))]

    def rows(self, table):
        return [r for r in self.catalog if r['Table'] == table]

    def row_label(self, table, pattern):
        """Exact Input_row text in `table` whose normalised label matches pattern."""
        labels = sorted({r['Input_row'] for r in self.rows(table) if re.match(pattern, norm(r['Input_row']))})
        return labels


def load_prepared(path):
    """Read catalog/years/values from a prepared Data_view_<ISO>.xlsx Data sheet."""
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = book['Data']
        header = None
        catalog, values, countries = [], {}, set()
        for row in sheet.iter_rows(values_only=True):
            if header is None:
                if 'Input_row' in row and 'ISO3 code' in row:
                    header = {str(v).strip() if isinstance(v, str) else v: i for i, v in enumerate(row) if v is not None}
                    years = [v for v in row if isinstance(v, int) and 1850 <= v <= 2200]
                continue
            row = tuple(row) + (None,) * (len(header) + 64 - len(row))
            if row[header['Table']] in (None, ''):
                continue
            countries.add(row[header['ISO3 code']])
            record = {k: str(row[header[k.strip()]] or '').strip() if k != 'Unit ' else str(row[header['Unit']] or '').strip()
                      for k in ['Sector', 'Table', 'Input_row', 'Input_column', 'Unit ']}
            i = len(catalog)
            catalog.append(record)
            for y in years:
                v = row[header[y]]
                if v is not None:
                    values[i, y] = v
    finally:
        book.close()
    if len(countries) != 1:
        raise ValueError(f'{path}: expected one country, found {sorted(countries)}')
    return countries.pop(), catalog, years, values


def read_exclusions(lantern_dir, country):
    """Component IDs that LANTERN excludes from additive totals for this country."""
    path = Path(lantern_dir) / 'lulucf_accounting_exclusions.csv'
    if not path.is_file():
        return {}
    with path.open(encoding='utf-8-sig', newline='') as f:
        return {(r['Target_ID'], r['Component_ID']): r.get('Reason', '') for r in csv.DictReader(f)
                if r.get('ISO3', '').strip().upper() == country}


# --------------------------------------------------------------------------
# Candidate contributions (kt CO2 per year)
# --------------------------------------------------------------------------
class Option:
    """One way to account for a pool or supplement, with its yearly kt CO2."""

    def __init__(self, kind, row, series, complexity, label):
        self.kind, self.row, self.series, self.complexity, self.label = kind, row, series, complexity, label


def pool_options(src, letter, total_row, pool, component_id, target, years):
    absolute_col, per_area_col, area_col = pool
    table = 'Table4.' + letter
    absolute = src.find(table, total_row, absolute_col, 'kt C')
    per_area = src.find(table, total_row, per_area_col, 't C/ha')
    area = src.find(table, total_row, area_col, 'kha')
    options = []
    if absolute is not None:
        series = {y: (lambda v: None if v is None else v * KT_C_TO_KT_CO2)(src.number(absolute, y)) for y in years}
        options.append(Option('absolute', dict(
            Target_ID=target, Component_ID=component_id, Component_Name=absolute['Input_column'],
            Table=table, Input_row=total_row, Input_column=absolute['Input_column'], Expected_Unit='kt C',
            Quantity_Type='Carbon_stock_change',
            Note='Annual total stock change; positive stock gain becomes negative CO2.'), series, 0, 'absolute kt C'))
    if per_area is not None and area is not None:
        series = {}
        for y in years:
            a, f = src.number(area, y), src.number(per_area, y)
            series[y] = a * f * KT_C_TO_KT_CO2 if a is not None and f is not None else None
        # Offer the product only where it adds information the absolute row lacks.
        absolute_numeric = set(src.numeric_years(absolute)) if absolute is not None else set()
        useful = any(series[y] not in (None, 0.) and y not in absolute_numeric for y in years)
        if useful:
            options.append(Option('per_area', dict(
                Target_ID=target, Component_ID=component_id,
                Component_Name=f'{per_area_col.replace(" per area", "")}: area times stock change per hectare',
                Table=table, Input_row=total_row, Input_column=per_area['Input_column'], Expected_Unit='t C/ha',
                Quantity_Type='Carbon_stock_change_per_area',
                Note=(f'Explicit product: {area_col.lower()} (kha) x reported t C/ha = kt C. Chosen because the '
                      'absolute stock-change row is not numeric in every year and the product reconciles better.'),
                Area_Table=table, Area_Row=total_row, Area_Column=area['Input_column'], Area_Unit='kha'),
                series, 1, 'area x t C/ha'))
    return options


def supplement_candidates(src, letter, label, target, years):
    """Reported CO2 outside the stock-change tables, as alternative groups.

    Each candidate is a list of mutually exclusive Options (choose at most one).
    """
    groups = []
    name = label.split('. ', 1)[1]
    # Table4(II): CO2 from drained/rewetted organic and mineral soils.
    for row in src.row_label('Table4(II)', rf'^4\(ii\)\.{letter.lower()}\.\s*{re.escape(name.lower())}$'):
        rec = src.find('Table4(II)', row, 'CO2', 'kt')
        if rec is None or not any(src.number(rec, y) for y in years):
            continue
        series = {y: src.number(rec, y) for y in years}
        groups.append([Option('supplement', dict(
            Target_ID=target, Kind='Reported_CO2', Table='Table4(II)', Input_row=row, Input_column='CO2',
            Expected_Unit='kt', Activity_Table='', Activity_Row='', Activity_Column='', Activity_Unit='',
            Note='Table4(II) CO2 from drained/rewetted soils reported outside the stock-change table; '
                 'included because it closes the gap to reported net CO2.', _family='ORG'), series, 1,
            'Table4(II) reported CO2')])
    # Table4(IV): biomass burning CO2, controlled burning and wildfires.
    for row in src.row_label('Table4(IV)', rf'^4\(iv\)\.{letter.lower()}\.\d\.[a-z]\.\s*(controlled burning|wildfires)$'):
        options = []
        reported = src.find('Table4(IV)', row, 'CO2', 'kt')
        factor = src.find('Table4(IV)', row, 'CO2', 't/activity data unit')
        activity = src.find('Table4(IV)', row, 'Values', '')
        if reported is not None and any(src.number(reported, y) for y in years):
            options.append(Option('supplement', dict(
                Target_ID=target, Kind='Reported_CO2', Table='Table4(IV)', Input_row=row, Input_column='CO2',
                Expected_Unit='kt', Activity_Table='', Activity_Row='', Activity_Column='', Activity_Unit='',
                Note='Table4(IV) burning CO2 reported outside the stock-change table; included because it closes '
                     'the gap to reported net CO2.', _family='BURN'),
                {y: src.number(reported, y) for y in years}, 1, 'Table4(IV) reported CO2'))
        if factor is not None and activity is not None:
            series = {}
            for y in years:
                a, f = src.number(activity, y), src.number(factor, y)
                series[y] = a * f / 1000 if a is not None and f is not None else None   # t -> kt
            if any(series[y] for y in years):
                options.append(Option('supplement', dict(
                    Target_ID=target, Kind='Activity_times_CO2_EF', Table='Table4(IV)', Input_row=row,
                    Input_column='CO2', Expected_Unit='t/activity data unit', Activity_Table='Table4(IV)',
                    Activity_Row=row, Activity_Column=activity['Input_column'], Activity_Unit=activity['Unit '],
                    Note='Table4(IV) burning CO2 as reported activity x CO2 emission factor (same row); used '
                         'because it closes the gap to reported net CO2.', _family='BURN'),
                    series, 2, 'Table4(IV) activity x CO2 EF'))
        if options:
            groups.append(options)
    return groups


def score(parts, reference, years):
    """(failing years, incomplete years, sum |diff| kt) for a list of series."""
    failing = incomplete = 0
    total_abs = 0.
    worst = (0., None)
    for y in years:
        ref = reference.get(y)
        if ref is None:
            continue
        values = [p.get(y) for p in parts]
        if any(v is None for v in values):
            incomplete += 1
            continue
        diff = sum(values) - ref
        total_abs += abs(diff)
        if abs(diff) > TOLERANCE_KT:
            failing += 1
        if abs(diff) > abs(worst[0]):
            worst = (diff, y)
    return failing, incomplete, total_abs, worst


def choose(fixed, choices, reference, years):
    """Exhaustively pick one option per choice (None allowed for supplements).

    fixed: list of series always included. choices: list of (options, optional).
    Returns (selected options, score, evaluated candidate rows for the report).
    """
    spaces = [([None] if optional else []) + options for options, optional in choices]
    combos = 1
    for s in spaces:
        combos *= len(s)
    if combos > MAX_COMBINATIONS:
        raise ValueError(f'Too many mapping alternatives ({combos}); review the source selectors.')
    best, evaluated = None, []
    for combo in itertools.product(*spaces):
        picked = [o for o in combo if o is not None]
        failing, incomplete, total_abs, worst = score(fixed + [o.series for o in picked], reference, years)
        complexity = sum(o.complexity for o in picked)
        key = (failing + incomplete, round(total_abs, 6), complexity)
        evaluated.append((key, picked, failing, incomplete, total_abs, worst))
        if best is None or key < best[0]:
            best = (key, picked, failing, incomplete, total_abs, worst)
    evaluated.sort(key=lambda e: e[0])
    return best, evaluated


# --------------------------------------------------------------------------
# Build
# --------------------------------------------------------------------------
def status_text(failing, incomplete, worst, checked, prefix=''):
    if checked == 0:
        return f'Provisional: {prefix}no reported reference years to reconcile against'
    if failing == 0 and incomplete == 0:
        return 'Historical reconciliation passed'
    parts = []
    if failing:
        parts.append(f'{prefix}difference in {failing} of {checked} years (max {worst[0]:+.3f} kt in {worst[1]})')
    if incomplete:
        parts.append(f'{prefix}incomplete inputs in {incomplete} of {checked} years')
    return 'Provisional: ' + '; '.join(parts) + '; do not treat as reconciled'


def _years_text(years):
    years = sorted(years)
    out, start = [], None
    for i, y in enumerate(years):
        start = y if start is None else start
        if i + 1 == len(years) or years[i + 1] != y + 1:
            out.append(str(start) if start == y else f'{start}-{y}')
            start = None
    return ', '.join(out)


def _has_ne(v):
    return isinstance(v, str) and 'NE' in {t.strip().upper() for t in v.split(',')}


def unreported_categories(src, years, decisions):
    """HWP / 4.H categories with no cell at all in any year, dropped only when the
    reported national total equals the sum of the other categories every year."""
    out = set()
    labels = [l for _, _, l in CATEGORIES] + [l for _, l in EXTRA_TARGETS]
    national = src.find('Table4', '4. Total LULUCF', 'Total GHG emissions/removals', 'kt CO2e')
    for prefix, label in EXTRA_TARGETS:
        records = [src.find('Table4', label, c, u) for c, u in [('Net CO2 emissions/removals', 'kt CO2'),
                   ('CH4', 'kt CH4'), ('N2O', 'kt N2O'), ('Total GHG emissions/removals', 'kt CO2e')]]
        if prefix == 'HWP':
            records.append(src.find('Table4.Gs1', '4.G. TOTAL HWP', 'Net emissions/ removals', 'kt CO2'))
        # Not reported separately: no number anywhere; cells are blank or zero keys
        # (e.g. TUR 4.H reported as IE = included elsewhere).
        cells = [src.raw(r, y) for r in records if r is not None for y in years]
        if any(is_number(v) for v in cells) or any(v is not None and not zero_notation(v, NE_POLICY) for v in cells):
            continue
        # Only a category that would block the total: its CO2 source is blank in some
        # year (HWP: both Table4.Gs1 and Table4 4.G), or (not HWP) a gas cell is blank.
        co2 = [records[0]] + (records[4:] if prefix == 'HWP' else [])
        co2_blank = all(r is None or any(src.raw(r, y) is None for y in years) for r in co2)
        gas_blank = prefix != 'HWP' and any(r is None or src.raw(r, y) is None for r in records[1:3] for y in years)
        if not co2_blank and not gas_blank:
            continue
        others = [src.find('Table4', l, 'Total GHG emissions/removals', 'kt CO2e') for l in labels if l != label]
        checked, failed = 0, []
        for y in years:
            total = src.number(national, y) if national is not None else None
            parts = [src.number(r, y) if r is not None else None for r in others]
            if total is None or any(p is None for p in parts):
                continue
            checked += 1
            if abs(total - sum(parts)) > TOLERANCE_KT:
                failed.append(y)
        if checked and not failed:
            out.add(prefix)
            decisions.append(dict(Target_ID=prefix + '_CO2 / ' + prefix + '_GHG', Item=label,
                Decision='Category not reported: left out of the national sum',
                Reason=f'No number reported in any year (cells blank or {"/".join(sorted({str(v) for v in cells if v is not None})) or "empty"}); '
                       f'the reported national total equals the sum of the other categories in all {checked} checked years.'))
        else:
            decisions.append(dict(Target_ID=prefix + '_CO2 / ' + prefix + '_GHG', Item=label,
                Decision='Category not reported but kept (blocks the calculated total)',
                Reason=f'National closure not verified ({checked} years checked; differences in {_years_text(failed) or "none"}). '
                       'LANTERN falls back to the direct national projection.'))
    return out


def flag_not_estimated(src, years, rows, decisions):
    """Give rows with NE the Source_notation_NE policy; list NE/blank years; tag Mapping_Status."""
    gaps, ne_ids = [], {}
    for sheet, kind in [('LULUCF_Components', 'Carbon pool'), ('LULUCF_CO2_Supplements', 'Supplemental CO2'),
                        ('LULUCF_Gases', 'Gas')]:
        for r in rows[sheet]:
            if r.get('Required') is False or str(r.get('Note') or '').startswith('Excluded from the additive total'):
                continue
            recs = [src.find(r['Table'], r['Input_row'], r['Input_column'], r['Expected_Unit'])]
            if r.get('Area_Table'):
                recs.append(src.find(r['Area_Table'], r['Area_Row'], r['Area_Column'], r['Area_Unit']))
            if r.get('Activity_Table'):
                recs.append(src.find(r['Activity_Table'], r['Activity_Row'], r['Activity_Column'], r['Activity_Unit']))
            ne = sorted({y for rec in recs if rec is not None for y in years if _has_ne(src.raw(rec, y))})
            blank = sorted({y for rec in recs for y in years if rec is None or src.raw(rec, y) is None})
            item = r.get('Component_ID') or r['Gas']
            if ne:
                r['Zero_Policy'] = NE_POLICY
                r['Note'] = (f'NE (not estimated) in {_years_text(ne)}: assumed zero (Zero_Policy {NE_POLICY}); '
                             'flagged in LANTERN LULUCF_Data_Gaps. ' + str(r.get('Note') or ''))
                prefix = r['Target_ID'].rsplit('_', 1)[0]
                ne_ids.setdefault(prefix, []).append(item if kind != 'Gas' else f'{item}')
            if ne or blank:
                gaps.append(dict(Target_ID=r['Target_ID'], Item=item, Kind=kind, Table=r['Table'], Input_row=r['Input_row'],
                                 Input_column=r['Input_column'], NE_Years=_years_text(ne), Blank_Years=_years_text(blank),
                                 Treatment=('NE assumed zero' if ne else '') + ('; blank years are missing' if blank else '')))
    # Tag statuses so the assumption is visible next to the reconciliation result.
    for sheet, suffix in [('LULUCF_Totals', '_CO2'), ('LULUCF_GHG_Targets', '_GHG')]:
        for t in rows[sheet]:
            prefix = t['Target_ID'].rsplit('_', 1)[0]
            prefixes = [v.strip().rsplit('_', 1)[0] for v in str(t.get('Inputs') or '').split(',') if v.strip()] or [prefix]
            items = [i for p in prefixes for i in ne_ids.get(p, [])
                     if suffix == '_GHG' or i not in ('CH4', 'N2O')]
            if items:
                t['Mapping_Status'] += '; NE assumed zero: ' + ', '.join(dict.fromkeys(items))
    if ne_ids:
        decisions.append(dict(Target_ID='All', Item='NE', Decision=f'NE assumed zero ({NE_POLICY})',
                              Reason='; '.join(f'{p}: {", ".join(v)}' for p, v in ne_ids.items())))
    return gaps


def build(country, catalog, years, values, lantern_dir=LANTERN_DIR):
    """Return (rows by sheet, report dict) for one country. Never writes files."""
    country = country.upper()
    src = Source(catalog, years, values)
    years = src.years
    exclusions = read_exclusions(lantern_dir, country)
    rows = {name: [] for name in HEADERS}
    decisions, candidates, reconciliation = [], [], []
    co2_series, co2_status = {}, {}

    def reference(table, row, column, unit):
        rec = src.find(table, row, column, unit)
        return rec, {y: src.number(rec, y, REFERENCE_POLICY) for y in years} if rec is not None else {}

    unreported = unreported_categories(src, years, decisions)

    supplement_counter = {'ORG': 0, 'BURN': 0}
    # Land categories A-F --------------------------------------------------
    for letter, prefix, label in CATEGORIES:
        target = prefix + '_CO2'
        table = 'Table4.' + letter
        totals = src.row_label(table, rf'^4\.{letter.lower()}\.\s*total\b')
        if len(totals) != 1:
            raise ValueError(f'{country}/{table}: expected one total land row, found {totals}')
        total_row = totals[0]
        ref_rec, ref = reference('Table4', label, 'Net CO2 emissions/removals', 'kt CO2')
        if ref_rec is None:
            raise ValueError(f'{country}: Table4 {label} net CO2 selector missing from the extraction catalog.')
        pool_choices, fixed = [], []
        for n, pool in enumerate(POOLS[letter], 1):
            cid = f'{letter}{n}'
            options = pool_options(src, letter, total_row, pool, cid, target, years)
            if not options:
                raise ValueError(f'{country}/{table}: no selector for pool {pool[0]}')
            pool_choices.append((options, False))
        excluded_ids = {cid for (t, cid) in exclusions if t == target}
        groups = supplement_candidates(src, letter, label, target, years)
        # Excluded pools are written but not counted: replace their series by zero.
        search = []
        for options, optional in pool_choices:
            if options[0].row['Component_ID'] in excluded_ids:
                zero = Option(options[0].kind, options[0].row, {y: 0. for y in years}, 0, 'excluded in LANTERN')
                search.append(([zero], False))
            else:
                search.append((options, optional))
        search += [(g, True) for g in groups]
        best, evaluated = choose(fixed, search, ref, years)
        key, picked, failing, incomplete, total_abs, worst = best
        checked = sum(1 for y in years if ref.get(y) is not None)
        status = status_text(failing, incomplete, worst, checked)
        for rank, (k, pk, f, inc, ab, w) in enumerate(evaluated[:12], 1):
            candidates.append(dict(Target_ID=target, Rank=rank, Chosen=rank == 1,
                                   Mapping='; '.join(f"{o.row.get('Component_ID') or o.row['Table']+' '+o.row['Input_row']}"
                                                     f"={o.label}" for o in pk if o.kind != 'absolute') or 'absolute pools only',
                                   Failing_Years=f, Incomplete_Years=inc, Sum_Abs_Difference_kt=ab,
                                   Max_Difference_kt=w[0], Max_Difference_Year=w[1]))
        # Emit components in pool order (with the original option where excluded).
        chosen_by_id = {o.row['Component_ID']: o for o in picked if o.kind in ('absolute', 'per_area')}
        for options, _ in pool_choices:
            cid = options[0].row['Component_ID']
            option = chosen_by_id.get(cid, options[0])
            row = {k: v for k, v in option.row.items() if not k.startswith('_')}
            empty = not any(src.number(src.find(row['Table'], row['Input_row'], row['Input_column'],
                                                row['Expected_Unit']), y) is not None for y in years)
            if (target, cid) in exclusions:
                row['Note'] = 'Excluded from the additive total in lulucf_accounting_exclusions.csv: ' + exclusions[target, cid]
            elif empty:
                row['Note'] = 'Blank in every year (no number or notation key); blocks the total until reported.'
            rows['LULUCF_Components'].append(dict(ISO3=country, Include=True, Required=True, Zero_Policy=ZERO_POLICY,
                                                  **row))
            if option.kind == 'per_area':
                decisions.append(dict(Target_ID=target, Item=cid, Decision='Area x per-hectare factor',
                                      Reason='Absolute stock-change row is not numeric in all years; product reconciles better.'))
        for o in picked:
            if o.kind != 'supplement':
                continue
            family = o.row['_family']
            supplement_counter[family] += 1
            sid = f'S_{family}_{supplement_counter[family]}'
            rows['LULUCF_CO2_Supplements'].append(dict(ISO3=country, Component_ID=sid, Zero_Policy=ZERO_POLICY,
                                                       **{k: v for k, v in o.row.items() if not k.startswith('_')}))
            decisions.append(dict(Target_ID=target, Item=sid, Decision=f'Add {o.label}: {o.row["Input_row"]}',
                                  Reason='Closes the difference to reported Table4 net CO2.'))
        if groups and not any(o.kind == 'supplement' for o in picked):
            decisions.append(dict(Target_ID=target, Item='Supplements',
                                  Decision='None added',
                                  Reason=f'{len(groups)} candidate row(s) tested; none improved reconciliation.'))
        series = {y: (None if any(o.series.get(y) is None for o in picked) else sum(o.series[y] for o in picked))
                  for y in years}
        co2_series[target], co2_status[target] = series, status
        rows['LULUCF_Totals'].append(dict(ISO3=country, Target_ID=target, Label=prefix, Reference_Table='Table4',
                                          Reference_Row=label, Reference_Column='Net CO2 emissions/removals',
                                          Mapping_Status=status))
        reconciliation += reconciliation_rows(target, 'CO2', series, ref, years)

    # HWP ---------------------------------------------------------------------
    target = 'HWP_CO2'
    if 'HWP' not in unreported:
        ref_rec, ref = reference('Table4', '4.G. Harvested wood products', 'Net CO2 emissions/removals', 'kt CO2')
        gs1 = src.find('Table4.Gs1', '4.G. TOTAL HWP', 'Net emissions/ removals', 'kt CO2')
        options = []
        if gs1 is not None:
            options.append(Option('direct', dict(Target_ID=target, Component_ID='HWP', Component_Name='HWP',
                Table='Table4.Gs1', Input_row=gs1['Input_row'], Input_column=gs1['Input_column'], Expected_Unit='kt CO2',
                Quantity_Type='CO2_emissions', Note='Direct HWP CO2 contribution; pool stocks are not reconstructed.'),
                {y: src.number(gs1, y) for y in years}, 0, 'Table4.Gs1 total HWP'))
        if ref_rec is not None:
            options.append(Option('direct', dict(Target_ID=target, Component_ID='HWP', Component_Name='HWP',
                Table='Table4', Input_row=ref_rec['Input_row'], Input_column=ref_rec['Input_column'], Expected_Unit='kt CO2',
                Quantity_Type='CO2_emissions',
                Note='Direct HWP CO2 from Table4 4.G because Table4.Gs1 does not reproduce it.'),
                dict(ref), 1, 'Table4 4.G net CO2'))
        if not options:
            raise ValueError(f'{country}: no HWP selector available.')
        best, _ = choose([], [(options, False)], ref, years)
        hwp = best[1][0]
        rows['LULUCF_Components'].append(dict(ISO3=country, Include=True, Required=True, Zero_Policy=ZERO_POLICY, **hwp.row))
        if hwp.complexity:
            decisions.append(dict(Target_ID=target, Item='HWP', Decision='Use Table4 4.G net CO2',
                                  Reason='Table4.Gs1 total HWP is missing or does not reconcile.'))
        co2_series[target] = hwp.series
        co2_status[target] = status_text(best[2], best[3], best[5], sum(1 for y in years if ref.get(y) is not None))
        rows['LULUCF_Totals'].append(dict(ISO3=country, Target_ID=target, Label='HWP', Reference_Table='Table4',
                                          Reference_Row='4.G. Harvested wood products',
                                          Reference_Column='Net CO2 emissions/removals', Mapping_Status=co2_status[target]))
        reconciliation += reconciliation_rows(target, 'CO2', hwp.series, ref, years)

    # Other (4.H) -------------------------------------------------------------
    target = 'Other_CO2'
    if 'Other' not in unreported:
        ref_rec, ref = reference('Table4', '4.H. Other', 'Net CO2 emissions/removals', 'kt CO2')
        if ref_rec is None:
            raise ValueError(f'{country}: Table4 4.H Other net CO2 selector missing.')
        rows['LULUCF_Components'].append(dict(ISO3=country, Target_ID=target, Component_ID='Other_CO2',
            Component_Name='Other_CO2', Table='Table4', Input_row=ref_rec['Input_row'], Input_column=ref_rec['Input_column'],
            Expected_Unit='kt CO2', Quantity_Type='CO2_emissions', Include=True, Required=True, Zero_Policy=ZERO_POLICY,
            Note='Use numeric history/forecasts; NO/NA/IE-only cells map to zero.'))
        co2_series[target] = {y: src.number(ref_rec, y) for y in years}   # NE counts as zero here if present
        co2_status[target] = status_text(0, sum(1 for y in years if co2_series[target][y] is None and src.raw(ref_rec, y) is not None), (0, None),
                                         sum(1 for y in years if src.raw(ref_rec, y) is not None))
        rows['LULUCF_Totals'].append(dict(ISO3=country, Target_ID=target, Label='Other_CO2', Reference_Table='Table4',
                                          Reference_Row='4.H. Other', Reference_Column='Net CO2 emissions/removals',
                                          Mapping_Status=co2_status[target]))

    # National CO2 ------------------------------------------------------------
    children = [p + '_CO2' for _, p, _ in CATEGORIES] + [p + '_CO2' for p, _ in EXTRA_TARGETS if p not in unreported]
    _, ref = reference('Table4', '4. Total LULUCF', 'Net CO2 emissions/removals', 'kt CO2')
    national = {y: (None if any(co2_series[c].get(y) is None for c in children) else sum(co2_series[c][y] for c in children))
                for y in years}
    failing, incomplete, _, worst = score([national], ref, years)
    status = status_text(failing, incomplete, worst, sum(1 for y in years if ref.get(y) is not None))
    rows['LULUCF_Totals'].append(dict(ISO3=country, Target_ID='LULUCF_CO2', Label='National LULUCF CO2',
                                      Inputs=','.join(children), Reference_Table='Table4', Reference_Row='4. Total LULUCF',
                                      Reference_Column='Net CO2 emissions/removals', Mapping_Status=status))
    reconciliation += reconciliation_rows('LULUCF_CO2', 'CO2', national, ref, years)
    for r in rows['LULUCF_Totals']:
        r.update(Enabled=True, Total_Method='Both', Output_Unit='MtCO2/year', Tolerance_Mt=TOLERANCE_MT)
        r.setdefault('Inputs', '')

    # Gases and GWP -----------------------------------------------------------
    gwp, gwp_report = detect_gwp(src, years)
    decisions.append(dict(Target_ID='LULUCF_GWP', Item=gwp[0], Decision=f'CH4={gwp[1]}, N2O={gwp[2]}',
                          Reason=gwp_report))
    for gas, value in [('CH4', gwp[1]), ('N2O', gwp[2])]:
        rows['LULUCF_GWP'].append(dict(ISO3=country, Gas=gas, GWP100=value, GWP_Basis=gwp[0], Source_URL=gwp[3],
                                       Note='Generated: ' + gwp_report))
    ghg_children = []
    ghg_series = {}
    labels = [(p, l) for _, p, l in CATEGORIES] + [(p, l) for p, l in EXTRA_TARGETS if p not in unreported]
    for prefix, label in labels:
        target = prefix + '_GHG'
        co2_target = prefix + '_CO2'
        ghg_children.append(target)
        gas_records = {gas: src.find('Table4', label, gas, 'kt ' + gas) for gas in ['CH4', 'N2O']}
        required = True
        if prefix == 'HWP':
            reported = [src.raw(r, y) for r in gas_records.values() if r is not None for y in years]
            required = any(is_number(v) or zero_notation(v, NE_POLICY) for v in reported)
            if not required:
                decisions.append(dict(Target_ID=target, Item='CH4/N2O', Decision='Required=FALSE (CO2-only HWP)',
                                      Reason='No numeric or NO HWP CH4/N2O value is reported.'))
        for gas, rec in gas_records.items():
            rows['LULUCF_Gases'].append(dict(ISO3=country, Target_ID=target, Gas=gas, Table='Table4', Input_row=label,
                Input_column=gas, Expected_Unit='kt ' + gas, Required=required, Zero_Policy=ZERO_POLICY,
                Note='Category total only; cells made up only of NO/NA/IE are zero. Missing/NE values block total.'))
        series = {}
        for y in years:
            co2 = co2_series[co2_target].get(y)
            parts = [co2]
            if required:
                parts += [src.number(gas_records[g], y) * f if src.number(gas_records[g], y) is not None else None
                          for g, f in [('CH4', gwp[1]), ('N2O', gwp[2])]]
            series[y] = None if any(p is None for p in parts) else sum(parts)
        ghg_series[target] = series
        _, ref = reference('Table10s1', label, '', 'kt CO2 equivalents (kt)')
        failing, incomplete, _, worst = score([series], ref, years)
        status = status_text(failing, incomplete, worst, sum(1 for y in years if ref.get(y) is not None))
        rows['LULUCF_GHG_Targets'].append(dict(ISO3=country, Target_ID=target, CO2_Target_ID=co2_target,
            Label=f'{"Other_CO2" if prefix == "Other" else prefix} GHG', Reference_Table='Table10s1', Reference_Row=label, Mapping_Status=status))
        reconciliation += reconciliation_rows(target, 'GHG', series, ref, years)
    national = {y: (None if any(ghg_series[c].get(y) is None for c in ghg_children) else sum(ghg_series[c][y] for c in ghg_children))
                for y in years}
    _, ref = reference('Table10s1', '4. Land use, land-use change and forestry', '', 'kt CO2 equivalents (kt)')
    failing, incomplete, _, worst = score([national], ref, years)
    rows['LULUCF_GHG_Targets'].append(dict(ISO3=country, Target_ID='LULUCF_GHG', CO2_Target_ID='LULUCF_CO2',
        Label='National LULUCF (CO2 + CH4 + N2O)', Inputs=','.join(ghg_children), Reference_Table='Table10s1',
        Reference_Row='4. Land use, land-use change and forestry',
        Mapping_Status=status_text(failing, incomplete, worst, sum(1 for y in years if ref.get(y) is not None))))
    reconciliation += reconciliation_rows('LULUCF_GHG', 'GHG', national, ref, years)
    for r in rows['LULUCF_GHG_Targets']:
        r.update(Enabled=True, Reference_Column='', Reference_Unit='kt CO2 equivalents (kt)', Tolerance_Mt=TOLERANCE_MT,
                 **THRESHOLDS)
        r.setdefault('Inputs', '')
    gaps = flag_not_estimated(src, years, rows, decisions)

    report = dict(Country=country, Years=years, Decisions=decisions, Candidates=candidates,
                  Reconciliation=reconciliation, Data_Gaps=gaps, Unreported=sorted(unreported),
                  Status={r['Target_ID']: r['Mapping_Status'] for r in rows['LULUCF_Totals'] + rows['LULUCF_GHG_Targets']},
                  Exclusions=[f'{t}/{c}' for t, c in exclusions])
    return rows, report


def reconciliation_rows(target, basis, series, reference, years):
    out = []
    for y in years:
        calc, ref = series.get(y), reference.get(y)
        diff = calc - ref if calc is not None and ref is not None else None
        out.append(dict(Target_ID=target, Basis=basis, Year=y, Calculated_kt=calc, Reported_kt=ref, Difference_kt=diff,
                        Status='Reference unavailable' if ref is None else 'Incomplete inputs' if calc is None else
                        'Within tolerance' if abs(diff) <= TOLERANCE_KT else 'Difference requires review'))
    return out


def detect_gwp(src, years):
    """Pick the GWP100 set that best reproduces Table10s1 from Table4 gases."""
    observations = []
    for _, _, label in CATEGORIES + [(None, None, l) for _, l in EXTRA_TARGETS]:
        co2 = src.find('Table4', label, 'Net CO2 emissions/removals', 'kt CO2')
        ch4 = src.find('Table4', label, 'CH4', 'kt CH4')
        n2o = src.find('Table4', label, 'N2O', 'kt N2O')
        ref = src.find('Table10s1', label, '', 'kt CO2 equivalents (kt)')
        for y in years:
            values = [src.number(r, y) if r is not None else None for r in [co2, ch4, n2o, ref]]
            if all(v is not None for v in values) and (values[1] or values[2]):
                observations.append(values)
    if not observations:
        name, ch4, n2o, url = GWP_SETS[0]
        return GWP_SETS[0], 'No CH4/N2O to test against Table10s1; defaulted to AR5 (CRT convention).'
    results = []
    for gwp in GWP_SETS:
        errors = [abs(c + m * gwp[1] + n * gwp[2] - r) for c, m, n, r in observations]
        results.append((max(errors), sum(errors), gwp))
    results.sort(key=lambda r: (r[0], r[1]))
    worst, _, gwp = results[0]
    runner = results[1][0] if len(results) > 1 else float('nan')
    return gwp, (f'{gwp[0]} reproduces Table10s1 from Table4 CO2/CH4/N2O in {len(observations)} category-years '
                 f'(max difference {worst:.4g} kt; next best set {runner:.4g} kt).')


# --------------------------------------------------------------------------
# Workbook update and change report
# --------------------------------------------------------------------------
def read_country_rows(path, country):
    """Existing rows for one country, by sheet, as dictionaries."""
    path = Path(path)
    out = {name: [] for name in HEADERS}
    if not path.is_file():
        return out
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        for name in HEADERS:
            if name not in book.sheetnames:
                continue
            it = book[name].iter_rows(values_only=True)
            header = [str(h).strip() if h is not None else None for h in next(it, [])]
            for row in it:
                record = {h: v for h, v in zip(header, row) if h}
                if str(record.get('ISO3') or '').strip().upper() == country:
                    out[name].append(record)
    finally:
        book.close()
    return out


def _cell(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str):
        text = value.strip()
        return {'TRUE': True, 'FALSE': False}.get(text.upper(), text)
    return value


def compare(old, new):
    """Field-level differences between two {sheet: [rows]} mappings."""
    changes = []
    for name, keys in KEYS.items():
        def index(rows):
            return {tuple(str(_cell(r.get(k))) for k in keys): r for r in rows}
        before, after = index(old.get(name, [])), index(new.get(name, []))
        for key in sorted(set(before) | set(after)):
            label = ' / '.join(key)
            if key not in before:
                changes.append(dict(Sheet=name, Key=label, Change='Added', Field='', Old='', New=''))
            elif key not in after:
                changes.append(dict(Sheet=name, Key=label, Change='Removed', Field='', Old='', New=''))
            else:
                for field in HEADERS[name]:
                    if field in IGNORED_IN_DIFF or field in keys or field == 'ISO3':
                        continue
                    a, b = _cell(before[key].get(field)), _cell(after[key].get(field))
                    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
                        same = math.isclose(a, b, rel_tol=1e-12, abs_tol=0)
                    else:
                        same = a == b
                    if not same:
                        changes.append(dict(Sheet=name, Key=label, Change='Modified', Field=field, Old=a, New=b))
    return changes


def write_workbook(path, country, rows, backup_dir=None, make_backup=True):
    """Replace one country's rows in every mapping sheet; other countries untouched."""
    path = Path(path)
    lock = path.with_name('~$' + path.name)
    if lock.exists():
        raise RuntimeError(f'{path.name} appears to be open in Excel ({lock.name} exists). Close it and rerun.')
    backup = None
    if path.is_file():
        if make_backup:
            backup_dir = Path(backup_dir or path.parent / 'config_backups')
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup = backup_dir / f'{path.stem}_{dt.datetime.now():%Y%m%d-%H%M%S}{path.suffix}'
            shutil.copy2(path, backup)
        book = load_workbook(path)
    else:
        book = Workbook()
        book.remove(book.active)
    for name, header in HEADERS.items():
        if name not in book.sheetnames:
            sheet = book.create_sheet(name)
            sheet.append(header)
            for i, h in enumerate(header, 1):
                c = sheet.cell(1, i)
                c.font = Font(bold=True, color='FFFFFF')
                c.fill = PatternFill('solid', fgColor='243D55')
                sheet.column_dimensions[get_column_letter(i)].width = 22
        sheet = book[name]
        current = [str(c.value).strip() if c.value is not None else None for c in sheet[1]]
        for h in header:  # add new columns (e.g. Mapping_Status) without moving old ones
            if h not in current:
                sheet.cell(1, len(current) + 1, h)
                current.append(h)
        position = {h: i for i, h in enumerate(current) if h}
        kept = [list(r) for r in sheet.iter_rows(min_row=2, values_only=True)
                if any(v is not None for v in r) and str(r[position['ISO3']] or '').strip().upper() != country]
        if sheet.max_row > 1:
            sheet.delete_rows(2, sheet.max_row - 1)
        for r in kept:
            sheet.append(r + [None] * (len(current) - len(r)))
        for record in rows[name]:
            values = [None] * len(current)
            for k, v in record.items():
                if k in position:
                    values[position[k]] = None if v == '' else v
            sheet.append(values)
    book.save(path)
    return backup


def write_report(path, country, rows, report, changes, baseline):
    book = Workbook()
    summary = book.active
    summary.title = 'Summary'
    summary.append(['Country', country])
    summary.append(['Generated', dt.datetime.now().isoformat(timespec='seconds')])
    summary.append(['Compared with', baseline])
    summary.append(['Changed fields', sum(1 for c in changes if c['Change'] == 'Modified')])
    summary.append(['Added rows', sum(1 for c in changes if c['Change'] == 'Added')])
    summary.append(['Removed rows', sum(1 for c in changes if c['Change'] == 'Removed')])
    summary.append([])
    summary.append(['Target', 'Mapping_Status'])
    for k, v in report['Status'].items():
        summary.append([k, v])
    summary.column_dimensions['A'].width = 22
    summary.column_dimensions['B'].width = 110
    tables = [('Decisions', report['Decisions']), ('Data_Gaps', report.get('Data_Gaps', [])), ('Changes', changes),
              ('Candidates', report['Candidates']),
              ('Reconciliation', report['Reconciliation'])]
    tables += [(name.replace('LULUCF_', 'Map_'), rows[name]) for name in HEADERS]
    for name, records in tables:
        sheet = book.create_sheet(name[:31])
        header = list(HEADERS.get('LULUCF_' + name[4:], [])) if name.startswith('Map_') else \
            list(dict.fromkeys(k for r in records for k in r))
        if not header:
            header = ['(none)']
        sheet.append(header)
        for c in sheet[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='243D55')
        for r in records:
            sheet.append([r.get(h) for h in header])
        for i in range(1, len(header) + 1):
            sheet.column_dimensions[get_column_letter(i)].width = 24
        sheet.freeze_panes = 'A2'
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
    return path


def clean_activity_config(path, country, rows, make_backup=True):
    """Drop this country's rows in lulucf_activity_config.csv that no longer fit the mapping.

    The CSV overrides LANTERN's default activity selector per (ISO3, Component_ID).
    Supplement IDs (S_ORG_n, S_BURN_n) are renumbered on every generation and their
    activity follows from the mapping itself (same-row activity for burning x EF,
    category area otherwise), so stale supplement rows are removed, as are rows for
    components that no longer exist. Pool rows (A1, B2, ...) are kept unchanged.
    Returns the removed rows.
    """
    path = Path(path)
    if not path.is_file():
        return []
    with path.open(encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        fields, records = reader.fieldnames, list(reader)
    current = {r['Component_ID'] for r in rows['LULUCF_Components']}
    keep, removed = [], []
    for r in records:
        mine = r.get('ISO3', '').strip().upper() == country
        cid = r.get('Component_ID', '').strip()
        if mine and (cid.startswith('S_') or cid not in current):
            removed.append(r)
        else:
            keep.append(r)
    if removed:
        if make_backup:
            backup_dir = path.parent / 'config_backups'
            backup_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(path, backup_dir / f'{path.stem}_{dt.datetime.now():%Y%m%d-%H%M%S}{path.suffix}')
        with path.open('w', encoding='utf-8', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=fields)
            writer.writeheader()
            writer.writerows(keep)
    return removed


def generate(country, catalog, years, values, config_path=POOL_CONFIG, report_path=None,
             legacy_path=LEGACY_CONFIG, dry_run=False, lantern_dir=None, backup=True):
    """Build, compare, report and (unless dry_run) write one country's mapping."""
    country = country.upper()
    config_path = Path(config_path)
    rows, report = build(country, catalog, years, values, lantern_dir or config_path.parent)
    old = read_country_rows(config_path, country)
    baseline = str(config_path)
    if not any(old.values()) and legacy_path and Path(legacy_path).is_file():
        old = read_country_rows(legacy_path, country)
        baseline = str(legacy_path) if any(old.values()) else 'none (new country)'
    elif not any(old.values()):
        baseline = 'none (new country)'
    changes = compare(old, rows)
    activity_path = config_path.parent / 'lulucf_activity_config.csv'
    if dry_run:
        backup, removed = None, []
    else:
        backup = write_workbook(config_path, country, rows, make_backup=backup)
        removed = clean_activity_config(activity_path, country, rows)
    for r in removed:
        report['Decisions'].append(dict(Target_ID='lulucf_activity_config.csv', Item=r['Component_ID'],
            Decision='Removed stale activity selector',
            Reason=f"{r['Activity_Table']} / {r['Activity_Row']} / {r['Activity_Column']} no longer matches the "
                   'generated mapping; LANTERN now uses its default selector for this component.'))
        LOG.warning('%s: removed stale %s row %s from %s', country, 'activity selector', r['Component_ID'], activity_path.name)
    if report_path:
        write_report(report_path, country, rows, report, changes, baseline)
    provisional = [k for k, v in report['Status'].items() if not v.startswith('Historical reconciliation passed')]
    result = dict(Pool_config=str(config_path.resolve()), Pool_config_written=not dry_run,
                  Pool_config_backup=str(backup) if backup else None,
                  Pool_config_report=str(Path(report_path).resolve()) if report_path else None,
                  Pool_config_compared_with=baseline, Pool_config_changes=len(changes),
                  Activity_config_rows_removed=[r['Component_ID'] for r in removed],
                  Pool_config_provisional_targets=provisional)
    for k in provisional:
        LOG.warning('%s/%s: %s', country, k, report['Status'][k])
    LOG.info('%s pool config: %s; %d change(s) vs %s; report %s', country,
             'dry run, not written' if dry_run else f'written to {config_path}', len(changes), baseline, report_path)
    return result


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('--country', help='ISO3 code; reads prepared/Data_view_<ISO3>.xlsx')
    p.add_argument('--all', action='store_true', help='Process every prepared/Data_view_*.xlsx')
    p.add_argument('--prepared-dir', type=Path, default=PREPARED_DIR)
    p.add_argument('--config', type=Path, default=POOL_CONFIG, help='LANTERN pool config workbook to update')
    p.add_argument('--legacy', type=Path, default=LEGACY_CONFIG, help='Older mapping used only for comparison')
    p.add_argument('--dry-run', action='store_true', help='Write the report only; leave the workbook unchanged')
    a = p.parse_args()
    logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')
    if not a.country and not a.all:
        p.error('Give --country ISO3 or --all.')
    paths = sorted(a.prepared_dir.glob('Data_view_???.xlsx')) if a.all else [a.prepared_dir / f'Data_view_{a.country.upper()}.xlsx']
    results = {}
    for n, path in enumerate(paths):
        country, catalog, years, values = load_prepared(path)
        results[country] = generate(country, catalog, years, values, a.config,
                                    path.with_suffix('.pool_config_report.xlsx'), a.legacy, a.dry_run,
                                    backup=n == 0)  # one backup per command
    print(json.dumps(results, indent=2))


if __name__ == '__main__':
    main()
