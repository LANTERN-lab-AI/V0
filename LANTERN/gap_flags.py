"""Data-gap flags, national fallback, closure flags and a source cross-check.

All results go to tabs in the _details workbook. The main
afolu_combined_results.xlsx keeps its frozen layout (output_writer.MAIN_LAYOUT);
only the values of existing columns change.

1. LULUCF_Data_Gaps (new tab): one row per mapped pool, supplement or gas with NE
   (not estimated) or blank years before the projection start, or a non-standard
   projection, with the affected category area and its share of national land.
2. NE_Components / Gap_Treatment (new columns on LULUCF_Pool_Totals and
   LULUCF_GHG_Totals): which items were NE and assumed zero in that row.
3. National fallback: if a calculated national total (LULUCF_CO2, LULUCF_GHG) is
   still unavailable, the direct projection of the reported national total
   (Table4 '4. Total LULUCF') is used and labelled in Coverage_Status.
4. Closure_Flag (new columns on LULUCF_Reconciliation, LULUCF_GHG_Reconciliation):
   OK / Review / Alert for the calculated vs reported difference. Forecast rows
   carry the worst historical flag. Thresholds: Review_Pct, Review_Mt, Alert_Pct,
   Alert_Mt columns in LULUCF_GHG_Targets (defaults 1 %, 0.1 Mt, 5 %, 1 Mt);
   a row is flagged when either the percentage or the absolute limit is exceeded.
5. LULUCF_Source_Crosscheck (new tab): calculated national GHG vs the LULUCF
   total in the Extended (GHG-NDC-LTS) dataset, historical years.
"""
import numpy as np
import pandas as pd
from notation import zero_notation, has_ne, REFERENCE_POLICY
from pool_totals import finite
from sector_routing import pool_countries

Q = ['P25', 'P50', 'P75']
THRESHOLDS = {'Review_Pct': 1., 'Review_Mt': .1, 'Alert_Pct': 5., 'Alert_Mt': 1.}
FLAG_ORDER = {'OK': 0, 'Review': 1, 'Alert': 2}
NATIONAL = {'LULUCF_CO2': ('LULUCF_Pool_Totals', 'Net CO2 emissions/removals'),
            'LULUCF_GHG': ('LULUCF_GHG_Totals', 'Total GHG emissions/removals')}
GAPS_TAB = 'LULUCF_Data_Gaps'
CROSSCHECK_TAB = 'LULUCF_Source_Crosscheck'


def _years_text(years):
    """Compact year list: 1990-1995, 2001."""
    years = sorted(int(y) for y in years)
    out, start = [], None
    for i, y in enumerate(years):
        if start is None:
            start = y
        if i + 1 == len(years) or years[i + 1] != y + 1:
            out.append(str(start) if start == y else f'{start}-{y}')
            start = None
    return ', '.join(out)


def _record(source, table, row, column, unit=None):
    m = source.loc[source.Table.eq(table) & source.Input_row.eq(row) & source.Input_column.eq(column)]
    if unit is not None and len(m) > 1:
        m = m.loc[m.Unit.map(lambda v: ''.join(str(v).split())).eq(''.join(str(unit).split()))]
    return m.iloc[0] if len(m) == 1 else None


def _classify(record, years, policy):
    """Split pre-start years into numeric / NE / other zero-notation / blank."""
    numeric, ne, zero, blank = [], [], [], []
    notes = record.get('Notation_By_Year', {}) if record is not None else {}
    for y in years:
        v = finite(record.get(str(y), np.nan)) if record is not None else np.nan
        note = notes.get(y)
        if np.isfinite(v):
            numeric.append(y)
        elif has_ne(note):
            ne.append(y)
        elif zero_notation(note, policy):
            zero.append(y)
        else:
            blank.append(y)
    return numeric, ne, zero, blank


def _category_area(source, target, years):
    """Latest numeric category 'Total area' (kha) and the national land total."""
    letters = {'Forest': 'A', 'Cropland': 'B', 'Grassland': 'C', 'Wetlands': 'D', 'Settlements': 'E', 'Other_land': 'F'}
    areas = {}
    for name, letter in letters.items():
        m = source.loc[source.Table.eq('Table4.' + letter) & source.Input_column.eq('Total area') &
                       source.Input_row.str.contains('Total ', regex=False)]
        if len(m) != 1:
            continue
        values = [(y, finite(m.iloc[0].get(str(y), np.nan))) for y in years]
        values = [(y, v) for y, v in values if np.isfinite(v)]
        if values:
            areas[name] = values[-1][1]
    prefix = target.rsplit('_', 1)[0]
    area = areas.get(prefix, np.nan)
    national = sum(areas.values()) if len(areas) == 6 else np.nan
    return area, national


def data_gaps(tables, mapping, gas_mapping, raw, years, countries):
    """Rows for every mapped item with NE/blank history or a non-standard projection."""
    if mapping is None or raw is None:
        return pd.DataFrame()
    from pool_supplements import read_supplements
    _, components, path = mapping
    supplements = read_supplements(path)
    gases = gas_mapping[1] if gas_mapping is not None else pd.DataFrame()
    active = pool_countries(countries)
    audit = tables.get('LULUCF_Activity_Factors', pd.DataFrame())
    projection = {}
    if not audit.empty:
        f = audit.loc[audit.Data_Type.eq('forecast')]
        for (iso, cid), g in f.groupby(['ISO3', 'Component_ID']):
            projection[iso, cid] = '; '.join(dict.fromkeys(g.Projection_Basis.astype(str)))
    items = []
    for c in components.itertuples(index=False):
        items.append(dict(ISO3=c.ISO3, Target_ID=c.Target_ID, Item=c.Component_ID, Kind='Carbon pool', Table=c.Table,
                          Input_row=c.Input_row, Input_column=c.Input_column, Unit=c.Expected_Unit,
                          Zero_Policy=c.Zero_Policy, Excluded=bool(getattr(c, 'Accounting_Exclusion', ''))))
    if supplements is not None:
        for c in supplements.itertuples(index=False):
            items.append(dict(ISO3=c.ISO3, Target_ID=c.Target_ID, Item=c.Component_ID, Kind='Supplemental CO2',
                              Table=c.Table, Input_row=c.Input_row, Input_column=c.Input_column, Unit=c.Expected_Unit,
                              Zero_Policy=c.Zero_Policy, Excluded=False))
    for g in gases.itertuples(index=False):
        if str(g.Required).strip().lower() in {'false', '0', 'no'} or g.Required is False:
            continue
        items.append(dict(ISO3=g.ISO3, Target_ID=g.Target_ID, Item=g.Gas, Kind='Gas', Table=g.Table,
                          Input_row=g.Input_row, Input_column=g.Input_column, Unit=g.Expected_Unit,
                          Zero_Policy=g.Zero_Policy, Excluded=False))
    rows = []
    for country in active.itertuples(index=False):
        source = raw.loc[raw.ISO3.eq(country.ISO3)]
        past = [y for y in years if y < int(country.Projection_Start)]
        for it in [i for i in items if i['ISO3'] == country.ISO3]:
            record = _record(source, it['Table'], it['Input_row'], it['Input_column'], it['Unit'])
            numeric, ne, zero, blank = _classify(record, past, it['Zero_Policy'])
            if it['Kind'] == 'Gas':
                proj = 'Projected zero' if not numeric or all(
                    finite(record.get(str(y))) == 0 for y in numeric) else 'Direct gas projection'
            elif it['Target_ID'] == 'HWP_CO2':
                proj = 'Direct HWP projection'
            else:
                proj = projection.get((it['ISO3'], it['Item']), 'Direct projection')
            if it['Excluded']:
                proj = 'Excluded from additive total (lulucf_accounting_exclusions.csv)'
            standard = proj in ('Activity x factor', 'Direct gas projection', 'Direct HWP projection')
            if not ne and not blank and standard:
                continue
            area, national = _category_area(source, it['Target_ID'], past)
            history = []
            if ne:
                history.append(f'NE assumed zero in {len(ne)} of {len(past)} years' if it['Zero_Policy'] == 'Source_notation_NE'
                               else f'NE in {len(ne)} years blocks the total (Zero_Policy {it["Zero_Policy"]})')
            if blank:
                history.append(f'Blank in {len(blank)} years (missing)')
            rows.append(dict(ISO3=country.ISO3, Country=country.Country, Target_ID=it['Target_ID'], Item=it['Item'],
                             Kind=it['Kind'], Table=it['Table'], Input_row=it['Input_row'],
                             Input_column=it['Input_column'], Zero_Policy=it['Zero_Policy'],
                             Numeric_Years=len(numeric), NE_Years=_years_text(ne), Blank_Years=_years_text(blank),
                             Zero_Notation_Years=len(zero), History_Treatment='; '.join(history) or 'Complete',
                             Projection_Treatment=proj, Category_Area_kha=area,
                             National_Land_Share_Pct=area / national * 100 if national and np.isfinite(national) and np.isfinite(area) else np.nan,
                             Note='Area shows how much land the gap concerns; the size of an NE emission is unknown.'))
    return pd.DataFrame(rows)


def _ne_items(gaps, raw, years, countries):
    """{(ISO3, Target_ID): {year: [items NE in that year]}, plus all-forecast lists."""
    by_year, any_ne = {}, {}
    if gaps.empty:
        return by_year, any_ne
    starts = countries.set_index('ISO3').Projection_Start
    for g in gaps.itertuples(index=False):
        if not g.NE_Years or g.Zero_Policy != 'Source_notation_NE':
            continue
        label = f'{g.Target_ID.rsplit("_", 1)[0]}:{g.Item}'
        source = raw.loc[raw.ISO3.eq(g.ISO3)]
        record = _record(source, g.Table, g.Input_row, g.Input_column)
        past = [y for y in years if y < int(starts[g.ISO3])]
        _, ne, _, _ = _classify(record, past, g.Zero_Policy)
        prefix = g.Target_ID.rsplit('_', 1)[0]
        for y in ne:
            by_year.setdefault((g.ISO3, prefix), {}).setdefault(y, []).append(label)
        any_ne.setdefault((g.ISO3, prefix), []).append(label)
    return by_year, any_ne


def annotate_totals(tables, gaps, raw, years, countries, defs_children):
    """Add NE_Components and Gap_Treatment to LULUCF_Pool_Totals / LULUCF_GHG_Totals."""
    by_year, any_ne = _ne_items(gaps, raw, years, countries)
    for tab, gas_level in [('LULUCF_Pool_Totals', False), ('LULUCF_GHG_Totals', True)]:
        frame = tables.get(tab)
        if frame is None or frame.empty:
            continue
        ne_col, treat = [], []
        for r in frame.itertuples(index=False):
            prefix = r.Target_ID.rsplit('_', 1)[0]
            prefixes = defs_children.get((r.ISO3, prefix), [prefix])
            items = []
            for p in prefixes:
                if r.Data_Type == 'historical':
                    items += by_year.get((r.ISO3, p), {}).get(int(r.Year), [])
                else:
                    items += any_ne.get((r.ISO3, p), [])
            if not gas_level:
                items = [i for i in items if not i.endswith((':CH4', ':N2O'))]
            items = list(dict.fromkeys(items))
            ne_col.append(', '.join(items))
            value = finite(r.Value)
            if not np.isfinite(value):
                treat.append('Unavailable')
            elif items:
                treat.append('Complete; NE assumed zero' + (' (history had NE)' if r.Data_Type != 'historical' else ''))
            else:
                treat.append('Complete')
        frame['NE_Components'] = ne_col
        frame['Gap_Treatment'] = treat


def national_fallback(tables, raw, forecasts):
    """Fill unavailable national totals from the direct projection of the reported total."""
    used = []
    for target, (tab, column) in NATIONAL.items():
        frame = tables.get(tab)
        if frame is None or frame.empty:
            continue
        missing = frame.Target_ID.eq(target) & ~np.isfinite(pd.to_numeric(frame.Value, errors='coerce'))
        for i in frame.index[missing]:
            r = frame.loc[i]
            record = _record(raw.loc[raw.ISO3.eq(r.ISO3)], 'Table4', '4. Total LULUCF', column)
            if record is None:
                continue
            factor = float(record.Aggregation_Factor)
            if r.Data_Type == 'historical':
                v = finite(record.get(str(int(r.Year)), np.nan))
                if not np.isfinite(v) and zero_notation(record.get('Notation_By_Year', {}).get(int(r.Year)), REFERENCE_POLICY):
                    v = 0.
                values = dict(Value=v * factor, **{q: np.nan for q in Q})
            else:
                m = forecasts.loc[forecasts.Series_UID.eq(record.Series_UID) & forecasts.Year.eq(r.Year) &
                                  forecasts.Method.eq(r.Method)]
                if len(m) != 1:
                    continue
                values = {k: finite(m.iloc[0][k]) * factor for k in ['Value', *Q]}
            if not np.isfinite(values['Value']):
                continue
            for k, v in values.items():
                frame.at[i, k] = v
            frame.at[i, 'Coverage_Status'] = ('Fallback: direct projection of reported national total (Table4 4. Total '
                                              'LULUCF); calculated total unavailable: ' + str(r.Coverage_Status))
            if 'Gap_Treatment' in frame:
                frame.at[i, 'Gap_Treatment'] = 'Fallback: direct national projection'
            used.append((r.ISO3, target, int(r.Year), r.Method))
    return used


def _flag(diff, reference, t):
    if not np.isfinite(diff) or not np.isfinite(reference):
        return np.nan, 'Not assessed'
    pct = abs(diff) / abs(reference) * 100 if reference else np.nan
    over = lambda p, mt: abs(diff) > t[mt] or (np.isfinite(pct) and pct > t[p])
    return pct, 'Alert' if over('Alert_Pct', 'Alert_Mt') else 'Review' if over('Review_Pct', 'Review_Mt') else 'OK'


def closure_flags(tables, gas_defs):
    """Closure_Flag on reconciliation tabs; forecasts carry the worst historical flag."""
    limits = {}
    if gas_defs is not None and not gas_defs.empty:
        for d in gas_defs.itertuples(index=False):
            limits[d.ISO3] = {k: float(pd.to_numeric(getattr(d, k, np.nan), errors='coerce'))
                              if pd.notna(pd.to_numeric(getattr(d, k, np.nan), errors='coerce')) else v
                              for k, v in THRESHOLDS.items()}
    for tab, calc, ref in [('LULUCF_Reconciliation', 'Calculated_CO2', 'Direct_CO2'),
                           ('LULUCF_GHG_Reconciliation', 'Calculated_GHG', 'Reported_or_Direct_GHG')]:
        frame = tables.get(tab)
        if frame is None or frame.empty:
            continue
        pct, flags = [], []
        for r in frame.itertuples(index=False):
            t = limits.get(r.ISO3, THRESHOLDS)
            if r.Data_Type == 'historical':
                p, f = _flag(finite(getattr(r, calc)) - finite(getattr(r, ref)), finite(getattr(r, ref)), t)
            else:
                p, f = np.nan, None
            pct.append(p)
            flags.append(f)
        frame['Difference_Pct'] = pct
        frame['Closure_Flag'] = flags
        hist = frame.loc[frame.Data_Type.eq('historical') & frame.Closure_Flag.isin(FLAG_ORDER)]
        worst = {}
        for (iso, target), g in hist.groupby(['ISO3', 'Target_ID']):
            worst[iso, target] = max(g.Closure_Flag, key=FLAG_ORDER.get)
        forecast = frame.Data_Type.ne('historical')
        frame.loc[forecast, 'Closure_Flag'] = [
            f'Historical {worst[k]}' if k in worst else 'Not assessed'
            for k in zip(frame.loc[forecast, 'ISO3'], frame.loc[forecast, 'Target_ID'])]
        frame['Closure_Thresholds'] = [
            'Review > {Review_Pct:g}% or {Review_Mt:g} Mt; Alert > {Alert_Pct:g}% or {Alert_Mt:g} Mt'.format(
                **limits.get(iso, THRESHOLDS)) for iso in frame.ISO3]
    # Carry the flag onto the totals tabs for convenience.
    for tab, rec in [('LULUCF_Pool_Totals', 'LULUCF_Reconciliation'), ('LULUCF_GHG_Totals', 'LULUCF_GHG_Reconciliation')]:
        totals, recon = tables.get(tab), tables.get(rec)
        if totals is None or totals.empty or recon is None or recon.empty:
            continue
        key = recon.set_index(['ISO3', 'Target_ID', 'Year', 'Method']).Closure_Flag
        key = key[~key.index.duplicated()]
        totals['Closure_Flag'] = [key.get(k, np.nan) for k in zip(totals.ISO3, totals.Target_ID, totals.Year, totals.Method)]


def source_crosscheck(tables, extended, ext_years, gas_defs):
    """Calculated national GHG vs the Extended (GHG-NDC-LTS) LULUCF total, history only."""
    ghg = tables.get('LULUCF_GHG_Totals')
    if ghg is None or ghg.empty or extended is None or extended.empty:
        return pd.DataFrame()
    national = ghg.loc[ghg.Target_ID.eq('LULUCF_GHG') & ghg.Data_Type.eq('historical')]
    limits = {}
    if gas_defs is not None and not gas_defs.empty:
        for d in gas_defs.itertuples(index=False):
            limits[d.ISO3] = {k: float(pd.to_numeric(getattr(d, k, np.nan), errors='coerce'))
                              if pd.notna(pd.to_numeric(getattr(d, k, np.nan), errors='coerce')) else v
                              for k, v in THRESHOLDS.items()}
    rows = []
    for r in national.itertuples(index=False):
        ext = extended.loc[extended.ISO3.eq(r.ISO3) & extended.Variable.eq('LULUCF_Total_GHG')]
        if len(ext) != 1 or int(r.Year) not in ext_years:
            continue
        e = ext.iloc[0]
        other = finite(e.get(str(int(r.Year)), np.nan)) * float(e.Aggregation_Factor)
        value = finite(r.Value)
        diff = value - other
        pct, flag = _flag(diff, other, limits.get(r.ISO3, THRESHOLDS))
        rows.append(dict(ISO3=r.ISO3, Country=r.Country, Year=int(r.Year), Unit='MtCO2e/year',
                         LANTERN_National_GHG=value, Gap_Treatment=getattr(r, 'Gap_Treatment', ''),
                         Extended_LULUCF_GHG=other, Extended_Source=e.Source_File, Extended_Unit=e.Unit,
                         LANTERN_GWP_Basis=r.GWP_Basis, Extended_GWP_Basis=e.GWP_Basis,
                         Difference=diff, Difference_Pct=pct, Flag=flag,
                         Note='Independent dataset; differences can reflect inventory submission year, GWP basis '
                              'or scope, not only NE gaps.'))
    return pd.DataFrame(rows)


def apply(tables, mapping, gas_mapping, raw, years, countries, forecasts, extended=None, ext_years=()):
    """Run all steps in order; returns the national fallback rows used."""
    if mapping is None or raw is None:
        return []
    gas_defs = gas_mapping[0] if gas_mapping is not None else None
    defs = mapping[0]
    children = {}
    for d in pd.concat([defs, gas_defs], ignore_index=True).itertuples(index=False) if gas_defs is not None else defs.itertuples(index=False):
        deps = [v.strip().rsplit('_', 1)[0] for v in str(d.Inputs).split(',') if v.strip()]
        if deps:
            children[d.ISO3, d.Target_ID.rsplit('_', 1)[0]] = deps
    gaps = data_gaps(tables, mapping, gas_mapping, raw, years, countries)
    tables[GAPS_TAB] = gaps
    annotate_totals(tables, gaps, raw, years, countries, children)
    closure_flags(tables, gas_defs)       # before the fallback: compare the calculated total only
    used = national_fallback(tables, raw, forecasts)
    check = source_crosscheck(tables, extended, set(int(y) for y in ext_years), gas_defs)
    if not check.empty:
        tables[CROSSCHECK_TAB] = check
    return used
