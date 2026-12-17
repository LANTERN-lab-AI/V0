"""Explicit mapping of annual V4 pool changes to CO2 component/category totals.

This module produces CO2 only and reports differences from directly reported/
projected CO2. The controller supplies reconstructed activity-factor forecasts
for mapped land pools; HWP retains its direct forecast. This accounting layer
never fills differences with an inferred residual. Gas conversion is separate.
"""
from pathlib import Path
import numpy as np
import pandas as pd
from model_core import flag,table
from activity_math import product
from sector_routing import pool_countries
from notation import ZERO_POLICIES,REFERENCE_POLICY,zero_notation

TABS=['LULUCF_Pool_Totals','LULUCF_Pool_Components','LULUCF_Reconciliation',
      'LULUCF_Total_Settings','LULUCF_Pool_Mapping']


def read_mapping(country_config,pool_config=None):
    """Read optional sheets in country_config, or the companion mapping workbook.

    An explicit --pool-config takes precedence. With no override, matching sheets
    in country_config take precedence over lulucf_pool_config.xlsx beside it.
    No workbook is modified. Absence of a mapping preserves the original run.
    """
    path=Path(country_config).resolve()
    if pool_config is not None:path=Path(pool_config).resolve()
    else:
        with pd.ExcelFile(path) as workbook:
            embedded={'LULUCF_Totals','LULUCF_Components'}<=set(workbook.sheet_names)
        if not embedded:
            path=path.parent/'lulucf_pool_config.xlsx'
            if not path.exists():return None
    definitions=table(path,'LULUCF_Totals',{'ISO3','Target_ID','Enabled','Inputs','Reference_Table','Reference_Row','Reference_Column'})
    components=table(path,'LULUCF_Components',{'ISO3','Target_ID','Component_ID','Table','Input_row','Input_column','Quantity_Type','Expected_Unit','Include','Required','Zero_Policy'})
    for frame in [definitions,components]:
        for col in frame:
            # Excel blanks can be float NaN, nullable strings, or pandas 3's
            # inferred string dtype. Normalize by the mapping schema, not the
            # inferred dtype, so a blank Inputs cell always means no children.
            if col not in {'Enabled','Include','Required','Tolerance_Mt'}:
                values=frame[col].astype(object)
                frame[col]=values.where(values.notna(),'').map(str).str.strip()
        frame['ISO3']=frame.ISO3.str.upper()
    for col in ['Area_Table','Area_Row','Area_Column','Area_Unit']:
        if col not in components:components[col]=''
    definitions['Enabled']=definitions.Enabled.map(flag);components['Include']=components.Include.map(flag);components['Required']=components.Required.map(flag)
    definitions=definitions.loc[definitions.Enabled].copy();components=components.loc[components.Include].copy()
    from accounting_exclusions import configure
    components=configure(components,path)
    if definitions.duplicated(['ISO3','Target_ID']).any():raise ValueError('Duplicate pool target definitions.')
    if components.duplicated(['ISO3','Component_ID']).any():raise ValueError('Duplicate pool component IDs.')
    if components.duplicated(['ISO3','Table','Input_row','Input_column']).any():raise ValueError('Duplicate pool source selection would double count.')
    if 'Tolerance_Mt' not in definitions:definitions['Tolerance_Mt']=1e-6
    definitions['Tolerance_Mt']=pd.to_numeric(definitions.Tolerance_Mt,errors='raise')
    if not (np.isfinite(definitions.Tolerance_Mt)&definitions.Tolerance_Mt.ge(0)).all():raise ValueError('Invalid reconciliation tolerance.')
    if not definitions.Total_Method.eq('Both').all():raise ValueError('Australia pilot supports Total_Method=Both; direct projections are retained.')
    if not definitions.Output_Unit.eq('MtCO2/year').all():raise ValueError('First pool implementation outputs MtCO2/year only.')
    if not components.Required.all():raise ValueError('All included pilot components must be Required=TRUE; exclude a component explicitly rather than silently omit missing values.')
    if not components.Zero_Policy.isin(ZERO_POLICIES).all():raise ValueError('Invalid Zero_Policy.')
    if not components.Quantity_Type.isin(['Carbon_stock_change','CO2_emissions','Carbon_stock_change_per_area']).all():raise ValueError('Unsupported quantity type: annual stock change or CO2 emissions required.')
    for _,r in components.iterrows():
        conversion(r.Quantity_Type,r.Expected_Unit)
        if r.Quantity_Type=='Carbon_stock_change_per_area' and (not r.Area_Table or not r.Area_Row or not r.Area_Column or r.Area_Unit!='kha'):
            raise ValueError('Area-times-intensity requires explicit area selectors and Area_Unit=kha.')
    keys=set(zip(definitions.ISO3,definitions.Target_ID))
    if any((r.ISO3,r.Target_ID) not in keys for _,r in components.iterrows()):raise ValueError('Component references an undefined/disabled target.')
    # Topologically sort targets, reject overlapping use of the same leaf or
    # adding a category subtotal to its children. No executable formula strings.
    sorted_defs=[]
    for iso,g in definitions.groupby('ISO3',sort=False):
        pending={r.Target_ID:r for _,r in g.iterrows()};leaves={}
        while pending:
            progress=False
            for name,r in list(pending.items()):
                deps=[v.strip() for v in r.Inputs.split(',') if v.strip()]
                direct=components.loc[components.ISO3.eq(iso)&components.Target_ID.eq(name)]
                if deps and not direct.empty:raise ValueError(f'{iso}/{name}: cannot combine target inputs with source components.')
                if deps:
                    if any(d not in set(g.Target_ID) for d in deps):raise ValueError(f'{iso}/{name}: undefined target input.')
                    if not all(d in leaves for d in deps):continue
                    all_leaves=[leaf for d in deps for leaf in leaves[d]]
                    if len(all_leaves)!=len(set(all_leaves)):raise ValueError(f'{iso}/{name}: overlapping target inputs.')
                else:
                    if direct.empty:raise ValueError(f'{iso}/{name}: no components.')
                    all_leaves=direct.Component_ID.tolist()
                    # A target must choose either its reported subtotal or pool rows.
                    if direct.Table.eq('Table4').any() and len(direct)>1:
                        raise ValueError(f'{iso}/{name}: Table4 subtotal must not be added to its components.')
                    for t,group in direct.groupby('Table'):
                        rows=group.Input_row.unique().tolist()
                        if len(rows)>1 and any('Total ' in row or '. Total' in row for row in rows):
                            raise ValueError(f'{iso}/{name}: overlapping land-category rows.')
                leaves[name]=all_leaves;sorted_defs.append(r.to_dict());del pending[name];progress=True
            if not progress:raise ValueError(f'{iso}: circular target definitions.')
    return pd.DataFrame(sorted_defs,columns=definitions.columns),components,path


def conversion(quantity,unit):
    """Convert source annual amounts to Mt CO2; never accept intensities/stocks."""
    normalized=''.join(str(unit).split()).replace('₂','2')
    choices={'Carbon_stock_change':{'tC':-44/12/1e6,'ktC':-44/12/1000,'MtC':-44/12},
             'CO2_emissions':{'tCO2':1e-6,'ktCO2':.001,'MtCO2':1.},
             'Carbon_stock_change_per_area':{'tC/ha':-44/12/1000}}
    if quantity not in choices or normalized not in choices[quantity]:
        raise ValueError(f'Unsupported quantity/unit: {quantity}/{unit}. Use annual total amounts, not per-area values.')
    return choices[quantity][normalized]


def finite(value):
    """Numeric zero is valid; missing, text and infinities are unavailable."""
    try:value=float(value)
    except (ValueError,TypeError,OverflowError):return np.nan
    return value if np.isfinite(value) else np.nan


def calculate(mapping,raw,years,history,forecasts,countries,historical_only=False):
    """Return auditable pool outputs for mapped, selected V4 countries.

    Exact source selectors must match one row; forecasts match that Series_UID.
    Source_NO means zero for observed NO cells (Source_notation: cells made up
    only of NO/NA/IE); projected zero is allowed only if every pre-start source
    cell qualifies. Other missing values remain
    unavailable. Direct and component-derived outputs are kept separate.
    """
    defs,components,path=mapping
    from accounting_exclusions import validate,excluded,audit_rows
    validate(mapping,raw,years,countries)
    all_components=components
    components=components.loc[~excluded(components)].copy()
    active=pool_countries(countries)
    active=active.loc[active.ISO3.isin(defs.ISO3)]
    if active.empty:return {}
    component_rows=[];total_rows=[];comparison=[]
    for _,country in active.iterrows():
        iso=country.ISO3;ds=defs.loc[defs.ISO3.eq(iso)];cs=components.loc[components.ISO3.eq(iso)]
        source=raw.loc[raw.ISO3.eq(iso)]
        prepared={}
        for _,c in cs.iterrows():
            matches=source.loc[source.Table.eq(c.Table)&source.Input_row.eq(c.Input_row)&source.Input_column.eq(c.Input_column)]
            if len(matches)>1:raise ValueError(f'{iso}/{c.Component_ID}: duplicate source match.')
            record=matches.iloc[0] if len(matches)==1 else None
            if record is not None and ''.join(str(record.Unit).split())!=''.join(c.Expected_Unit.split()):
                raise ValueError(f'{iso}/{c.Component_ID}: expected {c.Expected_Unit}, got {record.Unit}.')
            notes=record.get('Notation_By_Year',{}) if record is not None else {}
            past=[y for y in years if y<int(country.Projection_Start)]
            all_no=bool(past) and record is not None and all(zero_notation(notes.get(y),c.Zero_Policy) for y in past)
            area_record=None
            if c.Quantity_Type=='Carbon_stock_change_per_area':
                area_match=source.loc[source.Table.eq(c.Area_Table)&source.Input_row.eq(c.Area_Row)&source.Input_column.eq(c.Area_Column)]
                if len(area_match)>1:raise ValueError(f'{iso}/{c.Component_ID}: duplicate area source.')
                if len(area_match)==1:
                    area_record=area_match.iloc[0]
                    if area_record.Unit!=c.Area_Unit:raise ValueError(f'{iso}/{c.Component_ID}: area unit mismatch.')
            prepared[c.Component_ID]=(record,notes,all_no,area_record)
        hyears=[y for y in years if y<int(country.Projection_Start)]
        # Extended Agriculture can use other methods for this same country.
        # Only V4 LULUCF forecasts define the mapped pool accounting periods.
        methods=forecasts.loc[forecasts.ISO3.eq(iso)&forecasts.Pipeline.eq('V4')&
                              forecasts.Sector.eq('LULUCF'),'Method'].drop_duplicates().tolist()
        if not methods:methods=['Chronos2'] # retain unavailable forecast coverage even after total inference failure
        periods=[('historical','Historical',hyears)]
        if not historical_only:periods += [('forecast',method,list(range(int(country.Projection_Start),int(country.Projection_End)+1))) for method in methods]
        for dtype,method,grid in periods:
            for year in grid:
                results={}
                for _,d in ds.iterrows():
                    selected=cs.loc[cs.Target_ID.eq(d.Target_ID)];parts=[]
                    deps=[v.strip() for v in d.Inputs.split(',') if v.strip()]
                    if deps:
                        parts=[results[k] for k in deps]
                    else:
                        for _,c in selected.iterrows():
                            record,notes,all_no,area_record=prepared[c.Component_ID]
                            uid=record.Series_UID if record is not None else ''
                            factor=conversion(c.Quantity_Type,c.Expected_Unit)
                            status='Complete';value=np.nan;quantiles={q:np.nan for q in ['P25','P50','P75']};assumption=''
                            if dtype=='historical':
                                value=finite(record.get(str(year),np.nan)) if record is not None else np.nan
                                if not np.isfinite(value) and zero_notation(notes.get(year),c.Zero_Policy):
                                    value=0.;assumption=f'Reported {notes.get(year)} treated as zero by explicit mapping ({c.Zero_Policy})'
                            else:
                                match=forecasts.loc[forecasts.Series_UID.eq(uid)&forecasts.Method.eq(method)&forecasts.Year.eq(year)]
                                if len(match)>1:raise ValueError(f'{iso}/{c.Component_ID}/{year}: duplicate forecast rows.')
                                if len(match)==1:
                                    value=finite(match.iloc[0].Value)
                                    quantiles={q:finite(match.iloc[0][q]) for q in quantiles}
                                elif all_no:
                                    value=0.;quantiles={q:0. for q in quantiles};assumption=f'Projected zero: all pre-start source years are zero notation keys ({c.Zero_Policy}); explicit mapping assumption'
                            if not np.isfinite(value):status='Unavailable: missing component'
                            native_value=value;area_value=np.nan
                            if c.Quantity_Type=='Carbon_stock_change_per_area':
                                if dtype=='historical':
                                    area_value=finite(area_record.get(str(year),np.nan)) if area_record is not None else np.nan
                                    area_qs={q:np.nan for q in quantiles}
                                else:
                                    area_match=forecasts.loc[forecasts.Series_UID.eq(area_record.Series_UID if area_record is not None else '')&forecasts.Method.eq(method)&forecasts.Year.eq(year)]
                                    if len(area_match)>1:raise ValueError('Duplicate area forecast rows.')
                                    area_value=finite(area_match.iloc[0].Value) if len(area_match)==1 else np.nan
                                    area_qs={q:finite(area_match.iloc[0][q]) if len(area_match)==1 else np.nan for q in quantiles}
                                # kha * t C/ha = kt C. Retain source intensity and area.
                                combined=product({'Value':area_value,**area_qs},{'Value':value,**quantiles})
                                value=combined['Value'];quantiles={q:combined[q] for q in quantiles}
                                if not np.isfinite(value):status='Unavailable: missing component or area'
                            converted=value*factor
                            # Negative carbon-to-CO2 conversion reverses quantile order.
                            qs={q:quantiles[{'P25':'P75','P50':'P50','P75':'P25'}[q] if factor<0 else q]*factor for q in quantiles}
                            part={'Value':converted,**qs,'Complete':np.isfinite(converted),'Missing':[] if np.isfinite(converted) else [c.Component_ID],
                                  'Assumptions':[c.Component_ID] if assumption else []}
                            parts.append(part)
                            component_rows.append(dict(ISO3=iso,Target_ID=d.Target_ID,Component_ID=c.Component_ID,
                                Component_Name=c.Component_Name,Series_UID=uid,Table=c.Table,Input_row=c.Input_row,
                                Input_column=c.Input_column,Year=year,Data_Type=dtype,Method=method,Source_Unit=c.Expected_Unit,
                                Quantity_Type=c.Quantity_Type,Source_Value=native_value,
                                Area_Series_UID=area_record.Series_UID if area_record is not None else '',Area_Value=area_value,Area_Unit=c.Area_Unit,
                                Accounting_Input=value,Conversion_Factor=factor,Unit='MtCO2/year',
                                **{k:part[k] for k in ['Value','P25','P50','P75']},Required=c.Required,Status=status,Assumption=assumption))
                    complete=bool(parts) and all(p['Complete'] for p in parts)
                    missing=[v for p in parts for v in p['Missing']]
                    result={'Value':sum(p['Value'] for p in parts) if complete else np.nan,
                            **{q:sum(p[q] for p in parts) if complete and dtype=='forecast' and all(np.isfinite(p[q]) for p in parts) else np.nan for q in ['P25','P50','P75']},
                            'Complete':complete,'Missing':missing,
                            'Assumptions':[v for p in parts for v in p['Assumptions']]}
                    results[d.Target_ID]=result
                    total_rows.append(dict(ISO3=iso,Country=country.Country,Target_ID=d.Target_ID,Label=d.Label,
                        Mapping_Status=d.get('Mapping_Status',''),
                        Year=year,Data_Type=dtype,Method=method,Unit='MtCO2/year',
                        **{k:result[k] for k in ['Value','P25','P50','P75']},
                        Coverage_Status=('Complete mapped components; explicit NO-zero assumptions' if result['Assumptions'] else 'Complete mapped components') if complete else 'Unavailable: missing '+','.join(missing),
                        Zero_Assumption_Components=','.join(result['Assumptions']),
                        Accounting_Scope='CO2 only; pool components plus explicitly mapped direct CO2',
                        Quantile_Interpretation='Not applicable (historical)' if dtype=='historical' else 'Sum of sign-corrected component bounds (area products use marginal-interval envelopes); not national distribution quantiles'))
                    reference=source.loc[source.Table.eq(d.Reference_Table)&source.Input_row.eq(d.Reference_Row)&source.Input_column.eq(d.Reference_Column)]
                    if len(reference)>1:raise ValueError(f'{iso}/{d.Target_ID}: duplicate reference match.')
                    direct=np.nan
                    if len(reference)==1:
                        ref=reference.iloc[0];fac=conversion('CO2_emissions',ref.Unit)
                        if dtype=='historical':
                            direct=finite(ref.get(str(year),np.nan))
                            if not np.isfinite(direct) and zero_notation(ref.get('Notation_By_Year',{}).get(year),REFERENCE_POLICY):direct=0.
                        else:
                            match=forecasts.loc[forecasts.Series_UID.eq(ref.Series_UID)&forecasts.Method.eq(method)&forecasts.Year.eq(year)]
                            if len(match)==1:direct=finite(match.iloc[0].Value)
                        direct*=fac
                    difference=result['Value']-direct
                    comparison.append(dict(ISO3=iso,Target_ID=d.Target_ID,Year=year,Data_Type=dtype,Method=method,
                        Unit='MtCO2/year',Calculated_CO2=result['Value'],Direct_CO2=direct,Difference=difference,
                        Tolerance_Mt=d.Tolerance_Mt,Status='Incomplete components' if not complete else
                        ('Direct reference unavailable' if not np.isfinite(direct) else
                         ('Within tolerance' if abs(difference)<=d.Tolerance_Mt else 'Difference requires review'))))
    totals=pd.DataFrame(total_rows)
    detail=pd.concat([pd.DataFrame(component_rows),audit_rows(mapping,raw,totals)],ignore_index=True)
    return dict(zip(TABS,[totals,detail,pd.DataFrame(comparison),defs,all_components]))
