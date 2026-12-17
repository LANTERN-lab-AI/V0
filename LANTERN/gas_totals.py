"""Explicit CH4/N2O mass forecasts and CO2-equivalent LULUCF accounting.

Gas masses are forecast by the existing V4 pipeline. This module converts those
same series with declared country-specific GWP100 values, adds mapped CO2, and
checks historical category/national totals against Table10s1. It neither fits a
new model nor adjusts component values to an independently projected total.
"""
from pathlib import Path
import numpy as np
import pandas as pd
from model_core import table,flag
from pool_totals import finite
from sector_routing import pool_countries
from notation import ZERO_POLICIES,REFERENCE_POLICY,zero_notation

SHEETS=['LULUCF_GHG_Targets','LULUCF_Gases','LULUCF_GWP']
TABS=['LULUCF_GHG_Totals','LULUCF_Gas_Totals','LULUCF_GHG_Reconciliation',
      'LULUCF_GHG_Settings','LULUCF_Gas_Mapping','LULUCF_GWP_Settings']
Q=['P25','P50','P75']


def mass_factor(unit,gas):
    """Native gas mass to Mt gas; CO2-equivalent masses are not gas masses."""
    unit=''.join(str(unit).split()).replace('₂','2').replace('₄','4')
    options={'t'+gas:1e-6,'kt'+gas:1e-3,'Mt'+gas:1.}
    if unit not in options:raise ValueError(f'Unsupported {gas} mass unit: {unit}')
    return options[unit]


def reference_factor(unit):
    unit=''.join(str(unit).split()).replace('₂','2')
    options={'tCO2e':1e-6,'ktCO2e':.001,'MtCO2e':1.,'ktCO2equivalents(kt)':.001}
    if unit not in options:raise ValueError(f'Unsupported GHG reference unit: {unit}')
    return options[unit]


def read_gas_mapping(country_config,pool_config=None):
    """Optional three-sheet extension, explicit path > embedded > companion."""
    candidates=[Path(pool_config)] if pool_config is not None else [Path(country_config),Path(country_config).parent/'lulucf_pool_config.xlsx']
    path=None
    for candidate in candidates:
        if not candidate.exists():continue
        with pd.ExcelFile(candidate) as book:names=set(book.sheet_names)
        found=names.intersection(SHEETS)
        if found and found!=set(SHEETS):raise ValueError(f'{candidate}: all three gas-mapping sheets are required: {SHEETS}')
        if found:path=candidate.resolve();break
    if path is None:return None # Backwards-compatible CO2-only mapping.
    reqs=[{'ISO3','Target_ID','CO2_Target_ID','Inputs','Reference_Table','Reference_Row','Reference_Column','Reference_Unit','Tolerance_Mt','Enabled'},
          {'ISO3','Target_ID','Gas','Table','Input_row','Input_column','Expected_Unit','Zero_Policy','Required'},
          {'ISO3','Gas','GWP100','GWP_Basis'}]
    defs,gas,gwp=[table(path,s,r) for s,r in zip(SHEETS,reqs)]
    for frame in [defs,gas,gwp]:
        for col in frame:
            if col not in ['GWP100','Tolerance_Mt','Enabled','Required']:
                vals=frame[col].astype(object);frame[col]=vals.where(vals.notna(),'').map(str).str.strip()
        frame['ISO3']=frame.ISO3.str.upper()
    known=set(zip(defs.ISO3,defs.Target_ID))
    if any((r.ISO3,r.Target_ID) not in known for _,r in gas.iterrows()):raise ValueError('Gas mapping references an undefined GHG target.')
    defs=defs.loc[defs.Enabled.map(flag)].copy()
    gas=gas.loc[gas.apply(lambda r:(r.ISO3,r.Target_ID) in set(zip(defs.ISO3,defs.Target_ID)),axis=1)].copy()
    for frame,keys in [(defs,['ISO3','Target_ID']),(gas,['ISO3','Target_ID','Gas']),(gwp,['ISO3','Gas'])]:
        if frame.duplicated(keys).any():raise ValueError(f'Duplicate GHG mapping keys: {keys}')
    if gas.duplicated(['ISO3','Table','Input_row','Input_column']).any():raise ValueError('Duplicate gas source selection would double count.')
    if not gas.Gas.isin(['CH4','N2O']).all() or not gwp.Gas.isin(['CH4','N2O']).all():raise ValueError('Only CH4 and N2O gas mappings are supported.')
    gas['Required']=gas.Required.map(flag)
    # Only an explicit CO2-only HWP category may disable gas contributions.
    # Required=False is not a general missing-data-to-zero policy.
    for _,r in gas.loc[~gas.Required].iterrows():
        target=defs.loc[defs.ISO3.eq(r.ISO3)&defs.Target_ID.eq(r.Target_ID)].iloc[0]
        if target.Target_ID!='HWP_GHG' or target.CO2_Target_ID!='HWP_CO2' or target.Inputs:
            raise ValueError('Required=FALSE is supported only for the CO2-only HWP_GHG target linked to HWP_CO2.')
    for (iso,target),group in gas.groupby(['ISO3','Target_ID']):
        if (~group.Required).any() and (set(group.Gas)!={'CH4','N2O'} or group.Required.any()):
            raise ValueError(f'{iso}/{target}: CO2-only HWP requires both CH4 and N2O Required=FALSE.')
    if not gas.Zero_Policy.isin(ZERO_POLICIES).all():raise ValueError('Invalid gas Zero_Policy.')
    gwp['GWP100']=pd.to_numeric(gwp.GWP100,errors='raise')
    defs['Tolerance_Mt']=pd.to_numeric(defs.Tolerance_Mt,errors='raise')
    if not (np.isfinite(gwp.GWP100)&gwp.GWP100.gt(0)).all() or gwp.GWP_Basis.eq('').any():raise ValueError('GWP100 must be finite and positive with an explicit GWP_Basis.')
    if not (np.isfinite(defs.Tolerance_Mt)&defs.Tolerance_Mt.ge(0)).all():raise ValueError('Invalid GHG reconciliation tolerance.')
    for _,r in gas.iterrows():mass_factor(r.Expected_Unit,r.Gas)
    for _,r in defs.iterrows():reference_factor(r.Reference_Unit)
    ordered=[]
    for iso,group in defs.groupby('ISO3',sort=False):
        if set(gwp.loc[gwp.ISO3.eq(iso),'Gas'])!={'CH4','N2O'}:raise ValueError(f'{iso}: explicit CH4 and N2O GWP100 values are required.')
        leaves={};pending={r.Target_ID:r for _,r in group.iterrows()}
        while pending:
            progress=False
            for key,r in list(pending.items()):
                deps=[v.strip() for v in r.Inputs.split(',') if v.strip()]
                selected=gas.loc[gas.ISO3.eq(iso)&gas.Target_ID.eq(key)]
                if deps:
                    if not selected.empty:raise ValueError(f'{iso}/{key}: cannot add direct gas sources to child-category totals.')
                    if not set(deps)<=set(group.Target_ID):raise ValueError('Undefined GHG child target.')
                    if not all(d in leaves for d in deps):continue
                    used=[leaf for d in deps for leaf in leaves[d]]
                    if len(used)!=len(set(used)):raise ValueError('Overlapping GHG category inputs.')
                else:
                    if set(selected.Gas)!={'CH4','N2O'} or not r.CO2_Target_ID:raise ValueError(f'{iso}/{key}: mapped CO2 target plus CH4 and N2O are required.')
                    used=[r.CO2_Target_ID]
                leaves[key]=used;ordered.append(r.to_dict());del pending[key];progress=True
            if not progress:raise ValueError('Circular GHG target definitions.')
    return pd.DataFrame(ordered,columns=defs.columns),gas,gwp,path


def _source(source,table_name,row,column):
    matches=source.loc[source.Table.eq(table_name)&source.Input_row.eq(row)&source.Input_column.eq(column)]
    if len(matches)>1:raise ValueError(f'Duplicate gas/reference source: {table_name}/{row}/{column}')
    return matches.iloc[0] if len(matches)==1 else None


def _gas_value(record,year,dtype,method,forecasts,policy,years,start):
    """Explicit NO rules mirror pool accounting; NE/blanks are never zeros."""
    value=np.nan;qs={q:np.nan for q in Q};assumption=''
    notes=record.get('Notation_By_Year',{}) if record is not None else {}
    if dtype=='historical':
        value=finite(record.get(str(year),np.nan)) if record is not None else np.nan
        if not np.isfinite(value) and zero_notation(notes.get(year),policy):
            value=0.;assumption=f'Reported {notes.get(year)} treated as zero by explicit gas mapping ({policy})'
    elif record is not None:
        matches=forecasts.loc[forecasts.Series_UID.eq(record.Series_UID)&forecasts.Year.eq(year)&forecasts.Method.eq(method)]
        if len(matches)>1:raise ValueError('Duplicate gas forecast rows.')
        if len(matches)==1:
            value=finite(matches.iloc[0].Value);qs={q:finite(matches.iloc[0][q]) for q in Q}
        else:
            past=[y for y in years if y<int(start)]
            if past and all(zero_notation(notes.get(y),policy) for y in past):
                value=0.;qs={q:0. for q in Q};assumption=f'Projected zero: all pre-start source years are zero notation keys ({policy}); explicit gas mapping'
    return value,qs,assumption


def calculate_gases(mapping,pool_totals,raw,years,forecasts,countries,historical_only=False):
    """Construct category/national GHG totals from CO2 plus native gas forecasts."""
    defs,gas,gwp,path=mapping
    active=pool_countries(countries)
    active=active.loc[active.ISO3.isin(defs.ISO3)]
    if active.empty:return {}
    if pool_totals.empty:raise ValueError('GHG accounting requires calculated CO2 pool totals.')
    totals=[];gas_rows=[];checks=[]
    for _,country in active.iterrows():
        iso=country.ISO3;ds=defs.loc[defs.ISO3.eq(iso)];gs=gas.loc[gas.ISO3.eq(iso)]
        factors=gwp.loc[gwp.ISO3.eq(iso)].set_index('Gas');source=raw.loc[raw.ISO3.eq(iso)]
        basis='; '.join(dict.fromkeys(factors.GWP_Basis.tolist()))
        pool=pool_totals.loc[pool_totals.ISO3.eq(iso)].set_index(['Target_ID','Year','Method'],verify_integrity=True)
        periods=pool.reset_index()[['Year','Method','Data_Type']].drop_duplicates()
        sources={}
        for _,g in gs.iterrows():
            record=_source(source,g.Table,g.Input_row,g.Input_column) if flag(g.Required) else None
            if record is not None and ''.join(str(record.Unit).split())!=''.join(g.Expected_Unit.split()):raise ValueError(f'{iso}/{g.Target_ID}/{g.Gas}: unexpected gas source unit {record.Unit}')
            sources[g.Target_ID,g.Gas]=record
        for _,period in periods.iterrows():
            year=int(period.Year);method=period.Method;dtype=period.Data_Type;calculated={}
            for _,d in ds.iterrows():
                deps=[v.strip() for v in d.Inputs.split(',') if v.strip()]
                missing=[];assumptions=[]
                if deps:
                    parts=[calculated[v] for v in deps]
                    complete=all(p['Complete'] for p in parts)
                    co2=sum(p['CO2'] for p in parts) if all(np.isfinite(p['CO2']) for p in parts) else np.nan
                    co2qs={q:sum(p['CO2_Q'][q] for p in parts) if all(np.isfinite(p['CO2_Q'][q]) for p in parts) else np.nan for q in Q}
                    gases={g:{k:sum(p['Gases'][g][k] for p in parts) if all(np.isfinite(p['Gases'][g][k]) for p in parts) else np.nan for k in ['Value',*Q]} for g in ['CH4','N2O']}
                    missing=[v for p in parts for v in p['Missing']];assumptions=[v for p in parts for v in p['Assumptions']]
                else:
                    key=(d.CO2_Target_ID,year,method)
                    c=pool.loc[key] if key in pool.index else None
                    co2=finite(c.Value) if c is not None else np.nan
                    co2qs={q:finite(c[q]) if c is not None else np.nan for q in Q}
                    if not np.isfinite(co2):missing.append(f'{d.CO2_Target_ID}: '+(str(c.Coverage_Status) if c is not None else 'missing CO2 total'))
                    gases={}
                    for _,g in gs.loc[gs.Target_ID.eq(d.Target_ID)].iterrows():
                        record=sources[d.Target_ID,g.Gas]
                        if flag(g.Required):
                            value,qs,assumption=_gas_value(record,year,dtype,method,forecasts,g.Zero_Policy,years,country.Projection_Start)
                        else:
                            # Structural exclusion, not an inferred or forecast gas observation.
                            value=0.;qs={q:0. if dtype!='historical' else np.nan for q in Q}
                            assumption='Excluded from CO2-only HWP accounting: Required=FALSE; zero additive contribution, not a reported gas observation'
                        factor=mass_factor(g.Expected_Unit,g.Gas);values={'Value':value*factor,**{q:qs[q]*factor for q in Q}}
                        gases[g.Gas]=values
                        if not np.isfinite(values['Value']):missing.append(f'{d.Target_ID}/{g.Gas}')
                        if assumption:assumptions.append(f'{d.Target_ID}/{g.Gas}')
                        gas_rows.append(dict(ISO3=iso,Country=country.Country,Target_ID=d.Target_ID,Gas=g.Gas,Year=year,Data_Type=dtype,Method=method,
                            Series_UID=record.Series_UID if record is not None else '',Table=g.Table,Input_row=g.Input_row,Input_column=g.Input_column,
                            Source_Unit=g.Expected_Unit,Source_Value=value if flag(g.Required) else np.nan,Unit=f'Mt{g.Gas}/year',Mass_Conversion_Factor=factor,
                            **values,GWP100=factors.at[g.Gas,'GWP100'],GWP_Basis=factors.at[g.Gas,'GWP_Basis'],
                            CO2e_Unit='MtCO2e/year',**{('CO2e_Value' if k=='Value' else 'CO2e_'+k):v*factors.at[g.Gas,'GWP100'] for k,v in values.items()},
                            Status='Excluded: CO2-only HWP accounting' if not flag(g.Required) else ('Complete' if np.isfinite(value) else 'Unavailable: missing gas estimate'),Assumption=assumption))
                    complete=not missing
                converted={g:{k:v*factors.at[g,'GWP100'] for k,v in values.items()} for g,values in gases.items()}
                if deps:
                    for g,values in gases.items():
                        gas_rows.append(dict(ISO3=iso,Country=country.Country,Target_ID=d.Target_ID,Gas=g,Year=year,Data_Type=dtype,Method=method,
                            Series_UID=f'GasTotal:{iso}:{d.Target_ID}:{g}',Table='Calculated gas sum',Input_row=d.get('Label',d.Target_ID),Input_column=g,
                            Source_Unit=f'Mt{g}',Source_Value=values['Value'],Unit=f'Mt{g}/year',Mass_Conversion_Factor=1.,
                            **values,GWP100=factors.at[g,'GWP100'],GWP_Basis=factors.at[g,'GWP_Basis'],CO2e_Unit='MtCO2e/year',
                            **{('CO2e_Value' if k=='Value' else 'CO2e_'+k):v for k,v in converted[g].items()},
                            Status='Complete category gas sum' if np.isfinite(values['Value']) else 'Unavailable: missing category gas estimate',
                            Assumption='Sum of mapped category gases; '+','.join(a for a in assumptions if a.endswith('/'+g))))
                value=co2+sum(converted[g]['Value'] for g in converted) if complete else np.nan
                bounds={q:co2qs[q]+sum(converted[g][q] for g in converted) if dtype!='historical' and complete and all(np.isfinite(v) for v in [co2qs[q],*[converted[g][q] for g in converted]]) else np.nan for q in Q}
                calculated[d.Target_ID]=dict(Complete=complete,CO2=co2,CO2_Q=co2qs,Gases=gases,Missing=missing,Assumptions=assumptions)
                hwp_co2_only=(d.Target_ID=='HWP_GHG' and not gs.loc[gs.Target_ID.eq(d.Target_ID),'Required'].map(flag).any())
                coverage=('Complete mapped CO2 only; HWP CH4 and N2O excluded' if hwp_co2_only else 'Complete mapped CO2, CH4 and N2O') if complete else 'Unavailable: missing '+'; '.join(missing)
                totals.append(dict(ISO3=iso,Country=country.Country,Target_ID=d.Target_ID,CO2_Target_ID=d.CO2_Target_ID,Label=d.get('Label',d.Target_ID),
                    Mapping_Status=d.get('Mapping_Status',''),
                    Year=year,Data_Type=dtype,Method=method,Unit='MtCO2e/year',Value=value,**bounds,
                    CO2_Value=co2,CH4_Mt=gases['CH4']['Value'],N2O_Mt=gases['N2O']['Value'],
                    CH4_CO2e=converted['CH4']['Value'],N2O_CO2e=converted['N2O']['Value'],
                    CH4_GWP100=factors.at['CH4','GWP100'],N2O_GWP100=factors.at['N2O','GWP100'],GWP_Basis=basis,
                    Coverage_Status=coverage,Zero_Assumption_Components=','.join(assumptions),
                    Accounting_Scope='CO2 only; HWP CH4 and N2O excluded by configuration' if hwp_co2_only else 'CO2 + CH4 + N2O; explicit country GWP100',
                    Quantile_Interpretation='Not applicable (historical)' if dtype=='historical' else 'Sum of mapped marginal bounds; not joint GHG distribution quantiles'))
                ref=_source(source,d.Reference_Table,d.Reference_Row,d.Reference_Column);direct=np.nan
                if ref is not None:
                    if reference_factor(ref.Unit)!=reference_factor(d.Reference_Unit):raise ValueError('GHG reference unit scale differs from mapping.')
                    direct,_,_=_gas_value(ref,year,dtype,method,forecasts,REFERENCE_POLICY,years,country.Projection_Start)
                    direct*=reference_factor(ref.Unit)
                difference=value-direct
                checks.append(dict(ISO3=iso,Target_ID=d.Target_ID,Year=year,Data_Type=dtype,Method=method,Unit='MtCO2e/year',
                    Calculated_GHG=value,Reported_or_Direct_GHG=direct,CO2_Value=co2,CH4_CO2e=converted['CH4']['Value'],N2O_CO2e=converted['N2O']['Value'],
                    Difference=difference,Tolerance_Mt=d.Tolerance_Mt,Reference_Table=d.Reference_Table,Reference_Row=d.Reference_Row,
                    Status='Incomplete components' if not complete else ('Reference unavailable' if not np.isfinite(direct) else
                        ('Within tolerance' if abs(difference)<=d.Tolerance_Mt else ('Historical difference requires review' if dtype=='historical' else 'Forecast difference: independent reference')))))
    return dict(zip(TABS,[pd.DataFrame(totals),pd.DataFrame(gas_rows),pd.DataFrame(checks),defs,gas,gwp]))
