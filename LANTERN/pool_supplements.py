"""Explicit additional CO2 sources reported outside the carbon-stock tables.

No residual is fitted. Each addition is either reported CO2 mass or the product
of same-row activity and CO2 emission factor. Native source units disambiguate
repeated CO2 column labels in the flattened biomass-burning input. Missing and
NE entries remain unavailable; reported NO zeros require an explicit policy.
"""
from pathlib import Path
import numpy as np
import pandas as pd
from model_core import table
from gas_totals import _gas_value
from activity_math import product
from notation import ZERO_POLICIES

SHEET='LULUCF_CO2_Supplements'
AUDIT='LULUCF_CO2_Supplement_Map'
Q=['P25','P50','P75']


def read_supplements(path):
    with pd.ExcelFile(path) as book:
        if SHEET not in book.sheet_names:return None
    frame=table(path,SHEET,{'ISO3','Target_ID','Component_ID','Kind','Table','Input_row','Input_column','Expected_Unit','Zero_Policy'})
    for col in frame:
        values=frame[col].astype(object);frame[col]=values.where(values.notna(),'').map(str).str.strip()
    if frame.duplicated(['ISO3','Component_ID']).any():raise ValueError('Duplicate supplemental CO2 component IDs.')
    if frame.duplicated(['ISO3','Table','Input_row','Input_column','Expected_Unit']).any():raise ValueError('Duplicate supplemental CO2 source.')
    if not frame.Kind.isin(['Reported_CO2','Activity_times_CO2_EF']).all():raise ValueError('Unsupported supplemental CO2 quantity.')
    if not frame.Zero_Policy.isin(ZERO_POLICIES).all():raise ValueError('Invalid supplemental zero policy.')
    for _,r in frame.iterrows():
        if r.Input_column!='CO2':raise ValueError('Supplement must explicitly select a CO2 column.')
        if r.Kind=='Reported_CO2' and r.Expected_Unit not in ['kt CO2','kt']:raise ValueError('Reported supplemental CO2 must be kt CO2 (or a CO2 column labelled kt).')
        if r.Kind=='Activity_times_CO2_EF' and (r.Expected_Unit!='t/activity data unit' or not r.Activity_Table or not r.Activity_Row or not r.Activity_Column):raise ValueError('Burning CO2 requires explicit activity and t/activity data unit EF selectors.')
        if r.Kind=='Activity_times_CO2_EF' and (r.Activity_Table!=r.Table or r.Activity_Row!=r.Input_row):raise ValueError('Burning activity and emission factor must use the same reporting row.')
    return frame


def _source(raw,table_name,row,column,unit=None):
    match=raw.loc[raw.Table.eq(table_name)&raw.Input_row.eq(row)&raw.Input_column.eq(column)]
    if unit is not None:
        label=match.Unit.map(lambda v:'' if pd.isna(v) else str(v).strip())
        match=match.loc[label.eq(unit)]
    if len(match)>1:raise ValueError(f'Duplicate supplementary source: {table_name}/{row}/{column}/{unit}')
    return match.iloc[0] if len(match)==1 else None


def apply_supplements(tables,mapping,raw,years,forecasts,countries):
    """Add declared supplementary CO2 and rebuild dependent target totals."""
    defs,components,path=mapping;settings=read_supplements(path)
    if settings is None:return tables
    keys=set(zip(defs.ISO3,defs.Target_ID))
    if any((r.ISO3,r.Target_ID) not in keys for _,r in settings.iterrows()):raise ValueError('Supplement refers to an undefined pool target.')
    if set(zip(settings.ISO3,settings.Component_ID))&set(zip(components.ISO3,components.Component_ID)):raise ValueError('Supplement/pool component ID collision.')
    result={name:frame.copy() for name,frame in tables.items()}
    totals=result['LULUCF_Pool_Totals'];audit=[]
    for index,t in totals.iterrows():
        selected=settings.loc[settings.ISO3.eq(t.ISO3)&settings.Target_ID.eq(t.Target_ID)]
        if selected.empty:continue
        country=countries.loc[countries.ISO3.eq(t.ISO3)].iloc[0];source=raw.loc[raw.ISO3.eq(t.ISO3)]
        for _,s in selected.iterrows():
            record=_source(source,s.Table,s.Input_row,s.Input_column,s.Expected_Unit)
            value,qs,assumption=_gas_value(record,int(t.Year),t.Data_Type,t.Method,forecasts,s.Zero_Policy,years,country.Projection_Start)
            original=value;activity=np.nan;activity_record=None
            factor=.001 if s.Kind=='Reported_CO2' else 1e-6
            if s.Kind=='Activity_times_CO2_EF':
                activity_record=_source(source,s.Activity_Table,s.Activity_Row,s.Activity_Column,s.Activity_Unit)
                activity,aq,aa=_gas_value(activity_record,int(t.Year),t.Data_Type,t.Method,forecasts,s.Zero_Policy,years,country.Projection_Start)
                assumption='; '.join(a for a in [assumption,aa] if a)
                # Same-row activity units cancel the stated EF denominator.
                # No physical unit is invented where the flattened input omits it.
                combined=product({'Value':activity,**aq},{'Value':value,**qs})
                value=combined['Value'];qs={q:combined[q] for q in Q}
            converted=value*factor;bounds={q:qs[q]*factor for q in Q}
            totals.at[index,'Value']+=converted
            for q in Q:totals.at[index,q]+=bounds[q]
            if not np.isfinite(converted):totals.at[index,'Coverage_Status']=str(totals.at[index,'Coverage_Status'])+f'; unavailable supplement {s.Component_ID}'
            if assumption:
                old=totals.at[index,'Zero_Assumption_Components']
                totals.at[index,'Zero_Assumption_Components']=','.join(v for v in [str(old) if pd.notna(old) else '',s.Component_ID] if v)
            audit.append(dict(ISO3=t.ISO3,Target_ID=t.Target_ID,Component_ID=s.Component_ID,Component_Name=s.Note,
                Series_UID=record.Series_UID if record is not None else '',Table=s.Table,Input_row=s.Input_row,Input_column=s.Input_column,
                Year=t.Year,Data_Type=t.Data_Type,Method=t.Method,Source_Unit=s.Expected_Unit,Quantity_Type=s.Kind,
                Source_Value=original,Activity_Series_UID=activity_record.Series_UID if activity_record is not None else '',Activity_Value=activity,
                Activity_Unit=s.Activity_Unit if s.Kind=='Activity_times_CO2_EF' else '',Accounting_Input=value,Conversion_Factor=factor,
                Unit='MtCO2/year',Value=converted,**bounds,Required=True,Status='Complete' if np.isfinite(converted) else 'Unavailable supplemental CO2',Assumption=assumption))
    # Rebuild parent targets, never add reported parent totals to mapped children.
    for _,d in defs.iterrows():
        deps=[v.strip() for v in d.Inputs.split(',') if v.strip()]
        if not deps:continue
        for index,t in totals.loc[totals.ISO3.eq(d.ISO3)&totals.Target_ID.eq(d.Target_ID)].iterrows():
            child=totals.loc[totals.ISO3.eq(t.ISO3)&totals.Target_ID.isin(deps)&totals.Year.eq(t.Year)&totals.Method.eq(t.Method)]
            complete=len(child)==len(deps) and np.isfinite(pd.to_numeric(child.Value,errors='coerce')).all()
            for col in ['Value',*Q]:totals.at[index,col]=child[col].sum(min_count=len(deps)) if complete else np.nan
            totals.at[index,'Coverage_Status']='Complete mapped components and supplemental CO2' if complete else 'Unavailable: missing '+','.join(child.loc[child.Value.isna(),'Target_ID'])
            totals.at[index,'Zero_Assumption_Components']=','.join(v for v in child.Zero_Assumption_Components.fillna('').astype(str) if v)
    comparison=result['LULUCF_Reconciliation']
    lookup=totals.set_index(['ISO3','Target_ID','Year','Method'])
    for index,c in comparison.iterrows():
        t=lookup.loc[(c.ISO3,c.Target_ID,c.Year,c.Method)];value=t.Value;difference=value-c.Direct_CO2
        comparison.at[index,'Calculated_CO2']=value;comparison.at[index,'Difference']=difference
        comparison.at[index,'Status']='Incomplete components' if not np.isfinite(value) else ('Direct reference unavailable' if not np.isfinite(c.Direct_CO2) else ('Within tolerance' if abs(difference)<=c.Tolerance_Mt else 'Difference requires review'))
    result['LULUCF_Pool_Components']=pd.concat([result['LULUCF_Pool_Components'],pd.DataFrame(audit)],ignore_index=True)
    result[AUDIT]=settings
    return result
