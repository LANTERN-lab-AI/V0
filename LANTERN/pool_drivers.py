"""Forecast activity and annual stock-change/emission intensity separately.

The amount used in accounting is activity * factor. Historical implied factors
use same-year source amounts and activity, without fitting a reconciliation
residual. HWP and CH4/N2O remain direct projections by design. This is an
effective-intensity model, not a process model or an IPCC Tier upgrade.
"""
from pathlib import Path
import hashlib
import numpy as np
import pandas as pd
from model_core import BASE, RESULT, ERRORS, run_adapter
from pool_totals import finite
from pool_supplements import read_supplements, _source
from activity_math import product
from sector_routing import pool_countries,selections
from notation import zero_notation

Q=['P25','P50','P75']
KEY=['ISO3','Component_ID','Year','Method','Data_Type']
ACTIVITY_POLICY='Source_notation'
ACTIVITY_TAB='LULUCF_Activity_Factors'
MAP_TAB='LULUCF_Activity_Mapping'


def default_activity(c):
    """Explicit category selectors; soil pools use their respective soil areas."""
    if c.get('Quantity_Type','')=='Carbon_stock_change_per_area':
        return dict(Activity_Table=c.Area_Table,Activity_Row=c.Area_Row,
                    Activity_Column=c.Area_Column,Activity_Unit=c.Area_Unit,
                    Activity_Basis='Reported organic-soil area')
    table=c.Table;row=c.Input_row
    if table in ['Table4.A','Table4.B','Table4.C','Table4.D','Table4.E','Table4.F']:
        column='Area of mineral soil' if 'Mineral soils' in c.Input_column else (
            'Area of organic soil' if 'Organic soils' in c.Input_column else 'Total area')
        return dict(Activity_Table=table,Activity_Row=row,Activity_Column=column,
                    Activity_Unit='kha',Activity_Basis='Reported category/soil area')
    target=c.Target_ID.split('_')[0]
    category={'Forest':'A','Cropland':'B','Grassland':'C','Wetlands':'D','Settlements':'E','Other':'F'}
    if c.get('Kind','')=='Activity_times_CO2_EF':
        return {k:c[k] for k in ['Activity_Table','Activity_Row','Activity_Column','Activity_Unit']} | {
            'Activity_Basis':'Reported same-row activity; source activity unit retained'}
    # Additional CO2 for a land category is expressed as an effective intensity
    # per category area. "Other_CO2" lacks a physical activity in the flat source;
    # national land area is an explicit proxy, never presented as process activity.
    letter=category.get(target) if c.Target_ID!='Other_CO2' else None
    return dict(Activity_Table='Table4.'+letter if letter else 'SUM_LAND_CATEGORIES',
                Activity_Row='',Activity_Column='Total area',Activity_Unit='kha',
                Activity_Basis='Effective category-area intensity' if letter else
                    'National land-area proxy; effective intensity, not a process emission factor')


def read_activity_config(path):
    """CSV is editable in Excel; exact selectors and units are audited in output."""
    if path is None:return pd.DataFrame()
    path=Path(path)
    if not path.is_file():raise ValueError(f'Activity configuration not found: {path}')
    f=pd.read_csv(path,keep_default_na=False).fillna('')
    required={'ISO3','Component_ID','Activity_Table','Activity_Row','Activity_Column','Activity_Unit','Activity_Basis'}
    if not required<=set(f):raise ValueError(f'Activity configuration requires {sorted(required-set(f))}')
    for col in required:f[col]=f[col].astype(str).str.strip()
    f['ISO3']=f.ISO3.str.upper()
    if f.duplicated(['ISO3','Component_ID']).any():raise ValueError('Duplicate activity mapping keys.')
    return f


def _activity(source,setting,years,policy):
    """Resolve a unique activity; a composite requires all six category areas."""
    if setting['Activity_Table']=='SUM_LAND_CATEGORIES':
        records=[]
        for letter in 'ABCDEF':
            match=source.loc[source.Table.eq('Table4.'+letter)&source.Input_column.eq('Total area')&
                             source.Input_row.str.contains(r'Total ',regex=True)]
            if len(match)>1:raise ValueError('Ambiguous national land-area component.')
            if len(match)!=1:return None,'Missing category area for national land-area proxy'
            records.append(match.iloc[0])
    else:
        match=source.loc[source.Table.eq(setting['Activity_Table'])&source.Input_column.eq(setting['Activity_Column'])]
        row=setting['Activity_Row']
        match=match.loc[match.Input_row.eq(row)] if row else match.loc[match.Input_row.str.contains(r'Total ',regex=True)]
        if len(match)>1:raise ValueError('Ambiguous activity selector; specify Activity_Row explicitly.')
        if len(match)!=1:return None,'Missing activity source'
        records=[match.iloc[0]]
    for r in records:
        label='' if pd.isna(r.Unit) else str(r.Unit).strip()
        if label!=setting['Activity_Unit']:
            raise ValueError(f'Activity unit mismatch: {r.Unit!r} versus {setting["Activity_Unit"]!r}')
    rec=records[0].copy()
    for y in years:
        vals=[]
        for r in records:
            v=finite(r.get(str(y),np.nan))
            if not np.isfinite(v) and zero_notation(r.get('Notation_By_Year',{}).get(y),policy):v=0.
            vals.append(v if v>=0 else np.nan)
        rec[str(y)]=sum(vals) if all(np.isfinite(v) for v in vals) else np.nan
    rec['Driver_Source_UIDs']=';'.join(r.Series_UID for r in records)
    rec['Notation_By_Year']={}
    return rec,''


def _synthetic(record,uid,unit,variable,values,years):
    r=record.copy();r['Series_UID']=uid;r['Source_ID']=uid
    r['Variable']=variable;r['Unit']=unit;r['Table']='Calculated drivers'
    r['Input_column']=variable;r['Aggregation_Unit']=unit;r['Aggregation_Factor']=1.
    r['Additive']=False;r['GWP_Basis']='Not applicable';r['Notation_By_Year']={}
    for y,v in zip(years,values):r[str(y)]=v
    r['Numeric_Observations']=sum(np.isfinite(v) for v in values);r['Notation_Or_Text_Cells']=0
    return r


def prepare(mapping,raw,years,countries,activity_config=None):
    """Build observed driver series before the shared runner is invoked.

    Ratios are calculated for each year independently. The adapter applies each
    country's cutoff and minimum-observation rule to both driver series.
    Explicit source NO zeros may provide zero factors even at zero activity;
    numeric zero divided by zero is undefined and never silently filled.
    """
    from accounting_exclusions import validate,excluded,source_uids
    validate(mapping,raw,years,countries)
    overrides=read_activity_config(activity_config)
    active=set(pool_countries(countries).ISO3)
    defs,components,path=mapping
    supplements=read_supplements(path)
    entries=components.loc[components.ISO3.isin(active)&~excluded(components)].to_dict('records')
    if supplements is not None:entries+=supplements.loc[supplements.ISO3.isin(active)].to_dict('records')
    specs=[];drivers={};skip=source_uids(mapping,raw)
    for item in entries:
        c=pd.Series(item);iso=c.ISO3
        # HWP is deliberately retained as its existing net annual CO2 trajectory.
        if c.Target_ID=='HWP_CO2':continue
        source=raw.loc[raw.ISO3.eq(iso)]
        record=_source(source,c.Table,c.Input_row,c.Input_column,c.Expected_Unit)
        setting=default_activity(c)
        selected=overrides.loc[overrides.ISO3.eq(iso)&overrides.Component_ID.eq(c.Component_ID)] if not overrides.empty else overrides
        if not selected.empty:setting={k:selected.iloc[0][k] for k in setting}
        direct_ef=c.get('Quantity_Type','')=='Carbon_stock_change_per_area' or c.get('Kind','')=='Activity_times_CO2_EF'
        if direct_ef:
            original=default_activity(c)
            if any(setting[k]!=original[k] for k in ['Activity_Table','Activity_Row','Activity_Column','Activity_Unit']):
                raise ValueError(f'{iso}/{c.Component_ID}: reported per-activity factors must retain the denominator selectors in the pool/supplement mapping; update that mapping first.')
        # Areas/activities use one fixed rule (NO/NA/IE-only cells = 0; NE stays
        # missing: an area that was not estimated is not a zero area), so one
        # source row always yields one activity series, whatever pool uses it.
        activity,error=_activity(source,setting,years,ACTIVITY_POLICY)
        # One activity driver per resolved source row(s). Pools name the category
        # total row explicitly while supplements leave Activity_Row blank; both
        # resolve to the same row and must share one forecast (two separate
        # Chronos forecasts of the same history differ slightly).
        if activity is not None:
            signature=(iso,activity.Driver_Source_UIDs,setting['Activity_Unit'])
        else:
            signature=(iso,setting['Activity_Table'],setting['Activity_Row'],setting['Activity_Column'],setting['Activity_Unit'])
        auid='Activity:'+iso+':'+hashlib.sha256(repr(signature).encode()).hexdigest()[:16]
        fuid=f'Factor:{iso}:{c.Component_ID}'
        unit=''.join(str(c.Expected_Unit).split())
        if direct_ef:scale=1.;efunit=str(c.Expected_Unit)+'/year'
        elif unit in ['ktC','ktCO2','kt'] and setting['Activity_Unit']=='kha':
            scale=1.;efunit='t C/ha/year' if unit=='ktC' else 't CO2/ha/year'
        elif unit in ['tC','MtC','tCO2','MtCO2'] and setting['Activity_Unit']=='kha':
            scale=1000. if unit.startswith('t') else .001
            efunit='t C/ha/year' if unit.endswith('C') else 't CO2/ha/year'
        else:raise ValueError(f'{iso}/{c.Component_ID}: unsupported activity/amount units {c.Expected_Unit}/{setting["Activity_Unit"]}')
        factors=[];activities=[];zero_years=[];amount_history=[]
        for y in years:
            a=finite(activity.get(str(y),np.nan)) if activity is not None else np.nan
            v=finite(record.get(str(y),np.nan)) if record is not None else np.nan
            no=record is not None and zero_notation(record.get('Notation_By_Year',{}).get(y),c.Zero_Policy)
            if no:v=0.;zero_years.append(y)
            ef=v if direct_ef else (v/a/scale if np.isfinite(v) and a>0 else (0. if no and a==0 else np.nan))
            activities.append(a);factors.append(ef);amount_history.append(v)
        template=record if record is not None else (source.iloc[0] if not source.empty else None)
        if template is None:continue
        # Activity never reported (e.g. area NE) but a nonzero amount is: project the
        # reported amount directly instead of blocking it. Flagged in the audit.
        direct_amount=(not direct_ef and record is not None
            and not any(np.isfinite(a) and a>0 for a in activities)
            and any(np.isfinite(v) and v!=0 for v in amount_history))
        name=c.get('Component_Name','')
        if pd.isna(name) or not str(name).strip():name=c.get('Note',c.Component_ID)
        if pd.isna(name) or not str(name).strip():name=c.Component_ID
        spec=dict(ISO3=iso,Target_ID=c.Target_ID,Component_ID=c.Component_ID,
            Component_Name=str(name).strip(),Record=record,
            Activity=activity,Activity_UID=auid,Factor_UID=fuid,Activity_History=dict(zip(years,activities)),
            Factor_History=dict(zip(years,factors)),Factor_Unit=efunit,Scale=scale,Direct_EF=direct_ef,
            Zero_Years=zero_years,Amount_History=dict(zip(years,amount_history)),Direct_Amount=direct_amount,
            Zero_Policy=c.Zero_Policy,
            Error=error,**setting)
        if direct_amount:
            specs.append(spec);continue  # amount keeps its own forecast: not skipped, no drivers
        if record is not None:skip.add(record.Series_UID)
        if activity is not None:
            if auid in drivers:
                old=[drivers[auid].get(str(y),np.nan) for y in years]
                if not np.allclose(old,activities,equal_nan=True):
                    raise ValueError('Conflicting zero policies for shared activity; map a consistent activity policy.')
            else:
                drivers[auid]=_synthetic(activity,auid,setting['Activity_Unit'],'Activity::'+setting['Activity_Table']+'::'+setting['Activity_Column'],activities,years)
        drivers[fuid]=_synthetic(template,fuid,efunit,'Factor::'+c.Component_ID,factors,years)
        specs.append(spec)
    return specs,pd.DataFrame(list(drivers.values())),skip


def reconstruct(specs,years,countries,predictions,historical_only=False):
    """Emit accounting amounts and the complete history/forecast driver audit."""
    idx=predictions.set_index(['Series_UID','Year','Method'],verify_integrity=True) if not predictions.empty else None
    def predicted(uid,y):
        key=(uid,y,'Chronos2')
        return {k:finite(idx.loc[key,k]) for k in ['Value',*Q]} if idx is not None and key in idx.index else dict(Value=np.nan,**{q:np.nan for q in Q})
    rows=[];amounts=[];errors=[];activity_rows={}
    for s in specs:
        country=countries.loc[countries.ISO3.eq(s['ISO3'])].iloc[0]
        start,end=int(country.Projection_Start),int(country.Projection_End)
        # Zero (numeric 0 or a zero-notation key, incl. NE under Source_notation_NE)
        # in every pre-start year: the amount is projected as zero without needing
        # an activity forecast. Flagged in Status/Assumption.
        past=[y for y in years if y<start]
        zero_only=bool(past) and all(np.isfinite(s['Amount_History'].get(y,np.nan)) and s['Amount_History'][y]==0 for y in past)
        for y in list(y for y in years if y<start)+([] if historical_only else list(range(start,end+1))):
            historical=y<start;method='Historical' if historical else 'Chronos2'
            a=dict(Value=s['Activity_History'].get(y,np.nan),**{q:np.nan for q in Q}) if historical else predicted(s['Activity_UID'],y)
            f=dict(Value=s['Factor_History'].get(y,np.nan),**{q:np.nan for q in Q}) if historical else predicted(s['Factor_UID'],y)
            assumption=''
            if not historical and zero_only:
                f=dict(Value=0.,**{q:0. for q in Q})
                assumption='Projected zero: zero or zero-notation key (Zero_Policy '+str(s.get('Zero_Policy',''))+') in every pre-start year; activity not needed'
            p=product(a,f);valid=np.isfinite(p['Value'])
            status='Complete activity x factor' if valid else 'Unavailable: '+('; '.join(v for v in [s['Error'],
                'missing or negative activity' if not np.isfinite(a['Value']) or a['Value']<0 else '',
                'missing factor' if not np.isfinite(f['Value']) else ''] if v) or 'invalid product')
            basis='Activity x factor'
            if not historical and zero_only:
                p=dict(Value=0.,**{q:0. for q in Q});valid=True;status='Projected zero';basis='Zero: no nonzero history'
            if s.get('Direct_Amount'):
                basis='Direct projection of reported amount (activity not reported)'
                status='Reported amount; activity not reported' if historical else 'Direct projection of reported amount'
            rec=s['Record'];dtype='historical' if historical else 'forecast'
            rows.append(dict(ISO3=s['ISO3'],Country=country.Country,Target_ID=s['Target_ID'],Component_ID=s['Component_ID'],
                Component_Name=s.get('Component_Name',s['Component_ID']),
                Year=y,Data_Type=dtype,Method=method,Activity_Series_UID=s['Activity_UID'],
                Activity_Source_UIDs=s['Activity'].get('Driver_Source_UIDs','') if s['Activity'] is not None else '',
                Activity_Table=s['Activity_Table'],Activity_Row=s['Activity_Row'],Activity_Column=s['Activity_Column'],
                Activity_Unit=s['Activity_Unit'],Activity_Basis=s['Activity_Basis'],Activity_Value=a['Value'],
                **{'Activity_'+q:a[q] for q in Q},Factor_Series_UID=s['Factor_UID'],Emission_Factor=f['Value'],
                Factor_Unit=s['Factor_Unit'],**{'Factor_'+q:f[q] for q in Q},
                Factor_Basis='Reported per-activity source' if s['Direct_EF'] else 'Implied: reported annual amount / mapped activity',
                Native_Amount=p['Value']*s['Scale'],**{'Native_'+q:p[q]*s['Scale'] for q in Q},
                Native_Unit=('kt C/year' if s['Direct_EF'] and s['Activity_Unit']=='kha' else
                    ('t CO2/year' if s['Direct_EF'] else (str(rec.Unit)+'/year' if rec is not None else ''))),
                Source_Amount_UID=rec.Series_UID if rec is not None else '',
                Status=status,Assumption=assumption,Projection_Basis=basis,
                Quantile_Interpretation='Factor and activity quantiles are marginal; product bounds are interval envelopes, not calibrated quantiles'))
            # Replace the activity's original source forecast as well, so existing
            # per-area accounting and detailed area views use the same trajectory.
            if s.get('Direct_Amount'):continue  # its own direct forecast is used unchanged
            activity=s['Activity']
            if not historical and activity is not None and ';' not in activity.Driver_Source_UIDs:
                source_uid=activity.Driver_Source_UIDs
                ar={**activity[BASE].to_dict(),'Series_UID':source_uid,'Year':y,'Data_Type':dtype,'Method':method,
                    **a,'Point':a['Value'],'Aggregation_Value':a['Value']*activity.Aggregation_Factor,
                    'Projection_Start':start,'Projection_End':end}
                key=(source_uid,y,method)
                if key in activity_rows and not all((pd.isna(activity_rows[key][q]) and pd.isna(ar[q])) or activity_rows[key][q]==ar[q] for q in ['Value',*Q]):
                    raise ValueError('Conflicting activity policies produce different forecasts for one source; use consistent activity selectors/zero policies.')
                activity_rows[key]=ar
            if historical:continue
            if not valid:
                errors.append(dict(ISO3=s['ISO3'],Pipeline='V4',Series_UID=rec.Series_UID if rec is not None else s['Factor_UID'],
                    Sector='LULUCF',Variable=s['Component_ID'],Method=method,Error_Type='ActivityFactorUnavailable',
                    Message=f'{s["Target_ID"]}/{s["Component_ID"]}/{y}: {status}'))
            if rec is None:continue
            native=f if s['Direct_EF'] else {k:v*s['Scale'] for k,v in p.items()}
            # A missing activity blocks accounting, except for a pool that was zero
            # in every pre-start year (zero_only above), which is projected as zero.
            if not valid:native=dict(Value=np.nan,**{q:np.nan for q in Q})
            amounts.append({**rec[BASE].to_dict(),'Year':y,'Data_Type':dtype,'Method':method,
                **native,'Point':native['Value'],'Aggregation_Value':native['Value']*rec.Aggregation_Factor,
                'Projection_Start':start,'Projection_End':end})
    amounts+=list(activity_rows.values())
    return pd.DataFrame(amounts,columns=RESULT),pd.DataFrame(rows),pd.DataFrame(errors,columns=ERRORS)


def run(raw,years,countries,runner,mapping,activity_config=None,historical_only=False):
    """Use the existing batching, scenarios, cutoffs and inference-error handling."""
    specs,drivers,skip=prepare(mapping,raw,years,countries,activity_config)
    settings=pd.DataFrame([{k:v for k,v in s.items() if k in ['ISO3','Target_ID','Component_ID',
        'Activity_Table','Activity_Row','Activity_Column','Activity_Unit','Activity_Basis','Factor_Unit']} for s in specs])
    if historical_only:
        amounts,audit,errors=reconstruct(specs,years,countries,pd.DataFrame(columns=RESULT),True)
        return None,audit,settings
    # Source activity rows are also omitted from direct fitting and replaced with
    # the driver's forecast, ensuring a single activity trajectory in all views.
    for s in specs:
        if s['Activity'] is not None and not s.get('Direct_Amount') and ';' not in s['Activity'].Driver_Source_UIDs:
            skip.add(s['Activity'].Driver_Source_UIDs)
    combined=pd.concat([raw,drivers],ignore_index=True) if not drivers.empty else raw
    result=run_adapter(combined,years,selections(countries,'V4'),runner,skip)
    from accounting_exclusions import source_uids
    excluded_ids=source_uids(mapping,raw)
    if not result['status'].empty:
        mask=result['status'].Series_UID.isin(excluded_ids)
        result['status'].loc[mask,'Status']='Excluded from additive total; no projection'
        result['status'].loc[mask,'Methods']='Accounting_exclusion'
    amounts,audit,errors=reconstruct(specs,years,countries,result['forecasts'])
    driver_ids=set(drivers.Series_UID) if not drivers.empty else set()
    f=result['forecasts'];f=f.loc[~f.Series_UID.isin(driver_ids|set(amounts.Series_UID))]
    result['forecasts']=pd.concat([f,amounts],ignore_index=True)
    result['history']=result['history'].loc[~result['history'].Series_UID.isin(driver_ids)]
    result['errors']=pd.concat([result['errors'],errors],ignore_index=True)
    return result,audit,settings


def attach(tables,audit,settings):
    """Expose both drivers beside component emissions and in a dedicated tab."""
    if audit.empty:return
    tables[ACTIVITY_TAB]=audit;tables[MAP_TAB]=settings
    components=tables.get('LULUCF_Pool_Components',pd.DataFrame())
    if not components.empty:
        detail=audit.rename(columns={'Status':'Driver_Status','Assumption':'Driver_Assumption'}).copy()
        detail['_DriverMatched']=True
        overlap=[name for name in detail if name in components and name not in KEY]
        c=components.merge(detail,on=KEY,how='left',validate='one_to_one',suffixes=('','_Driver'))
        matched=c['_DriverMatched'].eq(True)
        for name in overlap:
            c.loc[matched,name]=c.loc[matched,name+'_Driver']
            c=c.drop(columns=name+'_Driver')
        c=c.drop(columns='_DriverMatched')
        tables['LULUCF_Pool_Components']=c
        c.loc[c.Target_ID.eq('HWP_CO2'),'Projection_Basis']='Direct annual HWP projection (permitted exception)'
    gases=tables.get('LULUCF_Gas_Totals',pd.DataFrame())
    if not gases.empty:
        gases['Projection_Basis']=np.where(gases.Table.eq('Calculated gas sum'),'Sum of category gas projections',
            'Direct native gas mass projection (permitted CH4/N2O exception)')
