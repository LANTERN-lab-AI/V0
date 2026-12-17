"""Explicit, source-preserving accounting exclusions with historical checks."""
from pathlib import Path
import numpy as np
import pandas as pd

POLICY='Reconciled_AUS_D4'

def configure(components,path):
    """Load optional exclusions beside the selected pool configuration workbook."""
    components=components.copy()
    components['Accounting_Exclusion']=''
    components['Exclusion_Reason']=''
    path=Path(path).parent/'lulucf_accounting_exclusions.csv'
    if not path.exists():return components
    settings=pd.read_csv(path,keep_default_na=False)
    required={'ISO3','Target_ID','Component_ID','Policy','Reason'}
    if not required<=set(settings):raise ValueError('Accounting exclusions: missing required columns.')
    if settings.duplicated(['ISO3','Target_ID','Component_ID']).any():
        raise ValueError('Duplicate accounting exclusions.')
    for r in settings.itertuples():
        if (r.ISO3,r.Target_ID,r.Component_ID,r.Policy)!=('AUS','Wetlands_CO2','D4',POLICY):
            raise ValueError('Only the reviewed AUS/Wetlands_CO2/D4 exclusion is supported.')
        mask=components.ISO3.eq(r.ISO3)&components.Target_ID.eq(r.Target_ID)&components.Component_ID.eq(r.Component_ID)
        if mask.sum()!=1:raise ValueError('AUS D4 exclusion must match exactly one included mapping row.')
        c=components.loc[mask].iloc[0]
        if (c.Table,c.Input_row,c.Input_column,c.Quantity_Type,''.join(c.Expected_Unit.split()))!=(
            'Table4.D','4.D. Total wetlands','Net carbon stock change in soils - Organic soils','Carbon_stock_change','ktC'):
            raise ValueError('AUS D4 exclusion source selectors do not match the reviewed mapping.')
        if not str(r.Reason).strip():raise ValueError('Accounting exclusion requires a reason.')
        components.loc[mask,['Accounting_Exclusion','Exclusion_Reason']]=[r.Policy,r.Reason]
    return components

def excluded(components):
    return components.get('Accounting_Exclusion',pd.Series('',index=components.index)).fillna('').ne('')

def validate(mapping,raw,years,countries):
    """Check every selected historical year; never use post-cutoff observations."""
    from pool_totals import conversion,finite
    from sector_routing import pool_countries
    defs,components,_=mapping
    active=pool_countries(countries)
    for c in components.loc[excluded(components)].itertuples():
        country=active.loc[active.ISO3.eq(c.ISO3)]
        if country.empty:continue
        past=[int(y) for y in years if int(y)<int(country.iloc[0].Projection_Start)]
        if not past:raise ValueError('AUS D4 exclusion requires historical reconciliation years.')
        source=raw.loc[raw.ISO3.eq(c.ISO3)]
        def match(t,r,col):
            f=source.loc[source.Table.eq(t)&source.Input_row.eq(r)&source.Input_column.eq(col)]
            if len(f)!=1:raise ValueError('AUS D4 exclusion: missing or ambiguous reconciliation source.')
            return f.iloc[0]
        original=match(c.Table,c.Input_row,c.Input_column)
        others=components.loc[components.ISO3.eq(c.ISO3)&components.Target_ID.eq(c.Target_ID)&~excluded(components)]
        expected={'Carbon stock change in living biomass - Net change',
                  'Net carbon stock change in dead organic matter','Net carbon stock change in soils - Mineral soils'}
        if len(others)!=3 or set(others.Input_column)!=expected:
            raise ValueError('AUS D4 exclusion requires the three reviewed wetlands components.')
        parts=[]
        for o in others.itertuples():
            if o.Table!=c.Table or o.Input_row!=c.Input_row or o.Quantity_Type!='Carbon_stock_change':
                raise ValueError('AUS D4 exclusion: changed wetlands component mapping.')
            r=match(o.Table,o.Input_row,o.Input_column)
            if ''.join(str(r.Unit).split())!=''.join(o.Expected_Unit.split()):
                raise ValueError('AUS D4 exclusion: component unit mismatch.')
            parts.append((r,conversion(o.Quantity_Type,o.Expected_Unit)))
        d=defs.loc[defs.ISO3.eq(c.ISO3)&defs.Target_ID.eq(c.Target_ID)].iloc[0]
        ref=match(d.Reference_Table,d.Reference_Row,d.Reference_Column)
        factor=conversion('CO2_emissions',ref.Unit)
        for y in past:
            note=original.get('Notation_By_Year',{}).get(y,'')
            if np.isfinite(finite(original.get(str(y)))) or {v.strip() for v in str(note).split(',')}!={'IE','NA','NO'}:
                raise ValueError(f'AUS D4 exclusion needs review: source notation changed in {y}.')
            values=[finite(r.get(str(y)))*f for r,f in parts]
            reported=finite(ref.get(str(y)))*factor
            if not np.isfinite([*values,reported]).all() or abs(sum(values)-reported)>float(d.Tolerance_Mt):
                raise ValueError(f'AUS D4 exclusion needs review: wetlands reconciliation failed in {y}.')

def source_uids(mapping,raw):
    result=set()
    for c in mapping[1].loc[excluded(mapping[1])].itertuples():
        m=raw.loc[raw.ISO3.eq(c.ISO3)&raw.Table.eq(c.Table)&raw.Input_row.eq(c.Input_row)&raw.Input_column.eq(c.Input_column)]
        result.update(m.Series_UID)
    return result

def audit_rows(mapping,raw,totals):
    """Excluded components stay visible, with blank amounts and original notation."""
    records=[]
    for c in mapping[1].loc[excluded(mapping[1])].itertuples():
        source=raw.loc[raw.ISO3.eq(c.ISO3)&raw.Table.eq(c.Table)&raw.Input_row.eq(c.Input_row)&raw.Input_column.eq(c.Input_column)]
        if source.empty:continue
        r=source.iloc[0]
        grid=totals.loc[totals.ISO3.eq(c.ISO3)&totals.Target_ID.eq(c.Target_ID)]
        for t in grid.itertuples():
            records.append(dict(ISO3=c.ISO3,Target_ID=c.Target_ID,Component_ID=c.Component_ID,
                Component_Name=c.Component_Name,Series_UID=r.Series_UID,Table=c.Table,
                Input_row=c.Input_row,Input_column=c.Input_column,Year=t.Year,Data_Type=t.Data_Type,
                Method=t.Method,Source_Unit=c.Expected_Unit,Quantity_Type=c.Quantity_Type,
                Source_Value=np.nan,Accounting_Input=np.nan,Value=np.nan,P25=np.nan,P50=np.nan,P75=np.nan,
                Unit='MtCO2/year',Required=False,Status='Excluded from additive total',
                Assumption=c.Exclusion_Reason,
                Source_Notation=r.get('Notation_By_Year',{}).get(int(t.Year),'') if t.Data_Type=='historical' else '',
                Accounting_Exclusion=c.Accounting_Exclusion))
    return pd.DataFrame(records)
