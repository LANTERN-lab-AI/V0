"""One configuration row per country, independent routing for two sectors.

An explicit sector column takes precedence. Legacy Pipeline/Sectors remains a
fallback for old workbooks and blank sector cells. Adapters receive temporary
country rows narrowed to their own sectors, never duplicate ISO3 selections.
"""
import pandas as pd

SECTORS=('LULUCF','Agriculture')
COLUMNS={s:s+'_Pipeline' for s in SECTORS}
ALLOWED={'V4','Extended','Skip'}


def pipeline_for(row,sector):
    """Resolve one sector without changing country settings."""
    if sector in COLUMNS:
        value=row.get(COLUMNS[sector],'')
        if pd.notna(value) and str(value).strip():return str(value).strip()
        sectors=row.get('Sectors',','.join(SECTORS))
        if pd.isna(sectors) or sector not in [s.strip() for s in str(sectors).split(',')]:return 'Skip'
    value=row.get('Pipeline','Skip')
    return str(value).strip() if pd.notna(value) and str(value).strip() else 'Skip'


def selections(countries,pipeline,sector=None):
    """Produce one row per country for an adapter or mapped LULUCF accounting."""
    rows=[]
    for _,row in countries.iterrows():
        chosen=[s for s in SECTORS if (sector is None or s==sector) and pipeline_for(row,s)==pipeline]
        if not chosen:continue
        result=row.to_dict();result.update(Pipeline=pipeline,Sectors=','.join(chosen))
        # A second selection of this already narrowed frame must not restore a
        # different sector merely because it was enabled in the original row.
        for s in SECTORS:result[COLUMNS[s]]=pipeline if s in chosen else 'Skip'
        if pipeline=='V4':result['Primary_Method']='Chronos2'
        rows.append(result)
    return pd.DataFrame(rows,columns=list(dict.fromkeys([*countries.columns,'Pipeline','Sectors',*COLUMNS.values()])))


def pool_countries(countries):
    return selections(countries,'V4','LULUCF')


def has_pipeline(countries,pipeline):
    return any(pipeline_for(row,s)==pipeline for _,row in countries.iterrows() for s in SECTORS)


def override(countries,mask,pipeline):
    """Country-wide command-line overrides update both explicit sector columns."""
    countries.loc[mask,'Pipeline']=pipeline
    for s in SECTORS:
        if COLUMNS[s] in countries:
            countries.loc[mask,COLUMNS[s]]=pipeline if pipeline=='Skip' else [
                pipeline if s in [v.strip() for v in str(r.get('Sectors',','.join(SECTORS))).split(',')] else 'Skip'
                for _,r in countries.loc[mask].iterrows()]
