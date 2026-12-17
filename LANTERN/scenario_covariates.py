"""Read user-selected projection tables and align annual covariates with Chronos.

No target observations are changed. Interpolation is bounded by adjacent source
anchors; missing anchors and out-of-range years remain missing. CSV and Excel
wide tables use country codes in the first column and years across the header.
"""
from pathlib import Path
import re
import numpy as np
import pandas as pd
from model_core import flag

CONFIG_COLUMNS=['Scenario','Order','Enabled','Covariate','Future_File','History_File',
                'Sheet','Header_Row','Interpolation','Transform','Scale','History_Policy']


class CovariateError(ValueError):
    """A requested country/period cannot supply the configured model inputs."""


def read_scenarios(path, names=None):
    """Read one row per scenario/covariate, preserving explicit run order.

    Supports CSV (editable in Excel) or an XLSX 'Scenarios' sheet. Blank Covariate
    creates an unconditional baseline. All file paths are relative to Projection
    data. Missing values are errors, never implicit zero or univariate fallback.
    """
    path=Path(path).resolve()
    frame=pd.read_csv(path,encoding='utf-8-sig',keep_default_na=False) if path.suffix.lower()=='.csv' else pd.read_excel(path,sheet_name='Scenarios').fillna('')
    frame.columns=[str(c).strip() for c in frame.columns]
    required={'Scenario','Order','Enabled','Covariate','Future_File'}
    if not required<=set(frame):raise ValueError(f'Scenario config requires {sorted(required-set(frame))}')
    defaults={'History_File':'','Sheet':'','Header_Row':1,'Interpolation':'linear',
              'Transform':'identity','Scale':1.,'History_Policy':'allow_missing'}
    for key,value in defaults.items():
        if key not in frame:frame[key]=value
        frame[key]=frame[key].replace('',value)
    for key in ['Scenario','Covariate','Future_File','History_File','Sheet','Interpolation','Transform','History_Policy']:
        frame[key]=frame[key].astype(str).str.strip()
    frame['Enabled']=frame.Enabled.map(flag)
    frame=frame.loc[frame.Enabled].copy()
    if frame.empty:raise ValueError('No scenarios are enabled.')
    if frame.Scenario.eq('').any():raise ValueError('Scenario names cannot be blank.')
    frame['Order']=pd.to_numeric(frame.Order,errors='raise')
    if not np.isfinite(frame.Order).all():raise ValueError('Scenario Order must be finite.')
    frame['Header_Row']=pd.to_numeric(frame.Header_Row,errors='raise')
    if not ((frame.Header_Row>=1)&(frame.Header_Row%1==0)).all():raise ValueError('Header_Row must be a positive integer (1-based).')
    frame['Scale']=pd.to_numeric(frame.Scale,errors='raise')
    if not (np.isfinite(frame.Scale)&frame.Scale.ne(0)).all():raise ValueError('Scale must be finite and nonzero.')
    if not frame.Interpolation.isin(['linear','none']).all():raise ValueError('Interpolation must be linear or none.')
    if not frame.Transform.isin(['identity','log']).all():raise ValueError('Transform must be identity or log.')
    if not frame.History_Policy.isin(['allow_missing','require_some','require_complete']).all():raise ValueError('Invalid History_Policy.')
    orders={}
    for name,g in frame.groupby('Scenario',sort=False):
        if g.Order.nunique()!=1:raise ValueError(f'{name}: conflicting Order values.')
        order=g.Order.iloc[0]
        if order in orders:raise ValueError(f'Scenarios must have distinct Order values: {name}, {orders[order]}')
        orders[order]=name
        if g.Covariate.eq('').any() and len(g)!=1:raise ValueError(f'{name}: baseline row cannot be mixed with covariate rows.')
        if g.Covariate.duplicated().any():raise ValueError(f'{name}: duplicate covariate names.')
        for _,r in g.loc[g.Covariate.ne('')].iterrows():
            if not re.fullmatch(r'[A-Za-z][A-Za-z0-9_]*',r.Covariate) or r.Covariate in ['target','timestamp','series_uid','Year']:
                raise ValueError(f'{name}: invalid/reserved covariate name {r.Covariate}')
            if not r.Future_File:raise ValueError(f'{name}/{r.Covariate}: Future_File is required.')
    if names:
        chosen={n.strip() for n in names.split(',') if n.strip()}
        if chosen-set(frame.Scenario):raise ValueError(f'Unknown/disabled scenarios: {sorted(chosen-set(frame.Scenario))}')
        frame=frame.loc[frame.Scenario.isin(chosen)]
    return frame.sort_values('Order',kind='stable').reset_index(drop=True)


def read_wide(path,sheet='',header_row=1):
    """Parse first-column ISO3 and numeric year headers; reject duplicates/text.

    Files are never modified. An entirely missing country remains unavailable.
    Multiple measures/sheets must be selected explicitly in the configuration.
    """
    path=Path(path)
    if not path.is_file():raise ValueError(f'Covariate file not found: {path}')
    if path.suffix.lower()=='.csv':
        frame=pd.read_csv(path,encoding='utf-8-sig',header=int(header_row)-1)
    elif path.suffix.lower() in ['.xlsx','.xlsm']:
        frame=pd.read_excel(path,sheet_name=sheet or 0,header=int(header_row)-1)
    else:raise ValueError(f'Use CSV, XLSX or XLSM covariates: {path}')
    if len(frame.columns)<2:raise ValueError(f'{path.name}: expected country and year columns.')
    iso=frame.iloc[:,0].astype('string').str.strip().str.upper()
    if iso.isna().any() or iso.eq('').any():raise ValueError(f'{path.name}: blank country codes.')
    if iso.duplicated().any():raise ValueError(f'{path.name}: duplicate country codes {iso[iso.duplicated()].tolist()}')
    years={}
    for c in frame.columns[1:]:
        name=str(c).strip()
        if re.fullmatch(r'\d{4}(\.0)?',name):
            year=int(float(name))
            if year in years:raise ValueError(f'{path.name}: duplicate year {year}')
            years[year]=c
        elif re.match(r'^\d{4}\.\d+$',name):
            raise ValueError(f'{path.name}: duplicate/invalid year header {name}')
    if not years:raise ValueError(f'{path.name}: no year columns.')
    result=pd.DataFrame(index=iso.to_numpy())
    for year,c in sorted(years.items()):
        original=frame[c]
        values=pd.to_numeric(original,errors='coerce')
        invalid=original.notna()&values.isna()&original.astype(str).str.strip().ne('')
        if invalid.any():raise ValueError(f'{path.name}: non-numeric values in {year}')
        result[year]=values.to_numpy(dtype=float)
    result.index.name='ISO3'
    return result


def annual_values(table,iso,years,interpolation='linear'):
    """Return exact anchors or interpolation between adjacent finite anchors only."""
    years=np.asarray(years,dtype=int);out=np.full(len(years),np.nan)
    if iso not in table.index:return out
    anchor_years=np.asarray(table.columns,dtype=int)
    values=table.loc[iso].to_numpy(dtype=float)
    for i,year in enumerate(years):
        pos=int(np.searchsorted(anchor_years,year))
        if pos<len(anchor_years) and anchor_years[pos]==year:out[i]=values[pos]
        elif interpolation=='linear' and 0<pos<len(anchor_years):
            left,right=values[pos-1],values[pos]
            if np.isfinite(left) and np.isfinite(right):
                fraction=(year-anchor_years[pos-1])/(anchor_years[pos]-anchor_years[pos-1])
                out[i]=left+(right-left)*fraction
    return out


class ScenarioCovariates:
    """Prepared input provider for one scenario; no state is shared across scenarios."""
    def __init__(self,rows,projection_dir):
        self.rows=rows.loc[rows.Covariate.ne('')].copy()
        self.projection_dir=Path(projection_dir).resolve()
        self.metadata={};self.data={};self.coverage={};self.inputs={}
        for _,r in self.rows.iterrows():
            future=read_wide(self._path(r.Future_File),r.Sheet,r.Header_Row)
            history=read_wide(self._path(r.History_File),r.Sheet,r.Header_Row) if r.History_File else future
            self.data[r.Covariate]=(history,future)
    def _path(self,name):
        """Resolve filenames under the explicit projection-data folder."""
        path=(self.projection_dir/name).resolve()
        if not path.is_relative_to(self.projection_dir):raise ValueError('Covariate files must be inside Projection data.')
        return path
    def register(self,metadata):
        """Link source-series IDs to country/sector without altering target records."""
        self.metadata[metadata['Series_UID']]=metadata
    def prepare(self,context,start,end):
        """Build context covariates and future_df on each series' exact annual grid.

        Historical data, if supplied, are restricted to years before start. Missing
        past inputs stay NaN under allow_missing. Every future value is required.
        Raises CovariateError per series; the existing adapter isolates failures.
        """
        if self.rows.empty:return context,None
        context=context.sort_values(['series_uid','timestamp']).reset_index(drop=True).copy()
        futures=[];problems=[]
        for uid,g in context.groupby('series_uid',sort=False):
            meta=self.metadata[uid];iso=meta['ISO3']
            past_years=g.timestamp.dt.year.to_numpy();future_years=np.arange(start,end+1)
            future=pd.DataFrame({'series_uid':uid,'timestamp':pd.to_datetime([f'{y}-01-01' for y in future_years])})
            for _,r in self.rows.iterrows():
                hist,proj=self.data[r.Covariate]
                past=annual_values(hist,iso,past_years,r.Interpolation)*r.Scale
                values=annual_values(proj,iso,future_years,r.Interpolation)*r.Scale
                if r.Transform=='log':
                    with np.errstate(divide='ignore',invalid='ignore'):
                        past=np.where(past>0,np.log(past),np.nan)
                        values=np.where(values>0,np.log(values),np.nan)
                missing=future_years[~np.isfinite(values)].tolist()
                past_count=int(np.isfinite(past).sum())
                history_bad=(r.History_Policy=='require_some' and not past_count) or (r.History_Policy=='require_complete' and past_count!=len(past))
                state='Unavailable' if missing or history_bad else ('Future available; no historical covariates' if not past_count else 'Complete future coverage')
                key=(uid,r.Covariate)
                self.coverage[key]={'Series_UID':uid,'ISO3':iso,'Sector':meta['Sector'],'Variable':meta['Variable'],
                    'Covariate':r.Covariate,'Future_Start':start,'Future_End':end,
                    'Missing_Future_Years':','.join(map(str,missing)),'Historical_Values':past_count,
                    'Historical_Years':len(past),'History_Policy':r.History_Policy,'Status':state,
                    'Future_File':r.Future_File,'History_File':r.History_File,'Transform':r.Transform,'Scale':r.Scale}
                if missing:problems.append(f'{iso}/{meta["Sector"]}/{r.Covariate}: missing or invalid future years {missing}')
                if history_bad:problems.append(f'{iso}/{meta["Sector"]}/{r.Covariate}: historical coverage fails {r.History_Policy}')
                context.loc[g.index,r.Covariate]=np.where(np.isfinite(past),past,np.nan)
                future[r.Covariate]=values
                for period,grid,vs in [('Historical',past_years,past),('Future',future_years,values)]:
                    for year,value in zip(grid,vs):
                        self.inputs[(iso,r.Covariate,period,int(year))]={'ISO3':iso,'Covariate':r.Covariate,
                            'Period':period,'Year':int(year),'Value':float(value),
                            'File':r.History_File or r.Future_File if period=='Historical' else r.Future_File}
            futures.append(future)
        if problems:raise CovariateError('; '.join(problems))
        return context,pd.concat(futures,ignore_index=True)
    def coverage_table(self):
        """Return a stable coverage schema even for an unconditional baseline."""
        cols=['Series_UID','ISO3','Sector','Variable','Covariate','Future_Start','Future_End','Missing_Future_Years',
              'Historical_Values','Historical_Years','History_Policy','Status','Future_File','History_File','Transform','Scale']
        return pd.DataFrame(self.coverage.values(),columns=cols)
    def inputs_table(self):
        """Country-level transformed values used by any registered source series."""
        return pd.DataFrame(self.inputs.values(),columns=['ISO3','Covariate','Period','Year','Value','File'])
