"""Shared configuration, data contracts and numerical forecasting utilities.

Both adapters use these utilities, but each loads its own configured source.
BASE describes a source series; RESULT describes one series/method/year value;
ERRORS describes a failed or omitted method. Pandas DataFrames carry these
schemas between modules. Missing or non-numeric inventory cells become NaN,
never zero. Source workbooks remain unchanged.

The country start year controls the training cutoff. Later source observations
are retained in the full source audit, but excluded from fitting and from that
country's selected historical trajectory. See CODE_GUIDE.md for equations."""
from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
import logging
import re
import numpy as np
import pandas as pd
from sector_routing import SECTORS,COLUMNS,ALLOWED,pipeline_for

LOG = logging.getLogger(__name__)
# Method labels must match the country workbook flags and regional scenario names.
METHODS = ['Chronos2', 'Linear_trend', 'Drift_trend', 'Mean_last_5_years',
           'Mean_last_10_years', 'Moving_average_10_years',
           'Last_observation_carried_forward', 'CAGR_trend_positive_only']
# Shared table contracts: series provenance, annual values, then method errors.
BASE = ['Series_UID','Source_ID','ISO3','Country','Pipeline','Source_File','Source_Excel_Row',
        'Sector','Variable','Table','Input_row','Input_column','Unit','GWP_Basis',
        'Aggregation_Unit','Aggregation_Factor','Additive']
RESULT = BASE + ['Year','Data_Type','Method','Value','P25','P50','P75','Point',
                 'Aggregation_Value','Projection_Start','Projection_End']
ERRORS = ['ISO3','Pipeline','Series_UID','Method','Error_Type','Message','Sector','Variable']


def flag(value):
    """Convert an Excel switch to a Python bool.

    Accept native booleans and common TRUE/FALSE, yes/no and 1/0 spellings. Empty
    cells mean False. Reject unfamiliar text instead of silently enabling a method."""
    if isinstance(value, (bool, np.bool_)): return bool(value)
    if pd.isna(value): return False
    if str(value).strip().lower() in {'true','yes','1','y'}: return True
    if str(value).strip().lower() in {'false','no','0','n',''}: return False
    raise ValueError(f'Expected TRUE/FALSE, got {value!r}')


def table(path, sheet, required):
    """Locate a configuration table header within the first 12 Excel rows.

    Args:
        path: Workbook path.
        sheet: Worksheet name.
        required: Set of column labels that must appear together on the header row.
    Returns:
        DataFrame with stripped column labels and wholly empty required rows removed.
    Raises:
        ValueError: No matching header row found.

    This allows title/instruction rows above configuration tables. Source datasets
    use their explicitly configured Header_Row instead of this header search."""
    preview = pd.read_excel(path, sheet_name=sheet, header=None, nrows=12)
    for i, row in preview.iterrows():
        if required <= set(str(v).strip() for v in row.dropna()):
            df = pd.read_excel(path, sheet_name=sheet, header=int(i))
            df.columns = [str(c).strip() for c in df.columns]
            return df.dropna(subset=list(required), how='all')
    raise ValueError(f'{sheet}: could not find headers {sorted(required)}')


@dataclass
class Config:
    """Validated in-memory settings and the absolute configuration workbook path.

    countries holds routing/method/year choices; datasets holds input locations;
    regions holds regional scenarios; members holds region-to-ISO3 membership.
    These DataFrames can be adjusted for a test run without editing Excel."""
    path: Path
    countries: pd.DataFrame
    datasets: pd.DataFrame
    regions: pd.DataFrame
    members: pd.DataFrame


def read_config(path):
    """Read and validate the four operational configuration worksheets.

    Args:
        path: country_config.xlsx or another workbook with the same table schemas.
    Returns:
        Config with normalized ISO3 codes and boolean method/region switches.
    Raises:
        ValueError: Duplicate choices, invalid years/pipelines/methods, missing
            columns, unknown region members or missing dataset settings.

    Methods and Instructions are explanatory worksheets, not read here. Skip rows
    need no valid forecast range. V4 always selects Chronos2; Extended uses enabled
    method columns. Primary_Method must be enabled for active Extended sectors.
    Explicit sector selectors override the legacy Pipeline/Sectors route. Validation
    does not modify the configuration workbook or verify raw source series yet."""
    path = Path(path).resolve()
    countries = table(path,'Countries',{'ISO3','Projection_Start','Projection_End'})
    datasets = table(path,'Datasets',{'Pipeline','File','Sheet','Header_Row','History_Cap'})
    regions = table(path,'Regions',{'Region','Method','Start_Year','End_Year','Enabled'})
    members = table(path,'Region_Members',{'Region','ISO3'})
    countries = countries.loc[countries.ISO3.notna()].copy()
    countries['ISO3'] = countries.ISO3.astype(str).str.strip().str.upper()
    if 'Pipeline' not in countries:
        if not set(COLUMNS.values())<=set(countries):raise ValueError('Countries: provide both LULUCF_Pipeline and Agriculture_Pipeline, or legacy Pipeline.')
        countries['Pipeline']='Skip' # Compatibility field; explicit columns govern routing.
    countries['GWP_Override'] = countries.get('GWP_Override',pd.Series('',index=countries.index)).fillna('').astype(str)
    if 'Sectors' not in countries and set(COLUMNS.values())<=set(countries):countries['Sectors']=','.join(SECTORS)
    if countries.ISO3.duplicated().any(): raise ValueError('Countries: duplicate ISO3 selections.')
    if datasets.Pipeline.duplicated().any(): raise ValueError('Datasets: duplicate pipeline settings.')
    required = set(METHODS + ['Primary_Method','Sectors','Min_Observations','Country'])
    if not required <= set(countries): raise ValueError(f'Countries missing columns: {required-set(countries)}')
    for column in METHODS:
        countries[column] = countries[column].map(flag)
    # Routing determines the allowed methods; V4 deliberately stays Chronos-only.
    for idx, row in countries.iterrows():
        routes={s:pipeline_for(row,s) for s in SECTORS}
        for s,p in routes.items():
            if p not in ALLOWED:raise ValueError(f'{row.ISO3}: invalid {COLUMNS[s]}: {p!r}. Use V4, Extended or Skip.')
        active=set(routes.values())-{'Skip'}
        if not active:continue
        for column in ['Projection_Start','Projection_End','Min_Observations']:
            if pd.isna(row[column]) or float(row[column]) != int(row[column]):
                raise ValueError(f'{row.ISO3}: {column} must be an integer.')
        if int(row.Projection_Start)<1991 or int(row.Projection_End)<int(row.Projection_Start):
            raise ValueError(f'{row.ISO3}: invalid projection year range.')
        if int(row.Min_Observations)<2: raise ValueError(f'{row.ISO3}: at least 2 observations required.')
        if 'Extended' in active:
            selected=[m for m in METHODS if row[m]]
            if not selected:raise ValueError(f'{row.ISO3}: select at least one Extended projection method.')
            if row.Primary_Method not in selected:raise ValueError(f'{row.ISO3}: Primary_Method must be enabled for Extended.')
        elif not any(c in countries for c in COLUMNS.values()) and row.Primary_Method!='Chronos2':
            raise ValueError(f'{row.ISO3}: Primary_Method must be Chronos2 for legacy V4 routing.')
        if not active<=set(datasets.Pipeline):raise ValueError(f'{row.ISO3}: missing dataset setting for {sorted(active-set(datasets.Pipeline))}.')
    for _, row in datasets.iterrows():
        if row.Pipeline not in {'V4','Extended'}: raise ValueError('Datasets: invalid Pipeline.')
        if int(row.Header_Row)<1: raise ValueError('Datasets: Header_Row is 1-based and must be positive.')
    # Region membership must be unique and reference known configuration codes.
    members = members.dropna(subset=['Region','ISO3']).copy()
    members['Region'] = members.Region.astype(str).str.strip()
    members['ISO3'] = members.ISO3.astype(str).str.strip().str.upper()
    if members.duplicated(['Region','ISO3']).any(): raise ValueError('Region_Members: duplicate members.')
    if not set(members.ISO3) <= set(countries.ISO3): raise ValueError('Region_Members has ISO3 codes absent from Countries.')
    regions['Enabled'] = regions.Enabled.map(flag)
    if regions.duplicated(['Region','Method']).any(): raise ValueError('Regions: duplicate region/method definitions.')
    for _, row in regions.loc[regions.Enabled].iterrows():
        if row.Method not in METHODS+['Selected']: raise ValueError(f'{row.Region}: invalid regional method.')
        if int(row.End_Year)<int(row.Start_Year): raise ValueError(f'{row.Region}: invalid years.')
        if row.Region not in set(members.Region): raise ValueError(f'{row.Region}: no members defined.')
    return Config(path,countries,datasets,regions,members)


def resolve_dataset(config, pipeline):
    """Resolve one pipeline's configured input path and return its settings row.

    Relative File paths start at config.path.parent. Absolute paths and ~ expansion
    are supported. Raises FileNotFoundError if the resolved file does not exist."""
    record = config.datasets.loc[config.datasets.Pipeline==pipeline].iloc[0]
    path = Path(str(record.File)).expanduser()
    if not path.is_absolute(): path = config.path.parent/path
    if not path.is_file(): raise FileNotFoundError(f'{pipeline} dataset missing: {path.resolve()}')
    return path.resolve(), record


def aggregation_unit(unit):
    """Describe safe aggregation units without changing source values.

    Returns:
        Tuple (normalized_unit, multiplicative_factor, additive).

    Recognized kt CO2e values scale by 0.001 to MtCO2e; Tg CO2e equals MtCO2e.
    Individual gas masses remain gas-specific. Listed area/nitrogen totals retain
    their original unit. Unknown units, densities and emission factors are marked
    non-additive. No GWP or gas-to-CO2e conversion is inferred here; the factor is
    used only when constructing Aggregation_Value, leaving Value in source units."""
    text = str(unit).strip()
    clean = re.sub(r'\s+','',text).replace('₂','2').replace('₄','4').replace('–','-')
    if clean in {'MtCO2e','MtCO2eq','TgCO2e','TgCO2eq'}: return 'MtCO2e',1.,True
    if clean in {'ktCO2e','ktCO2eq'}: return 'MtCO2e',.001,True
    for gas in ['CO2','CH4','N2O','NOx','CO','NMVOC','C']:
        if clean==f'kt{gas}': return f'Mt{gas}',.001,True
        if clean==f'Mt{gas}': return clean,1.,True
    if clean in {'kha','ha','ktN','tN/year'}: return text,1.,True
    return text,1.,False  # Intensities, factors, densities and unknown units are not summed.


def load_source(config,pipeline):
    """Load one dataset and normalize its historical series and metadata.

    Args:
        config: Validated Config.
        pipeline: V4 or Extended.
    Returns:
        (raw, years): Normalized wide DataFrame and sorted historical integer years.
    Raises:
        ValueError: Missing schema columns, no historical columns or infinite values.

    Header_Row is 1-based in Excel. Only plain year labels from 1990 through
    History_Cap are accepted; suffixed NDC/scenario columns are excluded. Extended
    keeps LULUCF and Agriculture totals, excluding overlapping AFOLU totals. V4
    retains detailed categories, with its exact total LULUCF GHG row mapped to the
    shared LULUCF_Total_GHG variable. Other detailed variables stay distinct.

    Series_UID uses pipeline plus the original Excel row, because source IDs may
    repeat. Source_ID keeps the original ID separately. Notation/text cells become
    NaN for fitting; their counts are audited. Neither source workbook is edited."""
    path, setting = resolve_dataset(config,pipeline)
    # keep_default_na=False: pandas would otherwise turn the reporting notation
    # key 'NA' (not applicable) into a blank, losing it from Notation_By_Year.
    # Empty cells are still read as missing.
    raw = pd.read_excel(path,sheet_name=str(setting.Sheet),header=int(setting.Header_Row)-1,
                        keep_default_na=False,na_values=[''])
    raw.columns = [str(int(float(str(c)))) if re.fullmatch(r'\d{4}(?:\.0)?',str(c))
                   else ' '.join(str(c).split()) for c in raw]
    required = {'ISO3 code','Sector','Unit'}
    if pipeline=='V4': required |= {'ID','Table','Input_row','Input_column'}
    if not required <= set(raw): raise ValueError(f'{pipeline}: missing columns {required-set(raw)}')
    # Capture row positions BEFORE filtering, so exported provenance matches Excel.
    raw['Source_Excel_Row'] = np.arange(int(setting.Header_Row)+1,int(setting.Header_Row)+1+len(raw))
    raw = raw.loc[raw['ISO3 code'].notna() & raw.Sector.notna()].copy()
    if pipeline=='V4': raw = raw.loc[raw.ID.notna()].copy()
    if pipeline=='Extended': raw = raw.loc[raw.Sector.astype(str).str.strip().isin(['LULUCF','Agriculture'])].copy()
    # Plain historical headers only: avoid treating NDC/scenario columns as training data.
    cap = int(setting.History_Cap) if pd.notna(setting.History_Cap) else 9999
    years = [int(c) for c in raw if re.fullmatch(r'\d{4}(?:\.0)?',c) and 1990<=int(float(c))<=cap]
    # Both supplied files have integer year headers normalized to plain strings.
    years = sorted(set(years))
    excluded_years=sorted(int(c) for c in raw if re.fullmatch(r'\d{4}',c) and int(c)>cap)
    if excluded_years:
        LOG.warning('%s: History_Cap=%s excludes source years %s from training. '
                    'Raise History_Cap to include these observations.',pipeline,cap,excluded_years)
    if not years: raise ValueError(f'{pipeline}: no historical year columns.')
    raw['ISO3'] = raw['ISO3 code'].astype(str).str.strip().str.upper()
    raw['Sector'] = raw.Sector.astype(str).str.strip()
    raw['Pipeline'],raw['Source_File'] = pipeline,path.name
    raw['Series_UID'] = raw.Source_Excel_Row.map(lambda n:f'{pipeline}:ROW_{int(n):06d}')
    raw['Source_ID'] = raw.ID.fillna('').astype(str) if 'ID' in raw else ''
    raw['Country'] = raw.Country if 'Country' in raw else raw.ISO3
    names = config.countries.set_index('ISO3').Country
    raw['Country'] = raw.ISO3.map(names).fillna(raw.Country)
    for col in ['Table','Input_row','Input_column']:
        raw[col] = raw[col].fillna('').astype(str).str.strip() if col in raw else ''
    raw['GWP_Basis'] = raw.AR.fillna('Unknown').astype(str).str.strip() if 'AR' in raw else 'Unknown'
    normalized = raw.Unit.map(aggregation_unit)
    raw['Aggregation_Unit'] = [r[0] for r in normalized]
    raw['Aggregation_Factor'] = [r[1] for r in normalized]
    raw['Additive'] = [r[2] for r in normalized]
    # GWP conventions apply to CO2-equivalent values, not individual gas masses.
    raw.loc[raw.Aggregation_Unit!='MtCO2e','GWP_Basis'] = 'Not applicable'
    # Match only equivalent sector totals across sources; keep detailed V4 categories distinct.
    if pipeline=='Extended':
        raw['Variable'] = raw.Sector.map({'LULUCF':'LULUCF_Total_GHG','Agriculture':'Agriculture_Total_GHG'})
    else:
        raw['Variable'] = raw.apply(lambda r:'V4::'+r.Table+'::'+r.Input_row+'::'+r.Input_column,axis=1)
        total = raw.Table.eq('Table4') & raw.Input_row.eq('4. Total LULUCF') & raw.Input_column.eq('Total GHG emissions/removals')
        raw.loc[total,'Variable'] = 'LULUCF_Total_GHG'
    original = raw[[str(y) for y in years]].copy()
    # Preserve notation counts while converting notation/text to missing numeric observations.
    numeric = original.apply(pd.to_numeric,errors='coerce').astype(float)
    if np.isinf(numeric.to_numpy()).any(): raise ValueError(f'{pipeline}: infinite historical values.')
    # Preserve notation evidence for explicitly configured pool accounting rules.
    if pipeline=='V4':
        raw['Notation_By_Year']=[{int(y):str(v).strip() for y,v,missing in zip(years,values,mask)
            if missing and pd.notna(v)} for values,mask in zip(original.to_numpy(),numeric.isna().to_numpy())]
    raw[[str(y) for y in years]] = numeric
    raw['Numeric_Observations'] = numeric.notna().sum(axis=1)
    raw['Notation_Or_Text_Cells'] = (original.notna() & numeric.isna()).sum(axis=1)
    return raw.reset_index(drop=True), years


def source_history(raw,years):
    """Convert all numeric source series to the shared long RESULT schema.

    Args:
        raw: Normalized wide source rows from load_source.
        years: Historical columns to unpivot.
    Returns:
        One row per source series/year, including NaN years within usable series.

    This full-source archive is independent of country selection and training
    cutoffs. It excludes wholly non-numeric series; Source_Status still audits them.
    There is no method-specific uncertainty for observed historical values."""
    usable = raw.loc[raw.Numeric_Observations>0]
    long = usable[BASE+[str(y) for y in years]].melt(id_vars=BASE,var_name='Year',value_name='Value')
    long.Year = long.Year.astype(int)
    long['Data_Type'],long['Method'] = 'historical','Historical'
    for col in ['P25','P50','P75','Point','Projection_Start','Projection_End']: long[col]=np.nan
    long['Aggregation_Value'] = long.Value*long.Aggregation_Factor
    return long[RESULT]


def stats_values(observed,start,end,methods):
    """Calculate selected deterministic methods from pre-start observations.

    Args:
        observed: Series indexed by calendar year, including missing values.
            Must contain at least one finite value; run_adapter enforces eligibility.
        start, end: Inclusive forecast years, after the training period.
        methods: Statistical names only, excluding Chronos2.
    Returns:
        List of (year, method, value) tuples; invalid/non-finite results become NaN.

    Linear_trend fits ordinary least squares against actual calendar years. Drift
    uses the first and last finite observations. Fixed means use the calendar
    windows immediately before start, skipping missing cells. The moving mean
    recursively uses the previous ten calendar years, including earlier forecasts.
    LOCF holds the last finite value. CAGR requires every finite value to be positive
    and uses the first/last observation year span. Negative sinks are not clipped.
    These are alternative trajectories, not policy or physical-constraint models."""
    valid = observed.dropna()
    x,v = valid.index.to_numpy(dtype=float),valid.to_numpy(dtype=float)
    first,last = int(x[0]),int(x[-1])
    duration=last-first
    # Regress against elapsed calendar years, not positions in a list of available cells.
    slope,intercept=np.polyfit(x-first,v,1) if duration else (0.,float(v[-1]))
    drift=(v[-1]-v[0])/duration if duration else 0.
    growth=(v[-1]/v[0])**(1./duration) if duration and (v>0).all() else np.nan
    # Recursive forecasts enter subsequent ten-year windows; missing cells are skipped.
    recursive=observed.loc[:last].to_dict()
    for year in range(last+1,end+1):
        finite=[recursive.get(y,np.nan) for y in range(year-10,year)]
        finite=[z for z in finite if np.isfinite(z)]
        recursive[year]=float(np.mean(finite)) if finite else np.nan
    # Fixed means use windows before the requested start, even if recent observations are missing.
    mean5=observed.loc[start-5:start-1].mean()
    mean10=observed.loc[start-10:start-1].mean()
    result=[]
    for year in range(start,end+1):
        with np.errstate(over='ignore',invalid='ignore'):
            cagr=v[-1]*np.power(growth,year-last) if np.isfinite(growth) else np.nan
        options={'Mean_last_5_years':mean5,'Mean_last_10_years':mean10,
                 'Moving_average_10_years':recursive[year],
                 'Last_observation_carried_forward':v[-1],
                 'Linear_trend':intercept+slope*(year-first),
                 'Drift_trend':v[-1]+drift*(year-last),'CAGR_trend_positive_only':cagr}
        for method in methods:
            value=options[method]
            result.append((year,method,float(value) if np.isfinite(value) else np.nan))
    return result


class ChronosRunner:
    """Lazily load and reuse one Chronos2 model across independent series contexts.

    An injected compatible pipeline allows tests to exercise integration without
    downloading model weights. A cached loading error prevents repeated downloads
    after a dependency/device/loading failure. Sharing weights does not concatenate
    V4 and Extended observations into a single country time series."""
    def __init__(self,device='auto',pipeline=None,disabled=False):
        """Store the requested device, optional injected model and omission flag.

        Construction does not import torch or chronos and does not load model weights."""
        self.device,self.pipeline,self.disabled=device,pipeline,disabled
        self.load_error=None
        self.covariates=None
        self.precision_adjustments=[]

    def get(self):
        """Return the cached model, loading it on first use if needed.

        auto uses CUDA when torch reports it available, otherwise CPU; this code does
        not automatically select Apple's MPS device. disabled raises an omission error.
        Dependency/loading errors are cached, then handled at the series adapter level."""
        if self.disabled: raise RuntimeError('Chronos2 omitted by --statistical-only.')
        if self.load_error: raise RuntimeError(self.load_error)
        if self.pipeline is None:
            try:
                import torch
                from chronos import Chronos2Pipeline
                device=self.device
                if device=='auto':device='cuda' if torch.cuda.is_available() else 'cpu'
                if device not in {'cpu','cuda'}:raise ValueError('Device must be auto, cpu or cuda.')
                self.pipeline=Chronos2Pipeline.from_pretrained('amazon/chronos-2',device_map=device)
            except Exception as exc:
                self.load_error=f'{type(exc).__name__}: {exc}'
                raise
        return self.pipeline

    def predict(self,context,start,end):
        """Forecast a batch and validate Chronos' returned schema and year alignment.

        Args:
            context: Long DataFrame with series_uid, timestamp and target columns.
            start, end: Inclusive horizon shared by every series in this batch.
        Returns:
            Chronos DataFrame with normalized P25/P50/P75/Point columns and integer Year.
        Raises:
            ValueError: Missing/duplicate columns, dropped series, misaligned years,
                non-finite values or crossed quantiles.

        Request marginal 25th/50th/75th percentiles. If no separate point prediction is
        returned, use P50 as Point. The comparison trajectory uses P50; legacy export
        views keep Point. These checks validate structure, not empirical calibration."""
        extra={}
        if self.disabled:self.get()
        if self.covariates is not None:
            context,future=self.covariates.prepare(context,start,end)
            if future is not None:extra['future_df']=future
        raw=self.get().predict_df(context,prediction_length=end-start+1,
             quantile_levels=[.25,.5,.75],id_column='series_uid',timestamp_column='timestamp',
             target='target',batch_size=256,validate_inputs=True,**extra)
        # Normalize quantile labels returned by compatible Chronos versions.
        aliases={'0.25':'P25','0.5':'P50','0.75':'P75','q0.25':'P25','q0.5':'P50','q0.75':'P75',
                 'p25':'P25','p50':'P50','p75':'P75','predictions':'Point'}
        raw=raw.rename(columns={c:aliases.get(str(c),c) for c in raw}).reset_index(drop=True)
        required={'series_uid','timestamp','P25','P50','P75'}
        if not required<=set(raw):raise ValueError(f'Chronos missing columns: {required-set(raw)}')
        if raw.columns.duplicated().any():raise ValueError('Duplicate forecast columns.')
        if 'Point' not in raw:raw['Point']=raw.P50
        raw['Year']=pd.to_datetime(raw.timestamp).dt.year
        for uid,g in raw.groupby('series_uid'):
            if len(g)!=end-start+1 or set(g.Year)!=set(range(start,end+1)):
                raise ValueError(f'{uid}: Chronos returned misaligned years.')
        if set(raw.series_uid)!=set(context.series_uid):raise ValueError('Chronos dropped a requested series.')
        if not np.isfinite(raw[['P25','P50','P75','Point']].to_numpy(dtype=float)).all():
            raise ValueError('Chronos returned non-finite values.')
        # Float32 inference can cross nearly identical quantiles by a few ULPs,
        # especially for constant activity/factor series. Reject material errors
        # before making only bounded, auditable precision adjustments.
        scale=raw[['P25','P50','P75']].abs().max(axis=1)
        tolerance=1e-7+1e-6*scale
        crossed=(raw.P25-raw.P50>tolerance)|(raw.P50-raw.P75>tolerance)
        if crossed.any():
            # Preserve the rejected values in Model_Errors instead of losing the evidence.
            details=[]
            for row in raw.loc[crossed].itertuples(index=False):
                details.append(f'{row.series_uid}: Year={int(row.Year)}, '
                    f'P25={float(row.P25)!r}, P50={float(row.P50)!r}, P75={float(row.P75)!r}, '
                    f'P25-P50={float(row.P25-row.P50)!r}, P50-P75={float(row.P50-row.P75)!r}')
            raise ValueError('Chronos returned crossed quantiles. Rejected rows: '+'; '.join(details))
        original=raw[['P25','P50','P75','Point']].copy()
        raw['P25']=np.minimum(raw.P25,raw.P50)
        raw['P75']=np.maximum(raw.P75,raw.P50)
        # Only synthetic activity targets carry a declared nonnegative domain.
        # Tiny negative numerical noise is normalized; meaningful negatives are
        # retained and remain unavailable under the activity-product checks.
        activity=raw.series_uid.astype(str).str.startswith('Activity:')
        for col in ['P25','P50','P75','Point']:
            tiny=activity&raw[col].lt(0)&raw[col].ge(-1e-7)
            raw.loc[tiny,col]=0.
        changed=raw[['P25','P50','P75','Point']].ne(original).any(axis=1)
        for index in raw.index[changed]:
            row=raw.loc[index];old=original.loc[index]
            reason=[]
            if old.P25>old.P50 or old.P50>old.P75:reason.append('Quantile crossing within numerical tolerance')
            if activity.loc[index] and any(old[c]<0 and row[c]==0 for c in original):
                reason.append('Tiny negative activity normalized to zero')
            self.precision_adjustments.append(dict(Series_UID=row.series_uid,Year=int(row.Year),
                **{'Original_'+c:float(old[c]) for c in original},
                **{c:float(row[c]) for c in original},
                Quantile_Tolerance=float(tolerance.loc[index]),Activity_Zero_Tolerance=1e-7,
                Reason='; '.join(reason)))
        if changed.any():LOG.warning('Normalized numerical forecast precision for %s series/year rows; see Chronos_Precision_Adjustments.',int(changed.sum()))
        return raw


def run_adapter(raw,years,selections,runner,skip_forecast_uids=None):
    """Produce selected history, forecasts, series status and method errors.

    Args:
        raw, years: One pipeline's normalized source rows and historical year list.
        selections: Country settings already filtered to this adapter's pipeline.
        runner: Shared ChronosRunner, optionally disabled or injected for tests.
    Returns:
        Dictionary with history/forecasts in RESULT schema, status diagnostics and
        errors in ERRORS schema.

    For each country, apply the requested sector filter and build an annual context
    from 1990 through Projection_Start - 1. Missing years stay NaN. Eligibility
    counts numeric cells only in this training period, so later actual observations
    cannot leak into a forecast. A GWP_Override changes metadata, not numeric values.

    Statistical methods run directly. Chronos jobs are grouped by start/end year,
    submitted in chunks, then retried individually if a batch fails. Failure of one
    Chronos series does not erase its selected statistical alternatives. Insufficient
    history is recorded in status; missing country/sector and inference failures
    are recorded in errors. Regional completeness is assessed later, not here."""
    selected_history,forecasts,status,errors=[],[],[],[]
    source_years={int(y) for y in years}
    jobs=[]
    for _,selection in selections.iterrows():
        country=raw.loc[raw.ISO3==selection.ISO3].copy()
        sectors=[s.strip() for s in str(selection.Sectors).split(',') if s.strip()]
        country=country.loc[country.Sector.isin(sectors)]
        if country.empty:
            errors.append({'ISO3':selection.ISO3,'Pipeline':selection.Pipeline,'Series_UID':'',
                           'Method':'','Error_Type':'MissingCountryOrSector','Message':'No rows in assigned dataset for requested sectors.'})
            continue
        start,end=int(selection.Projection_Start),int(selection.Projection_End)
        methods=['Chronos2'] if selection.Pipeline=='V4' else [m for m in METHODS if flag(selection[m])]
        for _,source in country.iterrows():
            metadata=source[BASE].to_dict()
            if runner.covariates is not None:runner.covariates.register(metadata)
            override=selection.get('GWP_Override','')
            if pd.notna(override) and str(override).strip() and source.Aggregation_Unit=='MtCO2e':
                metadata['GWP_Basis']=str(override).strip()
            # Strict per-country cutoff: later source values never enter the model context.
            hist_years=list(range(1990,start))
            # Only the loader-approved years may enter training. Columns beyond
            # History_Cap can still exist in raw and retain CRF notation strings;
            # synthetic drivers copied from raw can carry these columns too.
            # Coercion is a defensive boundary, not a zero policy: mapped NO
            # zeros have already been calculated by the pool/driver code.
            observed=pd.to_numeric(pd.Series({
                y:source.get(str(y),np.nan) if y in source_years else np.nan
                for y in hist_years},dtype=object),errors='coerce').astype(float)
            count=int(observed.notna().sum())
            valid=observed.dropna()
            last=int(valid.index[-1]) if count else np.nan
            s={**metadata,'Projection_Start':start,'Projection_End':end,'Numeric_Observations':count,
               'Last_Observed_Year':last,'Training_Cutoff':start-1,
               'Ignored_Later_Observations':sum(pd.notna(source.get(str(y),np.nan)) for y in years if y>=start),
               'Methods':','.join(methods),'Eligible':count>=int(selection.Min_Observations),
               'Status':'Eligible' if count>=int(selection.Min_Observations) else 'Insufficient history'}
            status.append(s)
            for year,value in (observed.items() if count else []):
                selected_history.append({**metadata,'Year':year,'Data_Type':'historical','Method':'Historical',
                    'Value':value,'P25':np.nan,'P50':np.nan,'P75':np.nan,'Point':np.nan,
                    'Aggregation_Value':value*metadata['Aggregation_Factor'],
                    'Projection_Start':start,'Projection_End':end})
            # Mapped V4 amounts are reconstructed from drivers, never fitted as
            # absolute targets. Keep their original history and source audit.
            if skip_forecast_uids and source.Series_UID in skip_forecast_uids:
                s['Status']='Calculated from projected activity and factor'
                s['Methods']='Activity_times_factor'
                continue
            # Retain historical/status records even when too few observations prevent forecasting.
            if not s['Eligible']:continue
            # Statistical values have no probabilistic interval; P50/Point mirror their central value.
            for year,method,value in stats_values(observed,start,end,[m for m in methods if m!='Chronos2']):
                forecasts.append({**metadata,'Year':year,'Data_Type':'forecast','Method':method,'Value':value,
                    'P25':np.nan,'P50':value,'P75':np.nan,'Point':value,
                    'Aggregation_Value':value*metadata['Aggregation_Factor'],'Projection_Start':start,'Projection_End':end})
            # Build a complete annual timestamp grid, leaving missing targets as NaN.
            if 'Chronos2' in methods:
                context=pd.DataFrame({'series_uid':source.Series_UID,
                    'timestamp':pd.to_datetime([f'{y}-01-01' for y in hist_years]),'target':observed.to_numpy()})
                jobs.append((metadata,start,end,context,s))
    # Batch compatible horizons, retry each source on failure; model is shared but datasets are not.
    groups={}
    for job in jobs:groups.setdefault((job[1],job[2]),[]).append(job)
    for (start,end),group in groups.items():
        for offset in range(0,len(group),300):
            chunk=group[offset:offset+300]
            LOG.info('Chronos: %s source series, years %s-%s',len(chunk),start,end)
            try:
                pred=runner.predict(pd.concat([j[3] for j in chunk],ignore_index=True),start,end)
                outcomes=[(j,pred.loc[pred.series_uid==j[0]['Series_UID']]) for j in chunk]
            except Exception as exc:
                # Retry one series at a time to isolate failures in an otherwise valid batch.
                outcomes=[]
                for job in chunk:
                    try:outcomes.append((job,runner.predict(job[3],start,end)))
                    except Exception as sub:
                        job[4]['Status']='Chronos failed; other selected methods retained'
                        errors.append({'ISO3':job[0]['ISO3'],'Pipeline':job[0]['Pipeline'],
                            'Series_UID':job[0]['Series_UID'],'Sector':job[0]['Sector'],
                            'Variable':job[0]['Variable'],'Method':'Chronos2',
                            'Error_Type':type(sub).__name__,'Message':str(sub)})
            for job,pred in outcomes:
                metadata=job[0]
                for _,r in pred.iterrows():
                    forecasts.append({**metadata,'Year':int(r.Year),'Data_Type':'forecast','Method':'Chronos2',
                        'Value':float(r.P50),'P25':float(r.P25),'P50':float(r.P50),'P75':float(r.P75),
                        'Point':float(r.Point),'Aggregation_Value':float(r.P50)*metadata['Aggregation_Factor'],
                        'Projection_Start':start,'Projection_End':end})
                job[4]['Status']='Forecasted'
    for row in status:
        if row['Status']=='Eligible':row['Status']='Statistical forecasts produced'
    return {'history':pd.DataFrame(selected_history,columns=RESULT),
            'forecasts':pd.DataFrame(forecasts,columns=RESULT),'status':pd.DataFrame(status),
            'errors':pd.DataFrame(errors,columns=ERRORS)}
