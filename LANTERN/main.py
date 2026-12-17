"""Command-line entry point and controller for country and regional projections.

Start here when running the project in PyCharm. ROOT is the folder containing
this file, so default paths do not depend on PyCharm's working directory.
The controller reads settings, invokes two independent source adapters, sums
regional results, then exports main and details workbooks and the accompanying CSV.

Commands (run from the project folder):
    python main.py                         # default: run configured projections
    python main.py validate                # settings/source checks, no inference
    python main.py prepare                 # independent V4 preparation checkpoint
    python main.py run --statistical-only  # selected statistical methods only

See CODE_GUIDE.md for the data flow, equations and output-tab descriptions."""
from pathlib import Path
import argparse
import json
import logging
import time

# Default file locations are anchored to this script, even when PyCharm starts elsewhere.
ROOT=Path(__file__).resolve().parent


def execute(config_path,output,only=None,statistical_only=False,device='auto',pipeline=None,
            export=True,include_all_history=True,runner_override=None,pool_config=None,
            v4_countries=None,historical_only=False,activity_config=None):
    """Run the complete configured forecasting and export workflow.

    Args:
        config_path: Path to country_config.xlsx. Dataset paths are resolved
            relative to this workbook, not relative to the current terminal folder.
        output: Destination Excel path; an accompanying CSV is written on export.
        only: Optional comma-separated ISO3 codes. Other countries become Skip in
            this run's in-memory settings; the configuration workbook is not edited.
        statistical_only: Omit Chronos inference; do not enable replacement methods.
        device: Chronos device request: auto, cpu or cuda.
        pipeline: Optional injected Chronos-compatible object, used by the tests.
        export: False returns the tables without writing files (useful for testing).
        include_all_history: Include source history for all loaded countries, even
            those skipped for forecasting. False omits this potentially large table.

    Returns:
        Dictionary mapping each output tab name to its pandas DataFrame.

    The adapters share model weights but keep source rows, country selections and
    training contexts separate. Regional aggregation happens before table assembly.
    Validation/source errors stop the run; per-series Chronos failures are recorded
    in Model_Errors while any other enabled statistical forecasts are retained."""
    import pandas as pd
    from model_core import read_config,ChronosRunner,source_history,RESULT,ERRORS
    from sector_routing import selections,pool_countries,has_pipeline,override
    import pipeline_v4,pipeline_extended
    from aggregate_regions import aggregate
    from output_writer import build_tables,write
    started=time.time()
    config=read_config(config_path)
    # A restricted test run alters only these in-memory settings.
    if only:
        requested={s.strip().upper() for s in only.split(',')}
        unknown=requested-set(config.countries.ISO3)
        if unknown:raise ValueError(f'Unknown countries in --only: {sorted(unknown)}')
        override(config.countries,~config.countries.ISO3.isin(requested),'Skip')
    if v4_countries:
        codes={v.strip().upper() for v in v4_countries.split(',') if v.strip()}
        if codes-set(config.countries.ISO3):raise ValueError(f'Unknown --v4-countries: {sorted(codes-set(config.countries.ISO3))}')
        if only:codes &= requested
        override(config.countries,config.countries.ISO3.isin(codes),'V4')
        config.countries.loc[config.countries.ISO3.isin(codes),'Primary_Method']='Chronos2'
    from pool_totals import read_mapping,calculate
    # Read mapping only when explicitly requested or an actual config file exists.
    # Injected tests may supply a virtual in-memory configuration.
    mapping=read_mapping(config.path,pool_config) if pool_config is not None or Path(config.path).exists() else None
    if historical_only and (mapping is None or not pool_countries(config.countries).ISO3.isin(mapping[0].ISO3).any()):
        raise ValueError('No enabled pool mapping for the selected V4 countries.')
    pool_source=None;pool_years=[];driver_audit=pd.DataFrame();driver_settings=pd.DataFrame()
    ext_source=None;ext_years=[]
    if activity_config is None and mapping is not None:
        candidate=Path(mapping[2]).parent/'lulucf_activity_config.csv'
        if candidate.is_file():activity_config=candidate
    # Construct lazily: statistical-only runs need no AI model weights.
    runner=runner_override or ChronosRunner(device,pipeline,statistical_only)
    # Scenario runs reuse model weights, but their precision audits are isolated.
    runner.precision_adjustments=[]
    allhist,hist,forecast,status,errors,audit=[],[],[],[],[],[]
    # Load/run each independent source; neither dataset is a fallback for the other.
    for name,adapter in [('V4',pipeline_v4),('Extended',pipeline_extended)]:
        selected=selections(config.countries,name)
        if historical_only and selected.empty:continue
        raw,years=adapter.load(config)
        logging.info('%s: %s source rows, %s country codes',name,len(raw),raw.ISO3.nunique())
        if include_all_history:allhist.append(source_history(raw,years))
        audit.append(raw[['Series_UID','Source_ID','ISO3','Country','Pipeline','Source_File','Source_Excel_Row',
                         'Sector','Variable','Unit','GWP_Basis','Numeric_Observations','Notation_Or_Text_Cells']])
        if name=='V4':pool_source,pool_years=raw,years
        else:ext_source,ext_years=raw,years
        if historical_only:
            source=raw.loc[raw.ISO3.isin(selected.ISO3)]
            allowed={(r.ISO3,s) for r in selected.itertuples() for s in r.Sectors.split(',')}
            source=source.loc[[(r.ISO3,r.Sector) in allowed for r in source.itertuples()]]
            h=source_history(source,years)
            if not h.empty:
                starts=selected.set_index('ISO3').Projection_Start
                h=h.loc[h.Year<h.ISO3.map(starts)].copy()
            result={'history':h,'forecasts':pd.DataFrame(columns=RESULT),'status':pd.DataFrame(),
                    'errors':pd.DataFrame(columns=ERRORS)}
        elif name=='V4' and mapping is not None:
            from pool_drivers import run as run_drivers
            result,driver_audit,driver_settings=run_drivers(raw,years,config.countries,runner,mapping,activity_config)
        else:result=adapter.run(raw,years,config.countries,runner)
        if historical_only and name=='V4' and mapping is not None:
            from pool_drivers import run as run_drivers
            _,driver_audit,driver_settings=run_drivers(raw,years,config.countries,runner,mapping,activity_config,True)
        hist.append(result['history']);forecast.append(result['forecasts'])
        status.append(result['status']);errors.append(result['errors'])
    def cat(frames,columns=None):
        """Concatenate populated tables, preserving a known schema when all are empty.

        This keeps downstream column access valid when a pipeline has no selected
        countries or produces no forecasts."""
        populated=[f for f in frames if not f.empty]
        return pd.concat(populated,ignore_index=True) if populated else pd.DataFrame(columns=columns)
    allhist=cat(allhist,RESULT);hist=cat(hist,RESULT);forecast=cat(forecast,RESULT)
    status=cat(status);errors=cat(errors,ERRORS);audit=cat(audit)
    # Aggregate completed country results before constructing any Excel views.
    regions,coverage=aggregate(config,hist,forecast,errors=errors)
    enabled=set(selections(config.countries,'V4').ISO3)|set(selections(config.countries,'Extended').ISO3)
    info={'Config':str(Path(config_path).resolve()),'Selected countries':len(enabled),
          'Pipeline selection':'Per country-sector: LULUCF_Pipeline and Agriculture_Pipeline; blank/absent sector columns use legacy Pipeline/Sectors.',
          'Historical rows used':len(hist),'Country forecast rows':len(forecast),'Regional rows':len(regions),
          'Regional historical rows':int(regions.Method.eq('Historical').sum()),
          'Chronos model':'amazon/chronos-2','Device request':device,'Statistical-only':statistical_only,
          'Forecast failures or omitted methods':len(errors),'Elapsed minutes before export':round((time.time()-started)/60,3),
          'Country training cutoff':'Country Projection_Start minus 1; later values never used in fitting',
          'Chronos comparison estimate':'p50. Separate Point retained in legacy output tabs.',
          'Regional Selected method':'Each member uses Primary_Method; observed history used before its projection start',
          'Regional completeness':'Total requires one non-missing additive value per member; unit/GWP agreement is not required',
          'Regional units':'Existing explicit unit factors retained; mixed units and mixed or Unknown GWP permitted; no extra conversion inferred',
          'Regional uncertainty':'Regional P25/P50/P75 sum member columns after unit factors; not joint regional quantiles. Historical-only rows remain blank.',
          'GWP override':'Declaration only; does not recalculate historical CO2-equivalent values',
          'Notation keys':'Treated as missing for fitting; source files remain unchanged',
          'Data preparation':'Independent main.py prepare command; raw-report parsing is an extension point',
          'V4 mapped pool forecasts':'Separate Chronos activity and factor forecasts; amounts reconstructed as products. HWP and CH4/N2O remain direct exceptions.',
          'V4 factor meaning':'Reported per-activity values where explicitly mapped; otherwise annual inventory amount divided by mapped activity. Effective intensity, not a process-model parameter.',
          'Activity configuration':str(activity_config) if activity_config else 'Explicit defaults; see LULUCF_Activity_Mapping',
          'Product uncertainty':'Marginal interval envelopes, not calibrated P25/P75 of the product; central trajectory is product of marginal medians.',
          'Activity constraints':'Negative activities are unavailable except tiny numerical noise in [-1e-7,0), normalized to zero and audited; no national land-area conservation constraint is applied.',
          'Forecast numerical precision':'Crossings up to 1e-7 + 1e-6 * max(abs(P25),abs(P50),abs(P75)) are normalized around P50 and audited; material crossings remain errors.'}
    tables=build_tables(config,allhist,hist,forecast,status,errors,regions,coverage,audit,info)
    precision=pd.DataFrame(runner.precision_adjustments,columns=['Series_UID','Year',
        'Original_P25','Original_P50','Original_P75','Original_Point','P25','P50','P75','Point',
        'Quantile_Tolerance','Activity_Zero_Tolerance','Reason'])
    if not precision.empty and not status.empty:
        precision=precision.merge(status[['Series_UID','ISO3','Sector','Variable']].drop_duplicates('Series_UID'),
            on='Series_UID',how='left',validate='many_to_one')
    if not precision.empty:tables['Chronos_Precision_Adjustments']=precision
    if mapping is not None and pool_source is not None:
        pool_tables=calculate(mapping,pool_source,pool_years,hist,forecast,config.countries,historical_only)
        if pool_tables:
            from pool_supplements import apply_supplements
            pool_tables=apply_supplements(pool_tables,mapping,pool_source,pool_years,forecast,config.countries)
        tables.update(pool_tables)
    from gas_totals import read_gas_mapping,calculate_gases
    gas_mapping=read_gas_mapping(config.path,pool_config) if pool_config is not None or Path(config.path).exists() else None
    if gas_mapping is not None and pool_source is not None:
        tables.update(calculate_gases(gas_mapping,tables.get('LULUCF_Pool_Totals',pd.DataFrame()),
            pool_source,pool_years,forecast,config.countries,historical_only))
    from pool_drivers import attach
    attach(tables,driver_audit,driver_settings)
    # NE/blank gap flags, closure flags, national fallback and the GHG-NDC-LTS
    # cross-check. All new columns/tabs go to the _details workbook only.
    if mapping is not None and pool_source is not None:
        import gap_flags
        fallback=gap_flags.apply(tables,mapping,gas_mapping,pool_source,pool_years,config.countries,
                                 forecast,ext_source,ext_years)
        if fallback:logging.warning('National total from direct projection (fallback) for %s country-years; see Coverage_Status.',len(fallback))
    from activity_math import annotate_quantiles
    for tab in ['LULUCF_Pool_Totals','LULUCF_Pool_Components','LULUCF_GHG_Totals','LULUCF_Gas_Totals']:
        if tab in tables:annotate_quantiles(tables[tab])
    if 'LULUCF_Activity_Factors' in tables:annotate_quantiles(tables['LULUCF_Activity_Factors'],prefix='Native_')
    if has_pipeline(config.countries,'V4'):
        from pool_output_views import country_views,aggregation_inputs,finish_view,VIEW,DIRECT
        alternate,direct=country_views(tables)
        alt_history,alt_forecasts=aggregation_inputs(alternate)
        alt_regions,_=aggregate(config,alt_history,alt_forecasts,errors=errors)
        tables[DIRECT]=direct
        tables[VIEW]=finish_view(alternate,alt_regions,config)
    if export:
        saved=write(output,tables)
        logging.info('Saved results: %s (remaining tabs in the _details workbook)',Path(saved).resolve())
    return tables


def validate(config_path):
    """Check settings and whether selected countries exist in their assigned sources.

    Args:
        config_path: Configuration workbook path.
    Returns:
        Dictionary of source counts, historical column ranges and region counts.
    Raises:
        ValueError: Invalid settings or selected country missing from its source.

    This loads the input workbooks, but does not load Chronos, forecast or export.
    It checks country presence, not the eligibility of every source series; those
    observation-count and requested-sector checks happen during run_adapter."""
    from model_core import read_config,load_source
    from sector_routing import selections
    config=read_config(config_path)
    reports={}
    for pipeline in ['V4','Extended']:
        raw,years=load_source(config,pipeline)
        selected=selections(config.countries,pipeline)
        missing=sorted(set(selected.ISO3)-set(raw.ISO3))
        reports[pipeline]={'source_rows':len(raw),'source_countries':int(raw.ISO3.nunique()),
            'configured_countries':len(selected),'missing_countries':missing,'history_columns':[min(years),max(years)]}
        missing_pairs=[f'{r.ISO3}/{sector}' for r in selected.itertuples() for sector in r.Sectors.split(',')
            if not ((raw.ISO3==r.ISO3)&(raw.Sector==sector)).any()]
        reports[pipeline]['missing_country_sectors']=missing_pairs
        if missing_pairs:raise ValueError(f'{pipeline}: selected country-sector pairs absent from dataset: {missing_pairs}')
    reports['regions']={'enabled':int(config.regions.Enabled.sum()),'membership_rows':len(config.members)}
    return reports


def main():
    """Parse command-line options and dispatch exactly one independent stage.

    No command means run. prepare and validate return before execute is called,
    so the one-off preparation task never implicitly starts the model. The import
    guard at the bottom allows tests or other Python code to import this module
    without launching a run."""
    parser=argparse.ArgumentParser(description=__doc__,formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('command',nargs='?',choices=['run','scenarios','validate','validate-scenarios','prepare','pool-check','upgrade-config'],default='run')
    parser.add_argument('--config',type=Path,default=ROOT/'country_config.xlsx')
    parser.add_argument('--output',type=Path,default=ROOT/'outputs/afolu_combined_results.xlsx')
    parser.add_argument('--scenario-config',type=Path,default=ROOT/'scenario_config.csv')
    parser.add_argument('--pool-config',type=Path,help='Optional workbook with LULUCF_Totals and LULUCF_Components sheets')
    parser.add_argument('--activity-config',type=Path,help='Optional CSV with explicit activity selectors; defaults to lulucf_activity_config.csv beside pool mapping')
    parser.add_argument('--v4-countries',help='Comma-separated country routing override for this run only')
    parser.add_argument('--baseline-scenario',help='Enabled unconditional scenario for regional fallback')
    parser.add_argument('--projection-dir',type=Path,default=ROOT/'Projection data')
    parser.add_argument('--scenarios',help='Optional comma-separated scenario names')
    parser.add_argument('--single-run',action='store_true',help='Run the original unconditional workflow')
    parser.add_argument('--only',help='Optional comma-separated ISO3 codes for a smaller test run')
    parser.add_argument('--statistical-only',action='store_true')
    parser.add_argument('--device',choices=['auto','cpu','cuda'],default='auto')
    parser.add_argument('--v4-target',type=Path,default=ROOT/'inputs/Data view.xlsx')
    parser.add_argument('--ghgi-dir',type=Path,help='Future report-parser input folder')
    parser.add_argument('--force',action='store_true',help='Revalidate preparation checkpoint')
    args=parser.parse_args()
    logging.basicConfig(level=logging.INFO,format='%(levelname)s: %(message)s')
    if args.command=='upgrade-config':
        from upgrade_country_config import upgrade
        print(json.dumps(upgrade(args.config),indent=2));return
    # Early returns make preparation and validation independent of forecasting.
    if args.command=='prepare':
        from prepare_ghgi import prepare
        print(json.dumps(prepare(args.v4_target,args.ghgi_dir,args.force),indent=2))
        return
    if args.command=='pool-check':
        selected=args.only or 'AUS'
        default_name='australia_pool_check.xlsx' if selected.strip().upper()=='AUS' else 'historical_pool_check.xlsx'
        output=args.output if args.output!=ROOT/'outputs/afolu_combined_results.xlsx' else ROOT/'outputs'/default_name
        execute(args.config,output,only=selected,export=True,include_all_history=False,
            pool_config=args.pool_config,v4_countries=args.v4_countries or selected,historical_only=True,activity_config=args.activity_config)
        print(f'Saved historical pool check: {output}')
        return
    if args.command=='validate':
        print(json.dumps(validate(args.config),indent=2));return
    if args.command=='validate-scenarios':
        from scenario_covariates import read_scenarios,ScenarioCovariates
        settings=read_scenarios(args.scenario_config,args.scenarios)
        for name,rows in settings.groupby('Scenario',sort=False):
            provider=ScenarioCovariates(rows,args.projection_dir)
            print(name,':',','.join(provider.rows.Covariate) or 'unconditional baseline')
        print('Files/schema validated. Per-country historical/future coverage is checked during each run.')
        return
    if args.command=='scenarios' or (args.command=='run' and not args.single_run and args.scenario_config.is_file()):
        from scenario_controller import execute_scenarios
        execute_scenarios(args.config,args.scenario_config,args.projection_dir,args.output,
            only=args.only,names=args.scenarios,statistical_only=args.statistical_only,device=args.device,
            baseline_scenario=args.baseline_scenario,pool_config=args.pool_config,v4_countries=args.v4_countries,activity_config=args.activity_config)
    else:execute(args.config,args.output,args.only,args.statistical_only,args.device,
        pool_config=args.pool_config,v4_countries=args.v4_countries,activity_config=args.activity_config)


if __name__=='__main__':main()
