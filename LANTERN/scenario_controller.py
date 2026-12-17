"""Run configured scenarios sequentially, then write a single labelled workbook."""
import logging
from pathlib import Path
import pandas as pd
from model_core import ChronosRunner
from scenario_covariates import read_scenarios,ScenarioCovariates
from output_writer import TABS,write

SHARED=['Country_Config','Region_Definitions','Region_Members','Dataset_Config','All_Source_History','Source_Status','LULUCF_Total_Settings','LULUCF_Pool_Mapping',
        'LULUCF_GHG_Settings','LULUCF_Gas_Mapping','LULUCF_GWP_Settings','LULUCF_CO2_Supplement_Map','LULUCF_Activity_Mapping',
        'LULUCF_Data_Gaps','LULUCF_Source_Crosscheck']


def execute_scenarios(config_path,scenario_config,projection_dir,output,only=None,
                      names=None,statistical_only=False,device='auto',pipeline=None,
                      export=True,include_all_history=True,baseline_scenario=None,pool_config=None,v4_countries=None,activity_config=None):
    """Each scenario finishes country modelling and regional sums before the next.

    Model weights are reused; targets, covariates, errors and regional sums are
    isolated. Scenario names are added only after each scenario's pivots/sums.
    All original tabs remain. Statistical forecasts are unchanged comparison
    methods and do not use covariates. Files are validated before loading Chronos.
    """
    from main import execute
    # A baseline dependency is included even when --scenarios selects only a
    # conditional run. It still executes in its configured sequential order.
    full_config=read_scenarios(scenario_config)
    unconditional=[name for name,g in full_config.groupby('Scenario',sort=False) if g.Covariate.eq('').all()]
    if baseline_scenario is None:
        baseline_scenario='Baseline' if 'Baseline' in unconditional else (unconditional[0] if len(unconditional)==1 else None)
    if baseline_scenario not in unconditional:
        raise ValueError('Regional fallback requires an enabled unconditional baseline; '
            'use a blank Covariate row and --baseline-scenario NAME when ambiguous.')
    config=read_scenarios(scenario_config,names)
    if baseline_scenario not in set(config.Scenario):
        config=pd.concat([config,full_config.loc[full_config.Scenario.eq(baseline_scenario)]],ignore_index=True).sort_values('Order',kind='stable')
    providers=[]
    for name,rows in config.groupby('Scenario',sort=False):
        providers.append((name,rows.Order.iloc[0],ScenarioCovariates(rows,projection_dir)))
    runner=ChronosRunner(device,pipeline,statistical_only)
    collected={tab:[] for tab in TABS};cov_inputs=[];cov_coverage=[];run_status=[]
    for name,order,provider in providers:
        logging.info('Starting scenario %s (order %s)',name,order)
        runner.covariates=provider
        tables=execute(config_path,output,only,statistical_only,device,export=False,
                       include_all_history=include_all_history,runner_override=runner,
                       pool_config=pool_config,v4_countries=v4_countries,activity_config=activity_config)
        for tab,frame in tables.items():
            collected.setdefault(tab,[])
            if tab in SHARED:
                if not collected[tab]:collected[tab].append(frame.copy())
            else:
                frame=frame.copy();frame.insert(0,'Scenario',name);frame.insert(1,'Scenario_Order',order)
                collected[tab].append(frame)
        for dest,frame in [(cov_inputs,provider.inputs_table()),(cov_coverage,provider.coverage_table())]:
            frame=frame.copy();frame.insert(0,'Scenario',name);dest.append(frame)
        run_status.append({'Scenario':name,'Order':order,'Status':'Completed with model errors' if len(tables['Model_Errors']) else 'Completed',
            'Model_Errors':len(tables['Model_Errors']),
            'Unavailable_Regional_Rows':int(tables['Region_Coverage'].Status.ne('Complete').sum()) if not tables['Region_Coverage'].empty else 0,
            'Chronos_Rows':len(tables['Chronos2_forecasts']),
            'Covariates':','.join(provider.rows.Covariate),
            'Statistical_Methods':'Unchanged comparison; covariates used by Chronos2 only'})
        logging.info('Completed scenario %s',name)
    merged={tab:pd.concat(frames,ignore_index=True) for tab,frames in collected.items()}
    merged.update(Scenario_Config=config,Covariate_Inputs=pd.concat(cov_inputs,ignore_index=True),
                  Covariate_Coverage=pd.concat(cov_coverage,ignore_index=True),Scenario_Status=pd.DataFrame(run_status))
    # Recompute regional rows from the same country results. The primary view
    # remains strict; country rows in the additional view remain scenario-native.
    from types import SimpleNamespace
    from aggregate_regions import aggregate
    from model_core import RESULT
    regional_config=SimpleNamespace(countries=merged['Country_Config'],
        regions=merged['Region_Definitions'],members=merged['Region_Members'])
    from pool_output_views import country_views,aggregation_inputs,finish_view
    def scenario_country_view(name):
        # Shared mapping/configuration sheets are unlabelled; model results are
        # filtered before substitution, preventing cross-scenario joins.
        selected={tab:(frame.loc[frame.Scenario.eq(name)].copy() if 'Scenario' in frame else frame)
                  for tab,frame in merged.items()}
        return country_views(selected)[0]
    _,baseline=aggregation_inputs(scenario_country_view(baseline_scenario))
    baseline=baseline.loc[baseline.Method.eq('Chronos2')]
    alternate=[]
    for name,order,_ in providers:
        countries=scenario_country_view(name)
        hist,forecast=aggregation_inputs(countries)
        errors=merged['Model_Errors'].loc[merged['Model_Errors'].Scenario.eq(name)]
        regions,coverage=aggregate(regional_config,hist,forecast,errors=errors,
                                  baseline_forecasts=baseline,baseline_scenario=baseline_scenario)
        regions.insert(0,'Scenario',name);regions.insert(1,'Scenario_Order',order)
        regions['Entity_Type']='Region'
        combined=finish_view(countries,regions,regional_config)
        alternate.append(combined)
        index=merged['Scenario_Status'].Scenario.eq(name)
        merged['Scenario_Status'].loc[index,'Baseline_Scenario']=baseline_scenario
        merged['Scenario_Status'].loc[index,'Regional_Rows_With_Baseline_Fallback']=int(regions.Baseline_Fallback_Count.gt(0).sum())
        merged['Scenario_Status'].loc[index,'Unavailable_Regional_Rows_After_Fallback']=int(coverage.Status.ne('Complete').sum()) if not coverage.empty else 0
    merged['Historical_and_all_forecast_reg']=pd.concat(alternate,ignore_index=True).sort_values(
        ['Scenario_Order','Entity_Type','ISO3','Series_UID','Method','Year']).reset_index(drop=True)
    if export:write(output,merged)
    return merged
