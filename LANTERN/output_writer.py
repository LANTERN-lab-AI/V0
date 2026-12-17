"""Assemble output views and stream the main and detailed Excel workbooks.

Numerical forecasting and regional aggregation happen before this module.
Long views support filtering; wide views support plotting and legacy workflows.
All 11 original tab names remain, alongside region/configuration/source audits.
See CODE_GUIDE.md for the meaning of every tab and the Point/P50 distinction."""
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import Workbook,load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font,PatternFill
from openpyxl.utils import get_column_letter
from model_core import BASE,RESULT,ERRORS

# Ordered workbook contract; includes all original V4 and Extended tab names.
TABS=['Historical_and_all_forecasts','Wide_value_for_plotting','Regional_forecasts','Region_Coverage',
      'Chronos2_forecasts','Statistical_forecasts','Historical_data','Forecast_Long','Forecast_Wide',
      'Historical_Forecast','Run_Info','Series_Status','Model_Errors','Country_Config',
      'Region_Definitions','Region_Members','Dataset_Config','All_Source_History','Source_Status']


def wide_trajectory(history,forecasts):
    """Pivot a trajectory into one row per source series and forecast method.

    Args:
        history: Pre-start historical RESULT rows.
        forecasts: RESULT rows defining which series/method trajectories to create.
    Returns:
        DataFrame with BASE metadata, Method and one column for each calendar year.
    Raises:
        ValueError: A series/method/year has more than one value.

    Repeat historical values alongside each forecast method for plotting. Series
    with no forecasts do not get a trajectory row; their history remains in the
    historical/audit tabs. Regions can be pivoted with an empty history table."""
    if forecasts.empty:return pd.DataFrame(columns=BASE+['Method'])
    keys=forecasts[['Series_UID','Method']].drop_duplicates()
    hist=history[['Series_UID','Year','Value']].merge(keys,on='Series_UID',how='inner')
    values=pd.concat([f for f in [hist,forecasts[['Series_UID','Year','Method','Value']]] if not f.empty],ignore_index=True)
    if values.duplicated(['Series_UID','Method','Year']).any():raise ValueError('Duplicate trajectory years.')
    wide=values.pivot(index=['Series_UID','Method'],columns='Year',values='Value').reset_index()
    wide.columns=[str(c) for c in wide]
    meta=forecasts[BASE].drop_duplicates('Series_UID')
    return meta.merge(wide,on='Series_UID',how='right',validate='one_to_many')


def build_tables(config,all_history,history,forecasts,status,errors,regions,coverage,source_status,run_info):
    """Create all named workbook views from completed modelling results.

    Args:
        config: Effective in-memory settings, including any --only restriction.
        all_history: Full source history, including skipped/later observations.
        history, forecasts: Selected country history and forecasts.
        status, errors: Per-series eligibility and method failure diagnostics.
        regions, coverage: Regional values and member-completeness diagnostics.
        source_status: Audit for loaded source rows, including non-numeric series.
        run_info: Mapping of run settings and explanatory metadata.
    Returns:
        Dictionary of 19 tab-name/DataFrame pairs expected by write.

    The combined table distinguishes countries and regions using Entity_Type.
    Comparison views use Chronos P50; legacy Forecast_Wide/Historical_Forecast use
    Point. Configuration tabs capture the effective run settings, not new inputs.
    Duplicate series/method/year rows are rejected before pivoting."""
    for frame in [history,forecasts,regions]:
        if not frame.empty and frame.duplicated(['Series_UID','Method','Year']).any():
            raise ValueError('Duplicate output series/method/year records.')
    populated=[f for f in [history,forecasts] if not f.empty]
    country_combined=pd.concat(populated,ignore_index=True) if populated else pd.DataFrame(columns=RESULT)
    country_combined['Entity_Type']='Country'
    region_combined=regions.copy();region_combined['Entity_Type']='Region'
    combined=pd.concat([country_combined,region_combined],ignore_index=True)
    combined=combined.sort_values(['Entity_Type','ISO3','Series_UID','Method','Year']).reset_index(drop=True)
    chronos=forecasts.loc[forecasts.Method.eq('Chronos2')].copy()
    stats=forecasts.loc[~forecasts.Method.eq('Chronos2')].copy()
    # Legacy views retain the model point prediction; comparison views above keep P50.
    legacy=chronos.copy()
    legacy['Value']=legacy.Point
    if legacy.empty:
        fw=pd.DataFrame(columns=BASE)
    else:
        fw=legacy.pivot(index='Series_UID',columns='Year',values='Value').reset_index()
        fw.columns=[str(c) for c in fw]
        fw=legacy[BASE].drop_duplicates('Series_UID').merge(fw,on='Series_UID',validate='one_to_one')
    # Repeat shared regional history alongside each scenario for plotting only.
    region_history=regions.loc[regions.Method.eq('Historical'),RESULT]
    region_scenarios=regions.loc[~regions.Method.eq('Historical'),RESULT]
    region_wide=wide_trajectory(region_history,region_scenarios)
    historical_only=region_history.loc[~region_history.Series_UID.isin(region_scenarios.Series_UID)]
    if not historical_only.empty:
        region_wide=pd.concat([region_wide,wide_trajectory(pd.DataFrame(columns=RESULT),historical_only)],ignore_index=True)
    wide=pd.concat([wide_trajectory(history,forecasts),region_wide],ignore_index=True)
    return {'Historical_and_all_forecasts':combined,'Wide_value_for_plotting':wide,
        'Regional_forecasts':regions,'Region_Coverage':coverage,'Chronos2_forecasts':chronos,
        'Statistical_forecasts':stats,'Historical_data':history,'Forecast_Long':chronos,
        'Forecast_Wide':fw,'Historical_Forecast':wide_trajectory(history,legacy),
        'Run_Info':pd.DataFrame({'Setting':list(run_info),'Value':list(run_info.values())}),
        'Series_Status':status,'Model_Errors':errors,'Country_Config':config.countries,
        'Region_Definitions':config.regions,'Region_Members':config.members,
        'Dataset_Config':config.datasets,'All_Source_History':all_history,'Source_Status':source_status}


MAIN_TABS=('Historical_and_all_forecast_reg','V4_Direct_Projected_Totals',
           'LULUCF_Pool_Components','LULUCF_Gas_Totals')

# Frozen layout of afolu_combined_results.xlsx and its CSV, recorded from the
# 2026-11-03 output. Downstream workbooks (Projections view) read these columns,
# so new diagnostic columns are written only to the _details workbook tabs that
# hold the full tables (LULUCF_GHG_Totals, LULUCF_Pool_Totals, ...). A run
# without scenarios simply lacks the Scenario/baseline columns, as before.
_RESULT_COLUMNS=['Series_UID','Source_ID','ISO3','Country','Pipeline','Source_File','Source_Excel_Row','Sector',
    'Variable','Table','Input_row','Input_column','Unit','GWP_Basis','Aggregation_Unit','Aggregation_Factor',
    'Additive','Year','Data_Type','Method','Value','P25','P50','P75','Point','Aggregation_Value',
    'Projection_Start','Projection_End','Entity_Type','Coverage_Status','Quantile_Interpretation']
MAIN_LAYOUT={
    'Historical_and_all_forecast_reg':['Scenario','Scenario_Order',*_RESULT_COLUMNS,'Estimate_Basis',
        'Accounting_Scope','Target_ID','CO2_Target_ID','Label','Mapping_Status','CO2_Value','CH4_Mt','N2O_Mt',
        'CH4_CO2e','N2O_CO2e','CH4_GWP100','N2O_GWP100','Zero_Assumption_Components','Quantile_Coverage_Status',
        'Baseline_Scenario','Baseline_Fallback_ISO3','Baseline_Fallback_Count'],
    'V4_Direct_Projected_Totals':['Scenario','Scenario_Order',*_RESULT_COLUMNS,'Estimate_Basis','Accounting_Scope',
        'Target_ID'],
    'LULUCF_Pool_Components':['Scenario','Scenario_Order','ISO3','Target_ID','Component_ID','Component_Name',
        'Series_UID','Table','Input_row','Input_column','Year','Data_Type','Method','Source_Unit','Quantity_Type',
        'Source_Value','Area_Series_UID','Area_Value','Area_Unit','Accounting_Input','Conversion_Factor','Unit',
        'Value','P25','P50','P75','Required','Status','Assumption','Country','Activity_Series_UID',
        'Activity_Source_UIDs','Activity_Table','Activity_Row','Activity_Column','Activity_Unit','Activity_Basis',
        'Activity_Value','Activity_P25','Activity_P50','Activity_P75','Factor_Series_UID','Emission_Factor',
        'Factor_Unit','Factor_P25','Factor_P50','Factor_P75','Factor_Basis','Native_Amount','Native_P25',
        'Native_P50','Native_P75','Native_Unit','Source_Amount_UID','Driver_Status','Driver_Assumption',
        'Projection_Basis','Quantile_Interpretation','Quantile_Coverage_Status'],
    'LULUCF_Gas_Totals':['Scenario','Scenario_Order','ISO3','Country','Target_ID','Gas','Year','Data_Type','Method',
        'Series_UID','Table','Input_row','Input_column','Source_Unit','Source_Value','Unit','Mass_Conversion_Factor',
        'Value','P25','P50','P75','GWP100','GWP_Basis','CO2e_Unit','CO2e_Value','CO2e_P25','CO2e_P50','CO2e_P75',
        'Status','Assumption','Projection_Basis','Quantile_Coverage_Status'],
}
CSV_LAYOUT=['Scenario','Scenario_Order',*_RESULT_COLUMNS]


def frozen(frame,layout):
    """Columns of `frame` restricted to `layout`, in layout order."""
    return frame[[c for c in layout if c in frame.columns]]


def details_path(path):
    """Derive the second workbook name alongside the requested output path."""
    path=Path(path)
    return path.with_name(path.stem+'_details'+path.suffix)


def write(path,tables,csv=True):
    """Export the same tables to two workbooks without changing their contents.

    The requested path contains available MAIN_TABS in their listed order.
    Every other tab goes to <output_stem>_details.xlsx, retaining its previous
    relative order (with LULUCF_Activity_Factors first when present). Missing
    optional tables are not invented. A workbook is omitted if its group is empty.
    The existing Historical_and_all_forecasts CSV is unchanged. Return the main
    path, or the details path when there are no main tables (e.g. a pool-only audit).
    Both Excel files use the existing sheet formatting and streaming serializer.
    """
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    for name,frame in tables.items():
        if len(frame)>1_048_575 or len(frame.columns)>16_384:raise ValueError(f'{name} exceeds Excel limits. Reduce selection.')
    if not set(TABS)<=set(tables):raise ValueError('Missing original output tabs.')
    first=['Historical_and_all_forecast_reg','V4_Direct_Projected_Totals','LULUCF_Activity_Factors']
    previous_order=[name for name in first if name in tables]+[name for name in tables if name not in first]
    main_order=[name for name in MAIN_TABS if name in tables]
    detail_order=[name for name in previous_order if name not in MAIN_TABS]
    if main_order:_write_workbook(path,{name:frozen(tables[name],MAIN_LAYOUT[name]) for name in main_order},main_order)
    if detail_order:_write_workbook(details_path(path),tables,detail_order)
    if csv:frozen(tables['Historical_and_all_forecasts'],CSV_LAYOUT).to_csv(path.with_suffix('.csv'),index=False)
    return path if main_order else details_path(path)


def _write_workbook(path,tables,sheet_order):
    """Use the unchanged cell serializer for a selected ordered group of tabs."""
    workbook=Workbook(write_only=True)
    for name in sheet_order:
        frame=tables[name]
        if frame.empty and len(frame.columns)==0:frame=pd.DataFrame(columns=['Status'])
        sheet=workbook.create_sheet(name);sheet.freeze_panes='D2'
        sheet.sheet_view.showGridLines=False
        for i,column in enumerate(frame.columns,1):
            sheet.column_dimensions[get_column_letter(i)].width=18 if str(column).isdigit() else min(44,max(14,len(str(column))+2))
        cells=[]
        for column in frame.columns:
            cell=WriteOnlyCell(sheet,value=str(column));cell.font=Font(name='Arial',bold=True,color='FFFFFF')
            cell.fill=PatternFill('solid',fgColor='243D55');cells.append(cell)
        sheet.append(cells)
        for values in frame.itertuples(index=False,name=None):
            output=[]
            for column,value in zip(frame.columns,values):
                # Blank missing cells and convert numpy scalars to Excel-compatible Python values.
                if pd.isna(value):value=None
                elif isinstance(value,np.generic):value=value.item()
                cell=WriteOnlyCell(sheet,value=value)
                # Explicit text type prevents source strings being interpreted as formulas.
                if isinstance(value,str):cell.data_type='s'
                if isinstance(value,float):
                    if name=='Chronos_Precision_Adjustments' and str(column)!='Year':
                        cell.number_format='0.000000000000E+00'
                    else:
                        cell.number_format=('0.0000000000;[Red]-0.0000000000' if str(column) in
                            {'Emission_Factor','Factor_P25','Factor_P50','Factor_P75'} else '#,##0.000;[Red]-#,##0.000')
                output.append(cell)
            sheet.append(output)
        sheet.auto_filter.ref=f'A1:{get_column_letter(len(frame.columns))}{len(frame)+1}'
    workbook.save(path)
    # Lightweight integrity check: reopen and verify the exact ordered tab contract.
    book=load_workbook(path,read_only=True)
    try:
        if book.sheetnames!=sheet_order:raise RuntimeError('Written workbook is missing required tabs or has an incorrect tab order.')
    finally:book.close()
