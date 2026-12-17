"""Pool-derived country totals for the alternate regional output view.

The original model outputs remain the source of direct forecasts. Only the
alternate view uses these replacements; aggregation receives the same replaced
country rows, including a separately replaced baseline. Internal regional join
keys are kept stable, then the misleading GHG label is removed for presentation.
"""
import numpy as np
import pandas as pd
from model_core import RESULT
from activity_math import annotate_quantiles
from sector_routing import pool_countries,pipeline_for

VIEW='Historical_and_all_forecast_reg'
DIRECT='V4_Direct_Projected_Totals'
NATIONAL='LULUCF_Total_GHG'  # Internal join key shared with the Extended adapter.
SCOPE='CO2 only; calculated from mapped categories and HWP'


def country_views(tables):
    """Return alternate country rows and an archive of original V4 totals.

    Replace historical and forecast totals. Preserve detailed pool series and
    all non-LULUCF series. A missing mapping/required component never restores a
    direct national estimate. Missing mapping produces explicit unavailable rows.
    """
    countries=tables['Historical_and_all_forecasts'].loc[
        tables['Historical_and_all_forecasts'].Entity_Type.eq('Country')].copy()
    countries['Estimate_Basis']='Original source series'
    countries['Accounting_Scope']='As reported in source'
    countries['Target_ID']=''
    v4=set(pool_countries(tables['Country_Config']).ISO3)
    defs=tables.get('LULUCF_Total_Settings',pd.DataFrame())
    totals=tables.get('LULUCF_Pool_Totals',pd.DataFrame())
    ghg_defs=tables.get('LULUCF_GHG_Settings',pd.DataFrame())
    ghg_totals=tables.get('LULUCF_GHG_Totals',pd.DataFrame())
    selected=countries.ISO3.isin(v4)&countries.Pipeline.eq('V4')&countries.Sector.eq('LULUCF')
    # Table4 contains the direct land-category and national CO2/GHG totals.
    direct=selected&((countries.Table.eq('Table4')&countries.Input_column.isin(
        ['Net CO2 emissions/removals','Total GHG emissions/removals']))|countries.Variable.eq(NATIONAL))
    if not ghg_defs.empty:
        direct |= selected&countries.ISO3.isin(ghg_defs.ISO3)&countries.Table.eq('Table10s1')
    if not defs.empty:
        for _,d in defs.iterrows():
            direct |= selected&countries.ISO3.eq(d.ISO3)&countries.Table.eq(d.Reference_Table)&\
                countries.Input_row.eq(d.Reference_Row)&countries.Input_column.eq(d.Reference_Column)
    archive=countries.loc[direct].copy()
    archive['Estimate_Basis']='Directly projected total or reported historical total'
    archive['Accounting_Scope']='Direct source total; see Unit and Input_column'
    kept=countries.loc[~direct].copy()
    derived=[]
    for iso in sorted(v4):
        original=countries.loc[selected&countries.ISO3.eq(iso)]
        if original.empty:continue
        national=original.loc[original.Variable.eq(NATIONAL)]
        template=(national if not national.empty else original).iloc[0].to_dict()
        selection=tables['Country_Config'].loc[tables['Country_Config'].ISO3.eq(iso)].iloc[0]
        template.update(Projection_Start=selection.Projection_Start,Projection_End=selection.Projection_End)
        ds=defs.loc[defs.ISO3.eq(iso)] if not defs.empty else pd.DataFrame()
        ts=totals.loc[totals.ISO3.eq(iso)] if not totals.empty else pd.DataFrame()
        ghg=not ghg_defs.empty and iso in set(ghg_defs.ISO3)
        if ghg:
            ds=ghg_defs.loc[ghg_defs.ISO3.eq(iso)]
            ts=ghg_totals.loc[ghg_totals.ISO3.eq(iso)] if not ghg_totals.empty else pd.DataFrame()
        national_target='LULUCF_GHG' if ghg else 'LULUCF_CO2'
        if ds.empty or national_target not in set(ds.Target_ID):
            # Preserve the original calendar/method grid, with unavailable values.
            grid=national if not national.empty else original.drop_duplicates(['Year','Method'])
            for _,r in grid.iterrows():
                row=r.to_dict();row.update(Target_ID=national_target,Value=np.nan,P25=np.nan,P50=np.nan,P75=np.nan,
                    Point=np.nan,Aggregation_Value=np.nan,Coverage_Status=f'Unavailable calculated LULUCF total: no enabled {national_target} mapping for {iso}')
                derived.append(_metadata(row,iso,national_target,ghg))
            continue
        for _,t in ts.iterrows():
            d=ds.loc[ds.Target_ID.eq(t.Target_ID)].iloc[0]
            row=template.copy();row.update(t.to_dict())
            row.update(Table='Calculated LULUCF GHG' if ghg else 'Calculated LULUCF CO2',Input_row=d.Label,
                Input_column='Mapped CO2 + CH4 + N2O total' if ghg else 'Mapped CO2 total',
                Point=t.Value,Aggregation_Value=t.Value)
            derived.append(_metadata(row,iso,t.Target_ID,ghg))
    if derived:kept=pd.concat([kept,pd.DataFrame(derived)],ignore_index=True)
    return kept,archive


def _metadata(row,iso,target,ghg=False):
    row.update(Series_UID=f'PoolTotal:{iso}:{target}',Source_ID=f'PoolTotal:{iso}:{target}',
        Source_File='Effective LULUCF pool mapping',Source_Excel_Row=np.nan,Pipeline='V4',Sector='LULUCF',
        Variable=NATIONAL if target in ['LULUCF_CO2','LULUCF_GHG'] else f'LULUCF_{"GHG" if ghg else "CO2"}::{target}',
        Unit='MtCO2e/year' if ghg else 'MtCO2/year',Aggregation_Unit='MtCO2e' if ghg else 'MtCO2',Aggregation_Factor=1.,Additive=True,
        GWP_Basis=row.get('GWP_Basis','Explicit country GWP100') if ghg else 'Not applicable (CO2 only)',Entity_Type='Country',
        Estimate_Basis='Calculated from mapped components',
        Accounting_Scope='CO2 + CH4 + N2O; explicit country GWP100' if ghg else SCOPE,Target_ID=target)
    return row


def aggregation_inputs(countries):
    """Remove unavailable derived forecasts so the regional baseline can supply them.

    Country rows stay scenario-native and visibly unavailable. Existing invalid
    direct forecasts retain the original no-substitution rule.
    """
    hist=countries.loc[countries.Data_Type.eq('historical'),RESULT].copy()
    forecast=countries.loc[~countries.Data_Type.eq('historical')].copy()
    unavailable=forecast.Estimate_Basis.eq('Calculated from mapped components')&\
        ~np.isfinite(pd.to_numeric(forecast.Aggregation_Value,errors='coerce'))
    return hist,forecast.loc[~unavailable,RESULT].copy()


def finish_view(countries,regions,config):
    """Present totals without detailed V4:: source variables in this tab.

    Filtering is the last presentation step, after aggregation and scenario
    baseline fallback. Internal country inputs and all detailed tabs are kept.
    Calculated LULUCF category/national totals retain their own variable names.
    """
    regions=regions.copy();regions['Entity_Type']='Region'
    regions['Estimate_Basis']='Sum of member-country estimates'
    regions['Accounting_Scope']='As reported in member sources';regions['Target_ID']=''
    categories=regions.Variable.str.startswith('LULUCF_CO2::')
    regions.loc[categories,'Accounting_Scope']='CO2 only; sum of mapped category contributions'
    regions.loc[categories,'Target_ID']=regions.loc[categories,'Variable'].str.split('::').str[-1]
    ghg_categories=regions.Variable.str.startswith('LULUCF_GHG::')
    regions.loc[ghg_categories,'Accounting_Scope']='CO2 + CH4 + N2O; sum mapped category contributions'
    regions.loc[ghg_categories,'Target_ID']=regions.loc[ghg_categories,'Variable'].str.split('::').str[-1]
    selected={r.ISO3:pipeline_for(r,'LULUCF') for _,r in config.countries.iterrows()}
    native=countries.loc[countries.Variable.eq(NATIONAL)&countries.Pipeline.eq('V4')]
    with_gases=set(native.loc[native.Target_ID.eq('LULUCF_GHG'),'ISO3'])
    for region,g in config.members.groupby('Region'):
        pipelines={selected.get(iso) for iso in g.ISO3}
        mask=regions.ISO3.eq(region)&regions.Variable.eq(NATIONAL)
        v4_members={iso for iso in g.ISO3 if selected.get(iso)=='V4'}
        if v4_members and v4_members<=with_gases:
            regions.loc[mask,'Accounting_Scope']='CO2 + CH4 + N2O; sum mapped country totals' if pipelines=={'V4'} else 'Reported GHG totals; V4 uses mapped CO2 + CH4 + N2O'
            regions.loc[mask,'Target_ID']='LULUCF_GHG'
            if pipelines=={'V4'}:
                regions.loc[mask,['Unit','Aggregation_Unit']]=['MtCO2e/year','MtCO2e']
            continue
        if v4_members & with_gases:
            regions.loc[mask,'Accounting_Scope']='Mixed scope: some V4 totals CO2 only, others CO2 + CH4 + N2O'
            continue
        if pipelines=={'V4'}:
            regions.loc[mask,'Accounting_Scope']=SCOPE
            regions.loc[mask,'Target_ID']='LULUCF_CO2'
            regions.loc[mask,['Unit','Aggregation_Unit']]=['MtCO2/year','MtCO2']
        elif 'V4' in pipelines:
            regions.loc[mask,'Accounting_Scope']='Mixed scope: V4 CO2 only plus other members reported GHG'
    combined=pd.concat([countries,regions],ignore_index=True)
    if not pool_countries(config.countries).empty:
        # GHG would incorrectly describe CO2-only or mixed-scope national sums.
        combined.loc[combined.Variable.eq(NATIONAL),'Variable']='LULUCF_Total'
    annotate_quantiles(combined)
    return combined.loc[~combined.Variable.astype('string').str.startswith('V4::',na=False)].copy()
