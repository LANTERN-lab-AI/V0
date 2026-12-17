"""Completeness-aware regional sums calculated before Excel export.

Match the same variable across configured member countries, using observed
history before each member's start and its selected forecast thereafter.
Every member must supply one additive value. Unit and GWP labels do not block
sums. Observed regional history is emitted once across projection scenarios."""
import numpy as np
import pandas as pd
from model_core import RESULT
from sector_routing import pipeline_for


def aggregate(config,history,forecasts,errors=None,baseline_forecasts=None,baseline_scenario=None):
    """Sum each enabled region/scenario/variable/year and report coverage.

    Args:
        config: Config containing regional definitions, member ISO3 codes and
            country routing, start years and primary methods.
        history, forecasts: Selected country results in the shared RESULT schema.
        errors: Optional Model_Errors table linking failed methods to variables/sectors.
        baseline_forecasts: Optional unconditional forecasts for a second regional view.
        baseline_scenario: Name used to identify substitutions in the output audit.
    Returns:
        (regional_results, coverage): DataFrames for values and member diagnostics.

    Selected uses Chronos2 for V4 sectors and Primary_Method for Extended sectors;
    a named method requires that
    specific method for all forecasted members. Blank Variables requests all
    additive variables present in the inputs. Exactly one matching row per member
    is required; duplicate categories do not get silently added. Countries marked
    Skip, missing years, non-numeric/non-finite values and non-additive rows prevent a complete
    total. Differing units and differing or Unknown GWP do not block totals.

    Values use Aggregation_Value in normalized mass units. Available_Member_Sum is
    only a diagnostic; it is not a certified complete total. Regional central sums
    are not predictive medians. P25/P50/P75 are sums of the matching member
    columns after existing unit factors, not quantiles of a joint distribution. Data_Type can be mixed
    when member projection start years differ. Existing explicit unit factors
    are retained, but no additional conversion is inferred. Mixed labels are
    reported in coverage. Historical years before the earliest country start
    are emitted once, with Method=Historical and blank projection metadata."""
    quantile_columns=('P25','P50','P75')
    quantile_note='Sum of member quantiles; not joint regional distribution quantiles'
    # Match failures by variable as well as country/method: a successful LULUCF
    # forecast must not hide an Agriculture failure for the same country.
    error_lookup={}
    if errors is not None and not errors.empty and {'ISO3','Variable','Method','Message'}<=set(errors):
        for _,error in errors.iterrows():
            key=(str(error.ISO3),str(error.Variable),str(error.Method))
            error_lookup.setdefault(key,[]).append(str(error.Message))
    countries=config.countries.set_index('ISO3')
    rows,coverage=[],[]
    emitted_history=set()
    for _,definition in config.regions.loc[config.regions.Enabled].iterrows():
        region=str(definition.Region).strip()
        members=config.members.loc[config.members.Region==region,'ISO3'].tolist()
        selected=countries.loc[members]
        specified=definition.get('Variables','')
        variables=[v.strip() for v in str(specified).split(',') if v.strip()] if pd.notna(specified) else []
        # Blank Variables opts into all additive variables, each summed separately.
        if not variables:
            variables=sorted(set(history.loc[history.Additive.astype(bool),'Variable']) |
                             set(forecasts.loc[forecasts.Additive.astype(bool),'Variable']))
        for variable in variables:
            labels=pd.concat([history.loc[history.Variable.eq(variable),'Sector'],
                              forecasts.loc[forecasts.Variable.eq(variable),'Sector']],ignore_index=True)
            sectors=sorted({str(v).strip() for v in labels.dropna() if str(v).strip()})
            if not sectors and errors is not None and {'Sector','Variable'}<=set(errors):
                sectors=sorted({str(v).strip() for v in errors.loc[errors.Variable.eq(variable),'Sector'].dropna() if str(v).strip()})
            sector=', '.join(sectors) if sectors else (variable.split('_Total_')[0] if '_Total_' in variable else variable)
            # Starts, skip decisions, Selected methods and baseline matching all
            # follow this variable's sector, not the other sector's route.
            enabled=selected.apply(lambda r:pipeline_for(r,sector)!='Skip',axis=1)
            starts=selected.loc[enabled,'Projection_Start']
            first_projection=int(starts.min()) if not starts.empty else None
            h=history.loc[history.Variable.eq(variable)&history.ISO3.isin(members)]
            f=forecasts.loc[forecasts.Variable.eq(variable)&forecasts.ISO3.isin(members)]
            # Extend observed history without extending the forecast window.
            years=set(range(int(definition.Start_Year),int(definition.End_Year)+1))
            if not h.empty and first_projection is not None:
                last_history=min(first_projection-1,int(definition.End_Year))
                years.update(range(int(h.Year.min()),last_history+1))
            for year in sorted(years):
                is_history=first_projection is not None and year<first_projection
                output_method='Historical' if is_history else str(definition.Method)
                if is_history:
                    key=(region,variable,year)
                    if key in emitted_history:continue
                    emitted_history.add(key)
                values,units,bases=[],set(),set()
                quantile_values={q:{} for q in quantile_columns}
                missing,issues=[],[]
                contributors=[]
                fallback_members=[]
                member_units,member_bases=[],[]
                nforecast=0
                for iso in members:
                    choice=countries.loc[iso]
                    pipeline=pipeline_for(choice,sector)
                    if pipeline=='Skip':
                        missing.append(iso);issues.append(f'{iso}: country configured as Skip');continue
                    # The region year can be historical for one member and forecast for another.
                    use_forecast=year>=int(choice.Projection_Start)
                    primary='Chronos2' if pipeline=='V4' else choice.Primary_Method
                    method=primary if definition.Method=='Selected' else definition.Method
                    pool=f.loc[f.ISO3.eq(iso)&f.Year.eq(year)&f.Method.eq(method)] if use_forecast else h.loc[h.ISO3.eq(iso)&h.Year.eq(year)]
                    # The second view substitutes only absent Chronos2 rows, never
                    # observed history, statistical methods or existing invalid rows.
                    if (use_forecast and method=='Chronos2' and pool.empty
                            and baseline_forecasts is not None):
                        candidate=baseline_forecasts.loc[
                            baseline_forecasts.ISO3.eq(iso)&baseline_forecasts.Variable.eq(variable)&
                            baseline_forecasts.Year.eq(year)&baseline_forecasts.Method.eq('Chronos2')&
                            baseline_forecasts.Pipeline.eq(pipeline)]
                        if len(candidate)==1:
                            record=candidate.iloc[0]
                            try:baseline_value=float(record.Aggregation_Value)
                            except (TypeError,ValueError,OverflowError):baseline_value=np.nan
                            if bool(record.Additive) and np.isfinite(baseline_value):
                                pool=candidate
                                fallback_members.append(iso)
                        elif len(candidate)>1:
                            issues.append(f'{iso}: duplicate baseline Chronos2 source variable')
                    # A missing or duplicate matching category makes a member unavailable.
                    if len(pool)!=1:
                        missing.append(iso)
                        if len(pool)>1:
                            issues.append(f'{iso}: duplicate source variable')
                        else:
                            failure=error_lookup.get((iso,variable,str(method)),[]) if use_forecast else []
                            issues.append(f'{iso}: {method} forecast failed ('+' | '.join(failure)+')'
                                if failure else f'{iso}: missing {method if use_forecast else "historical"} value')
                        continue
                    record=pool.iloc[0]
                    if not bool(record.Additive):
                        missing.append(iso);issues.append(f'{iso}: non-additive variable');continue
                    try:member_value=float(record.Aggregation_Value)
                    except (TypeError,ValueError,OverflowError):member_value=np.nan
                    if not np.isfinite(member_value):
                        missing.append(iso);issues.append(f'{iso}: missing or invalid numeric value');continue
                    values.append(member_value)
                    # Observed contributions are fixed values in mixed years.
                    # Forecast quantiles must be supplied; missing ones are never zero.
                    for q in quantile_columns:
                        if not use_forecast:
                            contribution=member_value
                        else:
                            try:contribution=float(record.get(q,np.nan))*float(record.Aggregation_Factor)
                            except (TypeError,ValueError,OverflowError):contribution=np.nan
                        if np.isfinite(contribution):quantile_values[q][iso]=contribution
                    units.add(str(record.Aggregation_Unit))
                    bases.add(str(record.GWP_Basis))
                    member_units.append(f'{iso}:{record.Aggregation_Unit}')
                    member_bases.append(f'{iso}:{record.GWP_Basis}')
                    contributors.append(f'{iso}:{method if use_forecast else "Historical"}'+
                        (f'[{baseline_scenario}]' if iso in fallback_members else ''))
                    nforecast+=int(use_forecast)
                # Unit/GWP agreement is not enforced. Member completeness remains required.
                complete=not missing and not issues and len(values)==len(members)
                total=sum(values) if complete else np.nan
                # Completeness is checked separately for each reported quantile.
                quantile_totals={q:sum(quantile_values[q].values())
                    if complete and not is_history and len(quantile_values[q])==len(members)
                    else np.nan for q in quantile_columns}
                quantile_coverage={}
                for q in quantile_columns:
                    missing_quantile=[iso for iso in members if iso not in quantile_values[q]]
                    quantile_coverage[q+'_Available_Members']=0 if is_history else len(quantile_values[q])
                    quantile_coverage[q+'_Missing_ISO3']='' if is_history else ','.join(missing_quantile)
                    quantile_coverage[q+'_Status']='Not applicable (historical)' if is_history else (
                        'Complete' if complete and not missing_quantile else
                        'Unavailable: incomplete member quantiles or central total')
                unit=next(iter(units)) if len(units)==1 else ('Mixed' if units else '')
                basis=next(iter(bases)) if len(bases)==1 else ('Mixed' if bases else '')
                dtype='forecast' if nforecast==len(members) else ('historical' if nforecast==0 else 'mixed')
                status='Complete' if complete else 'Unavailable: missing or invalid member values'
                # Human-readable notification travels with each region/variable/year/method.
                # Keep central Status separate: unavailable bounds do not invalidate Value.
                if not complete:
                    coverage_status=(f'Unavailable regional estimate [{region}; Sector={sector}; Variable={variable}]: '
                                     + '; '.join(issues))
                else:
                    unavailable_quantiles=[f'{q}: {quantile_coverage[q+"_Missing_ISO3"]}'
                        for q in quantile_columns if quantile_coverage[q+'_Missing_ISO3']]
                    coverage_status=(f'Partial quantile coverage [{region}; Sector={sector}; Variable={variable}]: central estimate complete; '
                        'missing or invalid member quantiles ('+'; '.join(unavailable_quantiles)+')'
                        if not is_history and unavailable_quantiles else 'Complete')
                fallback_metadata={}
                if baseline_forecasts is not None:
                    fallback_metadata={'Baseline_Scenario':baseline_scenario or '',
                        'Baseline_Fallback_ISO3':','.join(fallback_members),
                        'Baseline_Fallback_Count':len(fallback_members)}
                    if fallback_members:
                        coverage_status+=(f'; baseline fallback [{baseline_scenario}] for '
                            f'Sector={sector}, Variable={variable}: '+','.join(fallback_members))
                    if not complete and not is_history:
                        coverage_status+='; baseline fallback could not supply every missing member'
                coverage.append({'Region':region,'Sector':sector,'Variable':variable,'Year':year,'Method':output_method,
                    'Expected_Members':len(members),'Available_Members':len(values),'Forecast_Members':nforecast,
                    'Historical_Members':len(values)-nforecast,'Missing_ISO3':','.join(missing),
                    'Issues':'; '.join(issues),'Status':status,'Coverage_Status':coverage_status,'Unit':unit,'GWP_Basis':basis,
                    'Available_Member_Sum':sum(values) if values else np.nan,
                    'Member_Methods':';'.join(contributors),'Member_Units':';'.join(member_units),
                    'Member_GWP_Bases':';'.join(member_bases),'Compatibility_Checks':'Disabled',
                    'Quantile_Interpretation':'Not applicable (historical)' if is_history else quantile_note,
                    **quantile_coverage,**fallback_metadata})
                metadata={c:'' for c in RESULT}
                metadata.update({'Series_UID':f'Region:{region}:{variable}','ISO3':region,
                    'Country':str(definition.get('Name',region)),'Pipeline':'Regional sum',
                    'Source_File':'Selected member-country results','Source_Excel_Row':np.nan,
                    'Sector':sector,
                    'Variable':variable,'Unit':unit,'GWP_Basis':basis,
                    'Aggregation_Unit':unit,'Aggregation_Factor':1.,'Additive':True,
                    'Year':year,'Data_Type':'historical' if is_history else dtype,'Method':output_method,'Value':total,
                    **quantile_totals,'Point':total,
                    'Aggregation_Value':total,'Projection_Start':np.nan if is_history else int(definition.Start_Year),
                    'Projection_End':np.nan if is_history else int(definition.End_Year),'Coverage_Status':coverage_status,
                    'Quantile_Interpretation':'Not applicable (historical)' if is_history else quantile_note,
                    **fallback_metadata})
                # Report member-quantile sums without labelling them as a joint uncertainty interval.
                rows.append(metadata)
    extra=['Baseline_Scenario','Baseline_Fallback_ISO3','Baseline_Fallback_Count'] if baseline_forecasts is not None else []
    return pd.DataFrame(rows,columns=RESULT+['Coverage_Status','Quantile_Interpretation']+extra),pd.DataFrame(coverage)
