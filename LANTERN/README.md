# NE gaps, national fallback and closure flags

The national LULUCF GHG total is now always produced for V4 countries.
`afolu_combined_results.xlsx` and its CSV keep exactly the same tabs and
columns (frozen in output_writer.MAIN_LAYOUT); all new information is in
`afolu_combined_results_details.xlsx`.

How gaps are handled:
- Rows that contain NE (not estimated) have Zero_Policy `Source_notation_NE`
  in lulucf_pool_config.xlsx (set by crf_import): NE counts as zero. The
  country's reported totals exclude what it did not estimate, so the
  calculated national total still matches them.
- A pool that is zero/NO/NE in every year before the projection start is
  projected as zero, even when its land area is not reported.
- A pool whose land area is never reported but whose amount is: the amount is
  projected directly instead of as area x factor.
- If a calculated national total is still unavailable, the direct projection
  of the reported national total (Table4 '4. Total LULUCF') is used. The
  Coverage_Status of that row starts with "Fallback:".

Where to look (details workbook):
- LULUCF_Data_Gaps: every pool, supplement or gas with NE or blank years, how
  history and projection were handled, and the affected land area (kha and %
  of national land). The size of an NE emission itself is unknown.
- LULUCF_GHG_Totals / LULUCF_Pool_Totals: new columns NE_Components,
  Gap_Treatment and Closure_Flag.
- LULUCF_GHG_Reconciliation / LULUCF_Reconciliation: Difference_Pct and
  Closure_Flag (OK / Review / Alert; forecasts show the worst historical flag).
  Limits are the Review_Pct, Review_Mt, Alert_Pct, Alert_Mt columns of
  LULUCF_GHG_Targets (defaults 1 %, 0.1 Mt, 5 %, 1 Mt; either limit triggers).
- LULUCF_Source_Crosscheck: calculated national GHG vs the LULUCF total in
  GHG-NDC-LTS-2026.xlsx, with the same flags. Differences can also come from
  submission year, GWP basis or scope.

# Generated pool mapping and notation keys

`lulucf_pool_config.xlsx` is now written by crf_import (prepare_crf.py or
pool_config_builder.py) for each processed country; earlier versions are in
`config_backups/`. See the crf_import README for the generation rules and the
per-country report.

New Zero_Policy `Source_notation` (notation.py): a cell made up only of NO, NA
and IE counts as zero; NE and blanks still block a total. Reported reference
totals (Table4, Table10s1) use the same rule. `Source_NO` and `Never` are
unchanged.

model_core.load_source now reads the input workbooks with
`keep_default_na=False`. Before, pandas silently turned the notation key `NA`
into a blank cell, so it was never available to the zero policies. Numeric
values are unchanged; `NA` cells now count in Notation_Or_Text_Cells.

Known limit (unchanged behaviour): a mapped pool whose activity area is not
reported (for example CAN other land area `NE,NO`) has no forecast even when
its history is all zero, because pool_drivers requires both activity and factor.

# Activity and factor projections for V4 pools

Independent country-sector routing is now available. See
COUNTRY_SECTOR_PIPELINES.md. Run `python main.py upgrade-config` once to add
LULUCF_Pipeline and Agriculture_Pipeline to your current country workbook, with
a backup. For example, set AUS to V4 for LULUCF and Extended for Agriculture.

Output layout: the main workbook contains Historical_and_all_forecast_reg,
V4_Direct_Projected_Totals, LULUCF_Pool_Components and LULUCF_Gas_Totals.
Every other tab is saved in afolu_combined_results_details.xlsx, with the same
contents and formatting. LULUCF_Activity_Factors leads the details workbook.
See OUTPUT_WORKBOOK_SPLIT.md. Run main.py as before after updating the code.

Latest correction and output cleanup: see ZERO_FACTOR_AND_OUTPUT_UPDATE.md.
Exactly zero mapped factors retain zero product bounds; valid medians are
calculated independently from outer bounds. Historical_and_all_forecast_reg
now omits detailed V4:: variables and retains calculated category/national
totals. All detailed outputs remain in their dedicated tabs.

Missing Australia totals in an earlier activity-factor output: see
AUS_TOTAL_FIX.md. The precision fix prevents tiny float32 quantile crossings
from discarding otherwise usable activity forecasts, and exports an audit in
Chronos_Precision_Adjustments. Rerun main.py after replacing the code.

See ACTIVITY_FACTOR_GUIDE.md for the current calculation method and output columns.
Chronos now forecasts mapped activity and annual factors separately; their
products feed the pool/category/national totals. HWP and CH4/N2O retain direct
projections. Keep the new pool_drivers.py and lulucf_activity_config.csv with
the updated controller. Existing run commands still work. Results are in
LULUCF_Activity_Factors and LULUCF_Pool_Components.

# Historical country pool checks

See COUNTRY_POOL_CHECKS.md. Run `python main.py pool-check --only CAN,RUS,TUR`.
Canada reconciles after explicit supplementary CO2; Russia/Turkey forest and
national reconstructions remain provisional with visible differences.

# CH4/N2O and combined GHG totals

See GAS_UPDATE.md. Install the updated lulucf_pool_config.xlsx along with the
code; keep existing country/scenario/input files. Gas-enabled V4 totals include
CO2, CH4 and N2O, with historical reconciliation to Table10s1.

# V4 calculated totals in the alternate output

See V4_OUTPUT_UPDATE.md for installation and output changes.
The alternate regional view uses mapped V4 combined GHG totals when enabled; original direct
totals are retained in V4_Direct_Projected_Totals.

# Australia pool accounting pilot

See AUSTRALIA_POOL_GUIDE.md. Start with `python main.py pool-check` to compare
actual Australian pool-derived CO2 totals with the reported historical values.
The companion lulucf_pool_config.xlsx supplies editable target/component mappings.
Country/scenario/input workbooks remain unchanged. The CO2-only results remain separately available; GAS_UPDATE.md describes the
combined CO2/CH4/N2O accounting.

# Regional baseline fallback update

`python main.py` now also writes `Historical_and_all_forecast_reg`. This second
combined view uses baseline Chronos2 member contributions when a scenario
Chronos2 row is absent. The original regional results remain strict.
See SCENARIO_GUIDE.md for provenance columns and baseline selection.

# Scenario update

See [SCENARIO_GUIDE.md](SCENARIO_GUIDE.md) for the new sequential scenario runs.
`python main.py` now reads `scenario_config.csv` when present. Edit that file to
select covariates from `Projection data`. The supplied SSP1 population/GDP examples
are included. Keep your existing country settings and inventory input files.
Use `python main.py run --single-run` for the previous unconditional workflow.

# AFOLU country projection controller

**Code documentation:** start with [CODE_GUIDE.md](CODE_GUIDE.md) for the full
workflow, function responsibilities, projection equations and the meaning of
each output tab. Every Python module, class and function now has explanatory
documentation, with comments beside the main modelling decisions. The latest
update also includes regional observed history in `Historical_and_all_forecasts`
and `Wide_value_for_plotting`; country forecasting logic and inputs are unchanged.

This project keeps two independent input datasets and selects a pipeline for
each country. It aggregates configured regions before writing one results
workbook. The supplied Excel inputs are included in `inputs/` and are unchanged.

## Quantile settings

Chronos2 now requests the 25th, 50th and 75th percentiles. Outputs use P25, P50
and P75 for countries and calculated regional member sums. Run main.py again
to generate the new estimates; renaming existing output bounds is insufficient.
The configuration workbook needs no new settings for this change.

## Start in PyCharm

1. Extract the complete ZIP. Keep the files and folders together.
2. Open `country_config.xlsx` and edit the `Countries` tab. Close Excel after saving.
3. Install requirements in your project interpreter:
   `python -m pip install -r requirements.txt`
4. Run `main.py`. You do not need to set PyCharm's working directory.
5. Results are written to `outputs/afolu_combined_results.xlsx` and an accompanying CSV.

The initial configuration selects **Extended for all 250 country/territory codes**,
with **Chronos2 and Linear_trend**, forecasts **2025–2060**, and uses Chronos2 as
the primary regional scenario. These are initial editable choices, not a
recommendation about forecast accuracy. The separate reported `EUA` aggregate
is disabled. Run a smaller selection first if you want to check model inference
on your own machine: `python main.py run --only KOR,AUS`.

## Independent commands

```bash
python main.py validate
python main.py prepare
python main.py run
python main.py run --only KOR,AUS
python main.py run --statistical-only
python main.py run --device cpu
```

`validate` checks the configuration and country availability without loading AI
packages or producing forecasts. `prepare` validates the existing V4 schema and
writes a hash-based checkpoint beside that dataset. An unchanged dataset is not
validated again unless `--force` is supplied. It does not run forecasting.

**Raw GHGI extraction is not implemented in this release.** The future CRT/NID
report parsers belong in `prepare_ghgi.extract_country_reports()`. Its explicit
extension point raises `NotImplementedError` if `--ghgi-dir` is used before a
parser is implemented. Reporting methodologies require separate parsing logic;
the preparation command does not pretend that copying a workbook extracts reports.

`--statistical-only` runs only statistical methods already enabled for each
country. Requested Chronos forecasts are omitted and logged in `Model_Errors`.
It does not substitute a different method. In particular, V4 produces no
forecasts in this mode because V4 is a Chronos-only pipeline. A regional
`Selected` scenario whose primary method is Chronos remains unavailable until
Chronos succeeds. For statistical regional testing, choose `Linear_trend` as
the countries' primary method or enable the regional `Linear_trend` scenario.

## Configuration

### Countries

- `LULUCF_Pipeline` and `Agriculture_Pipeline`: independent V4, Extended or Skip
  choices. V4 uses the detailed Data view.xlsx source; Extended uses the
  country-sector GHG-NDC-LTS-2026.xlsx source. Legacy Pipeline/Sectors remains
  a fallback for absent/blank sector selectors.
- `Projection_Start` and `Projection_End`: first and last forecast years for this
  country. Fitting uses only source values dated before the start year. If the
  start is earlier than the latest observations, later values are ignored for
  that selected trajectory and their count is reported in `Series_Status`.
- Method columns: TRUE/FALSE switches for Extended's eight implemented methods.
  V4 always runs Chronos2; switches are ignored for V4.
- `Primary_Method`: an enabled Extended method used when a region requests
  Selected. V4 sectors always use Chronos2 for Selected, independently of this
  shared field.
- `Sectors`: legacy comma-separated sector selection, used only where the new
  sector selector is absent/blank. The supplied V4 data contain LULUCF
  only. The supplied Extended adapter covers LULUCF and Agriculture; AFOLU source
  totals are excluded to avoid double counting their constituent sectors.
- `Min_Observations`: minimum numeric historical observations before the start.
- `GWP_Override`: optional declaration of the existing CO2-equivalent convention,
  for example AR5. It does not convert values. Verify the original inventory
  before setting this for V4; its supplied workbook does not identify that basis.
- Availability columns are informational; the pipeline verifies the actual source.

### Datasets

File paths are relative to the configuration file, or can be absolute. Each
pipeline has its own sheet, 1-based header row, and `History_Cap`. Defaults are
2023 for V4 and 2024 for Extended. Only the first plain historical year columns
are read; later NDC/scenario blocks are not interpreted as history. Update the
cap when adding genuine observations, not future numeric projections.

### Regions and Region_Members

EU27 is populated from the supplied workbook's 27 member-country codes.
Add other regions by entering their scenario definitions and member ISO3 codes.
`Selected` uses each member's primary forecast. A named method such as
`Linear_trend` requires that method to be selected for every member in the years
that member is being forecast. Before a member's start year, its observations
are used. Regional rows identify mixed historical/forecast periods.

The default regional variables are `LULUCF_Total_GHG` and
`Agriculture_Total_GHG`. Detailed V4 variables retain separate identifiers.
Blank `Variables` requests all additive variables; intensities, densities and
emission factors are not summed. No category detail is added to its own total.

V4 total LULUCF GHG and Extended total LULUCF GHG are explicitly mapped to the
same variable. `kt CO2e` scales to `MtCO2e`; `Tg CO2 e` and `MtCO2e` are treated
as equivalent mass units. Individual gas masses are not converted to CO2e.
Unit/GWP agreement is not required. Mixed normalized units and mixed or Unknown
GWP bases are permitted. Existing explicit unit factors remain; no extra unit or
GWP conversion is inferred. Mixed labels are shown as Mixed, with member labels
retained in Region_Coverage and Compatibility_Checks=Disabled.

A missing member, missing method/year, duplicate category or non-additive value
leaves the regional total unavailable. `Region_Coverage` lists the reason and
available member count. Its `Available_Member_Sum` is diagnostic and is not
published as the complete regional total. The pre-existing `EUA` record is not
an EU27 member and cannot be counted in that sum.

Regional central values are sums of country central estimates. Regional
P25/P50/P75 now sum the corresponding member columns after existing unit factors.
These are sums of member quantiles, not quantiles of a joint regional
distribution; Quantile_Interpretation records that meaning. Each column requires
a finite contribution from every member and a complete central total. Missing
quantiles leave only the affected column blank, with per-column counts and
missing codes in Region_Coverage. Historical contributions in mixed years are
fixed observed values for all three sums. Historical-only regional rows have
blank quantiles. Statistical methods normally provide P50 only; their missing
P25/P75 values are not replaced by zero or fabricated uncertainty bounds.

Regional observed history is calculated automatically from the selected
member-country histories, beginning in 1990 for the supplied inputs. It ends
before the first selected member begins forecasting, capped by the regional
End_Year. These rows use `Method=Historical` and `Data_Type=historical` and occur
once per region/variable/year, even when several regional scenarios are enabled.
The configured regional Start_Year still controls the scenario period; no extra
forecasts are added before it. With different country start years, any interval
between the observed-only history and a later regional Start_Year is not filled
with additional projections.

History is included in `Historical_and_all_forecasts`, `Regional_forecasts`,
`Region_Coverage` and the combined CSV. In `Wide_value_for_plotting`, the same
history appears beside each regional scenario. Completeness checks still
apply: missing, duplicate or non-additive values leave the total blank. Unit/GWP
differences do not block historical totals.
`Historical_data` and `All_Source_History` remain country-only tables.

## Outputs

All original tab names are retained: `Run_Info`, `Series_Status`,
`Forecast_Long`, `Forecast_Wide`, `Historical_Forecast`, `Model_Errors`,
`Historical_and_all_forecasts`, `Chronos2_forecasts`, `Statistical_forecasts`,
`Historical_data`, and `Wide_value_for_plotting`.

Additional tabs contain regional values and coverage, the exact configuration,
all source history and source-row diagnostics. `Historical_and_all_forecasts`
contains both country and region results. `Wide_value_for_plotting` places
history and forecasts together for each selected method. Original source files
remain unchanged. Series IDs include the pipeline and exact Excel row number.

Comparison tables use the Chronos median. The separate returned point estimate
is retained in `Point` and in the legacy `Forecast_Wide`/`Historical_Forecast`
views. Quantiles have not been validated for empirical coverage.

## Modules

- `main.py`: command selection and workflow controller.
- `prepare_ghgi.py`: independent preparation and future extraction hook.
- `pipeline_v4.py` and `pipeline_extended.py`: separate source adapters.
- `model_core.py`: shared configuration/data contracts and forecasting utilities.
- `aggregate_regions.py`: completeness-aware additive aggregation.
- `output_writer.py`: workbook and CSV export after aggregation.

## Validation performed

Configuration and adapters were checked against both actual supplied workbooks.
Regression checks exercise independent routing, selectable methods, country
start-year cutoffs, EU27 sums, unit scaling, missing members, permitted unit/GWP differences,
calendar gaps, output tabs and the preparation checkpoint. Chronos output was
simulated for these checks: actual model inference was not run in the delivery
environment because torch and chronos were unavailable. The statistical methods
operate on the actual country histories. No simulated forecasts are included in
this ZIP or presented as scientific results.

The project is a forecasting framework. It does not yet impose the physical
constraints or economic relationships of a land-use equilibrium model.


## Regional coverage notifications

In the output workbook, filter the `Coverage_Status` column to exclude
`Complete` to find affected regions, years, variables and methods. Notifications
name the member ISO3 codes and reasons. The same column appears in
`Historical_and_all_forecasts`, `Regional_forecasts` and `Region_Coverage`.
Unavailable central totals stay blank; missing quantiles are flagged separately
while valid central totals remain available.


Coverage warnings name the affected sector and variable and include any recorded
forecast failure. `Model_Errors` retains the offending years and P25/P50/P75
values for crossed quantiles. Rerun `main.py` to generate these diagnostics.
Crossed forecasts remain unavailable pending inspection of the recorded values.
