# Guide to the AFOLU projection code

This guide explains how the Python files work together and where to make future
changes. The code now contains module descriptions, function/class docstrings
and comments beside the main modelling decisions. Mapped V4 pool forecasts use
separate activity and factor projections, with explicit gas/HWP exceptions.
ZERO_FACTOR_AND_OUTPUT_UPDATE.md describes independent medians, zero-factor
bounds and the presentation filter for detailed V4:: variables.

## 1. Where to start

Read the files in this order:

| File | Responsibility | Main entry points |
| --- | --- | --- |
| `main.py` | Select a command and coordinate the full workflow | `main`, `validate`, `execute` |
| `sector_routing.py` | Resolve per-sector choices and build adapter-specific selections | `pipeline_for`, `selections`, `pool_countries` |
| `upgrade_country_config.py` | Add the two selectors with backup, without forecasts | `upgrade` |
| `pipeline_v4.py` | Route detailed GHGI source series | `load`, `run` |
| `pipeline_extended.py` | Route country-sector totals and selected methods | `load`, `run` |
| `model_core.py` | Validate settings, load sources and calculate forecasts | `read_config`, `load_source`, `run_adapter`, `stats_values`, `ChronosRunner` |
| `activity_math.py` | Shared activity-factor products and independent quantile coverage | `product`, `annotate_quantiles` |
| `aggregate_regions.py` | Sum country results and audit completeness; permit differing unit/GWP labels | `aggregate` |
| `output_writer.py` | Build output views and write Excel/CSV | `wide_trajectory`, `build_tables`, `write` |
| `prepare_ghgi.py` | Independent preparation checkpoint and future report reader | `prepare`, `extract_country_reports` |
| `tests/test_controller.py` | Check routing, cutoffs, aggregation and exports | `ProjectTests`, `FakeChronos` |

The two pipeline files are intentionally small. They select their own dataset
and assigned countries, then call shared utilities. This avoids maintaining
duplicate implementations of the same configuration and forecasting logic.

## 2. What happens when main.py runs

`main()` reads the command-line options. With no command, it chooses `run`.

For a forecast run, `execute()` performs these operations:

1. Read and validate `country_config.xlsx`.
2. If `--only` was supplied, mark other countries Skip **in memory** for this run.
3. Create a lazy `ChronosRunner`; the model is loaded only when first requested.
4. Load the V4 source, keep its provenance, and forecast countries assigned V4.
5. Load the separate Extended source and forecast countries assigned Extended.
6. Combine the resulting country tables under a shared column schema.
7. Call `aggregate()` to calculate regional history, scenario results and coverage.
8. Call `build_tables()` to assemble the 19 Excel views.
9. Call `write()` to export the main and details workbooks and the unchanged combined long-table CSV.

The adapters share a cached Chronos model but never combine the two datasets
into one country history. Both sources are loaded and audited even when only
one has countries selected for forecasting.

`execute(..., export=False)` returns the tables without saving them. This is
useful for inspection or another Python application. The optional `pipeline`
argument injects a test model; ordinary users leave it unset.

## 3. Independent commands and file locations

Run these commands in the folder containing `main.py`:

```bash
python main.py validate
python main.py prepare
python main.py run
python main.py run --only KOR,AUS --statistical-only
python main.py run --device cpu
python main.py run --output outputs/my_scenario.xlsx
python -m unittest discover -s tests -v
```

| Command or option | Meaning |
| --- | --- |
| `validate` | Check configuration and country presence in each assigned source; no model inference or result export |
| `prepare` | Validate/checkpoint the existing V4 workbook; return without forecasting |
| `run` | Forecast configured countries, aggregate regions and export results |
| `--config PATH` | Use a different configuration workbook |
| `--output PATH` | Set the export destination; an existing file at that path is overwritten |
| `--only KOR,AUS` | Restrict this run to these ISO3 codes without editing Excel |
| `--statistical-only` | Omit requested Chronos forecasts, log their omission and retain enabled statistical methods |
| `--device auto/cpu/cuda` | Choose Chronos device; auto checks CUDA, otherwise uses CPU |
| `--v4-target PATH` | Set the workbook checked by the preparation command |
| `--force` | Recheck preparation despite an unchanged hash |
| `--ghgi-dir PATH` | Invoke the future raw-report reader; currently raises NotImplementedError |

Default configuration, input and output locations are anchored to the project
folder. Dataset `File` entries are resolved relative to the configuration
workbook. An explicitly supplied relative `--output` or other CLI path follows
the terminal/PyCharm working directory.

`--statistical-only` does not turn on Linear_trend automatically. V4 is
Chronos-only, so V4 has no forecasts in this mode. A regional Selected scenario
with Chronos2 as a member's primary method also remains unavailable. For a
statistical test, enable Linear_trend in the country settings and choose it as
Primary_Method, or enable a regional Linear_trend scenario.

## 4. How settings are interpreted

`read_config()` reads four operational sheets: Countries, Datasets, Regions and
Region_Members. Methods and Instructions explain the workbook but are not
operational inputs. `table()` searches the first twelve rows for the required
configuration header labels, allowing explanatory rows above the tables.

| Country field | How the code uses it |
| --- | --- |
| `ISO3` | Country selection key, stripped and converted to uppercase |
| `Country` | Display name in outputs |
| `LULUCF_Pipeline`, `Agriculture_Pipeline` | V4, Extended or Skip, independently per sector |
| `Pipeline` | Legacy fallback when a sector selector is blank/absent |
| `Projection_Start` | First forecast year; training cutoff is the previous year |
| `Projection_End` | Last forecast year, inclusive |
| Method flags | Extended method choices; V4 always requests Chronos2 |
| `Primary_Method` | Enabled Extended method for regional Selected; V4 always selects Chronos2 |
| `Sectors` | Legacy sector filter used only by the fallback routing |
| `Min_Observations` | Minimum numeric observations before Projection_Start |
| `GWP_Override` | Verified declaration of the existing CO2e convention; does not convert values |

`flag()` accepts booleans and common true/false spellings; blank cells mean
False. An unknown spelling raises an error. Duplicate country or member rows
are rejected. Selected countries require valid integer years, at least two
observations as the eligibility threshold, and an enabled primary method.

`validate()` checks selected country presence after loading the sources. It is
not a full inventory QA/QC procedure: individual series eligibility, missing
requested sectors and model errors are reported during a run.

## 5. From source Excel to model series

`load_source()` uses each pipeline's Datasets row: File, Sheet, Header_Row and
History_Cap. Header_Row uses Excel numbering: row 1 means the first row. In the
supplied files, V4's header is row 5 and Extended's header is row 12.

Only plain annual labels from 1990 up to History_Cap become historical columns.
Suffixed scenario/NDC columns are excluded. The supplied caps are 2023 for V4
and 2024 for Extended. Updating a cap should mean adding actual observations,
not including future scenario values in fitting.

V4 retains detailed table/row/column categories. Its exact Table4 total LULUCF
GHG row is explicitly mapped to `LULUCF_Total_GHG`. Extended keeps only LULUCF
and Agriculture rows, mapped to `LULUCF_Total_GHG` and
`Agriculture_Total_GHG`. It excludes overlapping AFOLU totals. The program does
not reconstruct sector totals by adding detailed subcategories.

`Source_Excel_Row` is captured before filtering. `Series_UID` combines pipeline
and original row number, because the original ID can repeat. `Source_ID` keeps
the original ID separately. Row-based UIDs remain traceable to that workbook;
inserting/reordering source rows can change them in a later source version.

Numeric conversion changes reporting notation/text to NaN for computation,
counts those cells for auditing, and rejects infinite numeric observations.
It does not replace missing observations with zero. The original source files
remain unchanged and retain the reporting text.

## 6. The shared data contract

In `model_core.py`, BASE, RESULT and ERRORS are lists of expected table columns.

| Column/group | Meaning |
| --- | --- |
| BASE metadata | Series identity, country, pipeline, source row, category, units and aggregation attributes |
| `Year` | Calendar year of the observation or forecast |
| `Data_Type` | historical, forecast, or mixed for a region containing both |
| `Method` | Historical, an individual forecast method, or regional scenario |
| `Value` | Country central value in its original units; regional sum of Aggregation_Value after existing factors, possibly labelled Mixed |
| `P25`, `P50`, `P75` | Chronos marginal quantiles; statistical P50 repeats Value, and statistical outer bounds are blank |
| `Point` | Separate Chronos point prediction when returned, otherwise P50; deterministic value for statistical methods |
| `Aggregation_Value` | Value multiplied by Aggregation_Factor |
| `Projection_Start`, `Projection_End` | Country/scenario forecast range |
| ERRORS metadata | Country/pipeline/series/method plus failure type and message |

`source_history()` unpivots the configured source history into annual rows for
All_Source_History. It includes skipped countries and later observations beyond
a selected training cutoff, but only within the configured historical cap.
Wholly non-numeric series have no history rows; Source_Status still audits them.

## 7. Country-specific training cutoffs

For a country starting in 2020, `run_adapter()` constructs its model context
from 1990 through 2019. Source observations dated 2020 or later are excluded
from fitting even if present in the input workbook. This permits historical
forecast comparisons without leaking later observations into the model.

The context contains every calendar year, with NaN where data are missing.
Eligibility counts only numeric pre-start observations. Series_Status records
Training_Cutoff, Last_Observed_Year, Numeric_Observations and
Ignored_Later_Observations. Selected historical output ends before the start;
All_Source_History retains the separately archived later actual values.

If the latest observation is earlier than the cutoff, trailing missing years
remain in the context. The statistical methods each handle this gap according
to their own definitions below.

## 8. Statistical projection methods

`stats_values()` receives only the pre-start context. Let `s` be the requested
start year, `t` a forecast year, and `(a, v_a)` / `(b, v_b)` the first and last
finite historical observations. All year differences use calendar years.

| Method label | Calculation |
| --- | --- |
| `Linear_trend` | Fit ordinary least squares to all finite observations against year minus a; evaluate the fitted line at t |
| `Drift_trend` | `v_b + (v_b - v_a) / (b - a) * (t - b)` |
| `Mean_last_5_years` | Mean of finite observations in s-5 through s-1; constant through the forecast |
| `Mean_last_10_years` | Mean of finite observations in s-10 through s-1; constant through the forecast |
| `Moving_average_10_years` | Recursively average finite values in the ten preceding calendar years, including earlier predictions |
| `Last_observation_carried_forward` | Hold v_b constant |
| `CAGR_trend_positive_only` | If every finite historical value is positive, use `g = (v_b / v_a) ** (1 / (b - a))`, then `v_b * g ** (t - b)`; otherwise NaN |

Fixed means use calendar windows, not the last five or ten available cells.
The recursive moving average begins immediately after the last observation,
so intervening missing years before s receive recursive internal predictions.
Only s through Projection_End are returned as forecast rows.

Negative values, such as LULUCF sinks, are preserved in applicable methods.
CAGR deliberately does not apply to negative/zero contexts. Missing windows or
non-finite calculations produce NaN, not zero. The deterministic methods do not
calculate uncertainty intervals; their P50 and Point simply repeat Value.

## 9. Chronos2 inference and failure handling

`ChronosRunner.get()` imports torch/chronos and loads `amazon/chronos-2` on first
use. auto selects CUDA if available, otherwise CPU. It does not automatically
select Apple's MPS backend. A loading failure is cached, avoiding repeated
weight-loading attempts.

`run_adapter()` groups jobs by identical start/end years. It submits up to 300
series per outer chunk; the Chronos API's internal batch_size is 256. Each
series has its own ID, timestamps and targets. If a chunk fails, the adapter
retries each series individually and records persistent failures in Model_Errors.
Enabled statistical alternatives remain available.

`predict()` requests the 0.25, 0.5 and 0.75 quantiles. It normalizes output column
labels and checks that every requested series and year is returned, values are
finite, and quantiles are ordered. These are structural checks, not evidence
of predictive skill or interval calibration.

Comparison tables use P50 as the central Chronos Value. A separate returned
point prediction remains in Point and legacy wide views. If the API supplies
no separate point prediction, Point is set to P50.

## 10. Regional sums and scientific safeguards

`aggregate()` iterates enabled regional scenarios, selected variables and
years. Region_Members supplies ISO3 membership. For each member:

1. Before its Projection_Start, use that year's selected historical value.
2. From its Projection_Start, use Primary_Method for Selected scenarios, or
   the explicitly named regional method.
3. Require exactly one finite, additive matching variable/year/method record.

The aggregator also emits earlier observed-only regional history. Its calendar
range begins at the earliest selected member-history year (1990 for the supplied
inputs), ends before the earliest selected member projection start, and is capped
at the regional End_Year. Historical totals use `Method=Historical`,
`Data_Type=historical` and blank projection-range fields. They are emitted once
per region/variable/year across all enabled scenarios. The original Start_Year
to End_Year scenario window remains in effect; extra forecast or mixed years
before Start_Year are not generated. If country starts differ and the regional
Start_Year is later than the earliest country start, that intermediate interval
can therefore remain outside the output window.

Missing observations leave historical region values blank, with reasons in
Region_Coverage. Unit/GWP differences do not block historical totals. Only selected country histories
are used, so ignored later observations are not reintroduced and skipped
countries cannot silently supply a complete regional total.

`aggregation_unit()` supports explicit mass scaling. For CO2e totals,
kt CO2e becomes MtCO2e using 0.001; Tg CO2e equals MtCO2e. Individual gas masses
stay gas-specific. No gas-to-CO2e or GWP-basis conversion is inferred. Other
listed additive units retain their units. If normalized units still differ,
the Aggregation_Value numbers are summed with Unit=Mixed; no extra conversion
is inferred.

Unit/GWP agreement is not required. Different normalized units and different or
Unknown GWP bases are allowed; differing labels are shown as Mixed.
Region_Coverage retains Member_Units and Member_GWP_Bases and records
Compatibility_Checks=Disabled. GWP_Override is a declaration
of an already verified convention, not a numerical conversion. Verify the
inventory basis before using it, particularly for the supplied V4 source.

Missing/skipped members, duplicate category rows, missing methods/years,
non-additive values leave the region Value blank (NaN).
Region_Coverage reports missing codes, issues, expected/available member counts
and each contributor's method. Available_Member_Sum is a diagnostic only; it
can exist even when members are missing; unit/GWP labels do not suppress it.

Regional central estimates are sums of member central estimates. The sum of
country medians is not necessarily a regional predictive median. Regional
P25/P50/P75 now sum each corresponding member column after the existing unit
factors. Each column requires all member contributions to be finite and the
central total to be complete. Missing member quantiles leave that column blank;
Region_Coverage records per-column availability counts, missing ISO3 codes and
status. Historical contributions in mixed years are fixed observed values,
while historical-only regional rows have blank quantiles. Statistical methods
usually provide P50 only; no P25/P75 values are fabricated.

Quantile_Interpretation in regional/combined outputs and coverage identifies
these as member-quantile sums. They are not a dependence-aware uncertainty
interval. Estimating true regional uncertainty would require a joint
distribution. Mixed historical/forecast member years
are labelled mixed. The reported EUA source aggregate is excluded from EU27
membership to avoid counting it alongside its constituent states.

## 11. What each Excel tab contains

`build_tables()` prepares these views; `write()` exports them in this order.
Original tab names are preserved, but all views use the controller's shared
metadata structure.

| Tab | Content |
| --- | --- |
| Historical_and_all_forecasts | Selected country history, every country forecast method, regional observed history and regional scenarios; Entity_Type distinguishes countries/regions |
| Wide_value_for_plotting | Year columns per series/method, with country history repeated beside each produced forecast trajectory and region values included |
| Regional_forecasts | Regional history plus scenario values and coverage status; keeps its existing tab name |
| Region_Coverage | Member availability, missing codes, reported member unit/GWP labels and diagnostic available-member sums |
| Chronos2_forecasts | Country Chronos results using P50 as Value, with quantiles and Point retained |
| Statistical_forecasts | Country deterministic method results |
| Historical_data | Selected country history before each country's projection start |
| Forecast_Long | Legacy-named long view of country Chronos results, with P50 as Value |
| Forecast_Wide | Legacy country Chronos year columns using Point |
| Historical_Forecast | Legacy country Chronos history-plus-forecast view using Point |
| Run_Info | Paths, settings, counts and interpretation notes for this run |
| Series_Status | Eligibility, training cutoff, ignored later observations and inference status |
| Model_Errors | Missing country/sector and failed/omitted model-method diagnostics |
| Country_Config | Effective country settings, including any --only restriction |
| Region_Definitions | Regional scenarios and variables |
| Region_Members | Region membership used for the run |
| Dataset_Config | Source locations, headers and historical caps |
| All_Source_History | Source archive independent of forecasting selection/cutoffs, within source caps |
| Source_Status | Source-row provenance and numeric/text counts, including wholly non-numeric series |

The writer checks Excel's row/column limits before saving, writes missing values
as blank cells, and writes strings explicitly as text. Streaming avoids holding
millions of Excel cell objects, although DataFrames still occupy memory.
After saving, it reopens the workbook to verify the ordered tab list. The CSV
contains only Historical_and_all_forecasts, without Excel formatting or other
tabs. Existing destinations are overwritten; use a new --output for each run
you want to retain.

## 12. Independent GHGI preparation and future extensions

`prepare()` currently expects the supplied V4 layout: sheet Data, header row 5,
and the required category/identity/unit columns. This preparation check has a
fixed layout; it does not read the Datasets worksheet. It hashes the workbook
contents and writes an adjacent .preparation.json checkpoint. An unchanged
file reuses the checkpoint unless --force is supplied. It does not alter the
workbook or run forecasts.

`extract_country_reports()` is a deliberate NotImplementedError hook for future
CRT/NID readers. A real implementation will need report-specific parsing,
category mapping, notation handling and provenance, producing the V4 schema
before preparation validation. Using --ghgi-dir does not currently extract data.

| Desired change | Main locations to update |
| --- | --- |
| Select countries, methods, years or regions | country_config.xlsx, normally no Python edits |
| Add a deterministic projection method | METHODS, stats_values, matching configuration column/documentation; update validation/tests |
| Add a different input schema | load_source or a dedicated loader behind the relevant adapter |
| Import raw GHGI reports | extract_country_reports; coordinate its output layout with prepare/load_source |
| Add physical constraints or category reconciliation | Design an explicit transformation after forecasts and before regional aggregation; retain unconstrained values and audit adjustments |
| Estimate regional uncertainty | Add a joint uncertainty/dependence treatment before export; distinguish it from the reported sums of member quantiles |
| Add a result tab | build_tables and TABS; keep export checks aligned |

## 13. Tests and current limits

Run `python -m unittest discover -s tests -v` from the project folder. The eleven
tests use the supplied source datasets. FakeChronos generates clearly synthetic
values to check the controller contract without downloading model weights.
Tests cover default source/configuration counts, full Extended routing and EU27
sums, mixed pipelines and cutoffs, mass scaling/export tabs, missing-member
regional totals and permitted mixed unit/GWP sums, calendar-aware statistics and independent preparation reuse.

The added regression check verifies one shared history across multiple regional
scenarios, permitted mixed unit/GWP history and blank totals for missing historical members, and the
actual saved Excel/CSV values in Historical_and_all_forecasts and plotting views.

These checks do not assess forecast accuracy or validate actual Chronos model
inference. The framework currently projects supplied series; it does not yet
implement land competition, economic equilibrium, policy response or physical
constraints. Raw report extraction and joint regional uncertainty remain future
work. Original inputs and configuration are included unchanged in the project.

The regional-quantile regression check covers scaled Chronos sums, Selected
scenarios, fixed observed contributions in mixed years, deterministic-method
missing bounds, zero quantiles, incomplete members and saved Excel output.

The Chronos request is now [0.25, 0.50, 0.75]. New forecasts must be generated
with the model; old output bounds cannot be renamed to obtain quartiles. The
request/response regression check verifies numeric, q-prefixed, lowercase and
uppercase labels, and rejects legacy or crossed quantile responses. Full model
inference was not run in the delivery environment; integration uses a mock model.


### Regional coverage notifications

Filter `Coverage_Status` to values other than `Complete` in
`Historical_and_all_forecasts`, `Regional_forecasts`, or `Region_Coverage`.
Each affected row identifies its region, variable, year and method. The status
names member ISO3 codes and reasons: missing data/method, skipped country,
duplicate matching rows, non-additive variables, or invalid numeric values
(including NaN, infinity and non-numeric text). The complete regional estimate
stays blank if any central member value is unavailable.

If only quantiles are unavailable, `Partial quantile coverage` lists the affected
P25/P50/P75 columns and member codes while retaining the valid central sum.
Statistical methods without outer quantiles are also identified this way; their
central estimate remains usable. Historical-only rows do not require quantiles.
`Region_Coverage.Status` retains its central-estimate completeness meaning;
`Region_Coverage.Coverage_Status` contains the detailed combined notification.
Unit/GWP differences continue to be permitted. No partial sum is substituted
for a complete regional estimate.


### Sector-specific forecast failures

`Coverage_Status` notifications explicitly include `Sector` and `Variable`, as
well as region and member ISO3 codes. Missing forecasts are matched to
`Model_Errors` by country, variable and method. A successful LULUCF forecast does
not substitute for a missing Agriculture forecast. The controller supplies its
error table to regional aggregation; direct callers can pass `errors=...`.

`Model_Errors` now includes `Sector` and `Variable`. Crossed-quantile messages
retain every rejected row's series ID, year, P25/P50/P75 values and signed gaps
(P25 minus P50 and P50 minus P75). A positive gap identifies an ordering failure.
The same error evidence is included in the affected regional status.
Forecasts with crossed quantiles remain rejected; no tolerance or automatic
reordering has been introduced. Previously rejected values cannot be recovered
from older output workbooks: rerun forecasts to collect the new diagnostics.


## Sequential scenario extension

`scenario_controller.py` invokes `main.execute` once per enabled scenario, in
explicit order, sharing model weights while creating a separate covariate provider
for each run. `scenario_covariates.py` reads wide CSV/XLSX/XLSM tables, validates
keys, applies bounded annual interpolation/explicit scaling/log transforms,
and aligns country inputs with individual forecast horizons. ChronosRunner
passes future covariates through `future_df`. Failures remain series-specific.

Each scenario creates the original 19 output views independently. Only after
pivoting/aggregation are results labelled and concatenated. The scenario workbook
has 24 tabs; the single-run path retains 19. Common source/configuration tabs
are not duplicated. `prepare` remains independent. See SCENARIO_GUIDE.md for
configuration columns, historical-data policies, examples and limitations.
The complete suite now has 21 regression tests; all inference tests use mocks.


## Second regional view with baseline substitutions

The scenario controller now recomputes regions after collecting all scenario
results. It supplies unconditional `baseline_forecasts` to `aggregate_regions.aggregate`
only for the additional `Historical_and_all_forecast_reg` view. The optional
argument leaves the original strict aggregation contract unchanged. Empty
Chronos2 member matches may use one valid baseline match in the same pipeline,
country, variable and year. It does not replace existing invalid/duplicate rows
or historical/statistical contributions. Provenance is retained per regional
row and in Scenario_Status. See SCENARIO_GUIDE.md for baseline selection and
Excel's tab-name length limit. The original country configuration/input files
are not modified.


## Current V4 activity-factor workflow

See ACTIVITY_FACTOR_GUIDE.md for the current method. In main.execute,
pool_drivers.run constructs historical activities and factors, then calls the
shared run_adapter with mapped amount/activity UIDs excluded from direct fitting.
Synthetic driver targets use the same runner, country cutoff, batching and
scenario covariate provider. Reconstructed amount forecasts replace the mapped
source amounts before pool calculations, Excel views and regional aggregation.
The original inventory source/history remains intact. HWP and CH4/N2O remain
direct exceptions. LULUCF_Activity_Factors and LULUCF_Activity_Mapping expose the
drivers and selectors; LULUCF_Pool_Components carries the same factor audit.
main.py --activity-config selects a CSV override. Historical pool-check exports
driver decompositions without loading or invoking Chronos.

## Australia pool-accounting extension

`pool_totals.py` reads optional LULUCF_Totals/LULUCF_Components sheets in the
country workbook or the companion lulucf_pool_config.xlsx. It compiles exact source
selectors, typed conversions and a target dependency graph. V4 source loading now
retains notation evidence in an internal Notation_By_Year dictionary; this does
not alter source workbooks. The activity-factor extension described above changes
the targets fitted for mapped land components.

After forecasts, the controller calculates mapped CO2 contributions/targets and
adds five audit/comparison tabs. Negative conversion reverses bounds. Explicit
area-times-intensity rules support the Australian forest organic-soil calculation.
Missing components block totals; NO assumptions are explicit and audited.
Scenario runs compute each country's pool totals separately and label them with
the scenario; original strict GHG views remain unchanged. `pool_output_views.py`
constructs the replacement country rows for Historical_and_all_forecast_reg and
archives original direct totals in V4_Direct_Projected_Totals. Regional sums and
their baseline inputs both use the replacement rows. Accounting_Scope identifies
CO2-only and mixed-scope totals; the alternate national Variable is LULUCF_Total.

`pool-check` executes historical accounting only, without Chronos, and writes
outputs/australia_pool_check.xlsx. --v4-countries applies an in-memory routing
override for testing. See AUSTRALIA_POOL_GUIDE.md for schema, historical
reconciliation results and scope/uncertainty limits. Tests include historical
reconciliation, replacement totals, direct-total retention and derived baseline
fallback, using artificial future forecasts alongside real inventory history.

## CH4/N2O accounting extension

`gas_totals.py` reads optional GHG target, native gas and country GWP mappings,
then combines existing V4 gas forecasts with the mapped CO2 totals. It sums
category gas masses and GHG contributions for the national total and compares
historical results with Table10s1. Source NO assumptions and missing coverage are
explicit. The alternate view prefers LULUCF_GHG for gas-enabled countries; old
CO2-only mappings retain their earlier behaviour. GAS_UPDATE.md documents the
new sheets, units, audit views and independent forecast-reference limitation.

## Country-specific supplemental CO2

`pool_supplements.py` reads LULUCF_CO2_Supplements from the effective pool mapping.
It adds only explicitly selected reported CO2 or activity-times-CO2-EF products,
then rebuilds parent CO2 totals before gas accounting. The component audit retains
both source identifiers and operands. No comparison residual enters the build.
Mapping_Status flags provisional Russia/Turkey forest/national reconstructions.
See COUNTRY_POOL_CHECKS.md for historical results and source limitations.
