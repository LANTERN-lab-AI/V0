# Sequential Chronos2 scenarios

The controller runs enabled scenarios in order and writes one combined workbook.
Each scenario uses the same country settings and inventory targets, with its own
selected covariates. Model weights are reused. There is no model fine-tuning and
no mixing of observations or regional sums between scenarios.

## Install and run

Copy the update into your existing project. Keep your current `country_config.xlsx`
and inventory workbooks. The update adds `scenario_config.csv` and a folder named
`Projection data` containing the two supplied examples. Python 3.10+ is required.
Use your existing environment with the project's requirements installed.

Run from PyCharm as before, or from the project directory:

```bash
python main.py
```

When `scenario_config.csv` exists, this starts all enabled scenarios in order.
The output is `outputs/afolu_combined_results.xlsx` and its combined CSV.

```bash
python main.py scenarios --only AUT,BEL
python main.py scenarios --scenarios Baseline,SSP1_Population_GDP
python main.py validate-scenarios
python main.py run --single-run
python main.py prepare
```

`validate-scenarios` checks enabled configuration, filenames and input structure;
it does not load the model and is not a per-country/horizon coverage test.
`--single-run` preserves the previous unconditional workflow. `prepare` remains
independent and never launches scenarios. CLI paths can be overridden with
`--scenario-config`, `--projection-dir`, `--config` and `--output`.

## Select scenario inputs

Open `scenario_config.csv` in Excel or a text editor and retain the CSV format.
Alternatively save an XLSX workbook with a `Scenarios` sheet using the same
headers and run `--scenario-config scenario_config.xlsx`.
There is one row per covariate per scenario. Repeat the scenario name and order
for each input used together. A single row with blank Covariate/Future_File is
an unconditional baseline. Different scenarios must have distinct order values.
Changing scenario inputs never changes the existing country/sector routing.

The delivered configuration enables three comparisons, all using the supplied
SSP1 data where applicable. These are different covariate selections, not three
different SSP pathways.

| Scenario | Order | Inputs |
|---|---:|---|
| Baseline | 1 | Inventory history only |
| SSP1_Population | 2 | Population |
| SSP1_Population_GDP | 3 | Population and GDP per capita |

To create SSP2 or SSP3, add rows with new scenario names and filenames for those
pathways. No SSP2/SSP3 values are invented or included in this delivery.

| Column | Meaning |
|---|---|
| Scenario | User-defined name identifying output rows |
| Order | Sequential run order; identical within a scenario |
| Enabled | TRUE/FALSE switch for this input row |
| Covariate | Unique numeric input name, e.g. Population or GDP_per_capita |
| Future_File | Filename relative to `Projection data`; CSV, XLSX or XLSM |
| History_File | Optional file with past covariate values; same sheet/header settings |
| Sheet | Excel worksheet name; blank selects the first sheet; ignored for CSV |
| Header_Row | Source header row, 1-based; default 1 |
| Interpolation | `linear` between adjacent finite anchors, or `none` for annual data |
| Transform | `identity` or natural `log` applied after Scale |
| Scale | Explicit finite, nonzero multiplier; default 1 |
| History_Policy | `allow_missing`, `require_some` or `require_complete` |

For example, Population Scale=0.000001 expresses persons in millions.
GDP Scale=0.0001 expresses GDP per capita in units of 10,000 international dollars.
The configuration defaults to unchanged numeric units. The log transformation
requires positive scaled values. Future non-positive/log-invalid values block
the affected series rather than silently becoming zero.

## Input structure and annual alignment

The supplied examples are CSV, although XLSX/XLSM inputs are also supported.
Each file contains one country per row. The first column contains ISO3 codes;
its header may be any label (including the SSP1/indicator labels in the examples).
Other numeric year headers identify the values, e.g. 2025, 2030, ..., 2100.
Country codes are stripped and uppercased. Duplicate country codes/year headers
and non-numeric text are rejected. Additional non-year columns are ignored.
A file must represent one covariate; select separate files/sheets for other measures.

The transform produces one annual value per country, covariate and year.
For 2026 between 2025 and 2030:

`x2026 = x2025 + (x2030 - x2025) / 5`

Values at original anchors are retained. Interpolation never bridges an invalid
source anchor and never extrapolates outside the source years. Countries filled
with NaN stay unavailable. Zero is a valid identity-transform value. A future
grid starts at each country's Projection_Start and ends at its Projection_End.
The model receives historical target/covariate columns in its context DataFrame
and known-future covariates in `future_df`, with matching series IDs and annual
January 1 timestamps. The future table never contains future target emissions.

## Historical covariates and scientific interpretation

Your example files start in 2025: they supply no population/GDP values for the
1990–2024 target training window of a country starting forecasts in 2025.
Under the explicit example setting `allow_missing`, those past covariate cells
remain NaN. The audit reports `Future available; no historical covariates`.
No population/GDP history is fabricated or backfilled from future projections.
If History_File is blank, any input-file years before the country forecast start
are used as past covariate values; these may themselves be scenario assumptions,
not observations. The source filename remains in the audit.

For historical population/GDP data, place files in `Projection data`, select
History_File, and use `require_some` or `require_complete` as appropriate.
`require_some` requires at least one finite past value for each covariate;
`require_complete` requires every target-context year to have one. Past values
at/after the forecast start are ignored. Historical targets are always restricted
to the country's original training cutoff.

Future-only conditioning uses a model interface, not a calibrated economic or
causal relationship. Missing covariate history can limit interpretation. Assess
forecast sensitivity and performance with historical covariates/backtesting
before using differences as policy effects. The supplied data do not determine
GDP or population effects by a user-specified coefficient.

## Output workbook

All 19 existing tabs are retained. Scenario-dependent tables, including long
forecasts, wide forecasts, histories, regions, coverage, errors and run metadata,
include `Scenario` and `Scenario_Order`. Pivots and regional sums happen separately
inside each run, before their tables are concatenated. Use Excel filters to compare
scenarios. Selected country history is repeated per scenario to make trajectories
self-contained. The full source archive and unchanged country/region/dataset/source
configuration/audit tabs appear once to limit workbook size.

Four additional tabs are created:

| Tab | Purpose |
|---|---|
| Scenario_Config | Enabled rows actually used in the run |
| Scenario_Status | Run order, model error count and unavailable regional-row count |
| Covariate_Coverage | Per scenario/series/covariate future and historical coverage |
| Covariate_Inputs | Annual transformed country/covariate values requested for modelling, including blocked inputs |

Statistical forecasts are retained per scenario as unchanged comparison methods;
only Chronos2 uses the new covariates. Statistical-only runs do not submit
covariates to the model, so their covariate audit tables are empty.

Missing future covariates or unmet historical policies trigger a `CovariateError`
for the affected Chronos series. Other countries and selected statistical methods
continue. There is no silent univariate fallback. Region totals require every
member contribution from that same scenario. `Coverage_Status` names the missing
sector/variable/member and upstream error; Scenario identifies which run it affects.
Crossed-quantile diagnostics continue to retain rejected values and reject the
forecast. P25/P50/P75 regional columns remain sums of member quantiles.

Bad filenames or invalid input structure stop execution before inference.
Per-country missing coverage is assessed on the country horizon during modelling.
The writer checks Excel's row/column limits; reduce selection/scenarios if a large
inventory exceeds those limits. Output paths are overwritten as in earlier versions.

## Validation and API reference

Run `python -m unittest discover -s tests -v`.
The existing 11 regressions remain, plus 7 scenario checks and 3 regional-fallback checks covering the supplied
files, CSV/XLSX ingestion, bounded interpolation, duplicate keys, configuration
order, historical policies, transforms, future-table alignment, conditional
results, scenario-isolated regional quantiles, failure propagation and saved Excel.
Tests use artificial conditional predictions. Torch/model weights are unavailable
in this delivery environment, so actual Chronos inference has not been run here.

The implementation follows the upstream Chronos2 `predict_df` contract:
https://github.com/amazon-science/chronos-forecasting/blob/main/src/chronos/chronos2/pipeline.py


## Regional estimates with baseline fallback

A second combined view is provided in `Historical_and_all_forecast_reg`.
Excel permits 31 characters per tab name; the requested
`Historical_and_all_forecasts_reg` is 32, so the final s in forecasts is omitted.
The view has the original combined table's country/region/history/forecast format,
Scenario columns, and three additional provenance columns. Country rows retain
the scenario's actual results. Only regional rows are recomputed with substitutions.
The original `Historical_and_all_forecasts`, `Regional_forecasts` and
`Region_Coverage` remain strict scenario results.

For an absent Chronos2 scenario member row, use the unconditional baseline row
matching ISO3, Variable, Method, Year and configured Pipeline. Regional Selected
methods also permit substitution where that member's Primary_Method is Chronos2.
Substitute all contribution fields from that baseline row together: central
value, P25/P50/P75 and its original aggregation factor/unit metadata. Never use
an estimate from another country, year, variable or a conditional scenario.

Existing scenario rows (including invalid numbers or missing bounds), statistical
methods and historical observations are not replaced. Duplicate source matches
remain errors. If the baseline contribution is absent, invalid or non-additive,
the regional estimate remains unavailable. All existing unit/GWP and completeness
rules continue to apply. The extra view describes a hybrid regional projection,
not a fully covariate-conditioned result for every member. Regional quantiles
retain their interpretation as sums of member columns.

The following columns describe each regional row:

| Column | Meaning |
|---|---|
| Baseline_Scenario | Unconditional scenario selected as the fallback source |
| Baseline_Fallback_ISO3 | Member codes substituted in this region/variable/year/method |
| Baseline_Fallback_Count | Number of substituted members |
| Coverage_Status | Completeness, sector/variable and any baseline substitutions |

`Scenario_Status` also reports the number of regional rows using fallback and
the number still unavailable after fallback. Historical-only regional rows use
zero fallback members. Country rows do not claim regional fallback provenance.

An enabled unconditional scenario is required. The controller uses `Baseline`
when it is unconditional, otherwise infers the sole unconditional scenario.
If several are configured, specify `--baseline-scenario NAME`.
To define an unconditional scenario, use a single enabled configuration row
with a blank Covariate. Invalid or ambiguous baseline selection fails before
model inference. If `--scenarios` excludes the chosen baseline, the baseline is
automatically included as a dependency, in its configured execution order.
All runs finish before the fallback aggregation; the baseline can be configured
last without affecting correctness.

```bash
python main.py scenarios
python main.py scenarios --scenarios SSP1_Population_GDP --baseline-scenario Baseline
```

Rerun the controller to generate the additional tab. No scenario configuration
change is needed for the supplied example, which already contains Baseline.
The original single-run workflow does not create a scenario-fallback tab.


## Australia pool-derived CO2

When a mapped country is assigned V4, scenario runs add the pool-total,
component and reconciliation views defined in AUSTRALIA_POOL_GUIDE.md. They
are calculated inside each scenario before concatenation. Mapping/settings
are shared. Original strict country/regional GHG results are preserved.
Historical_and_all_forecast_reg uses mapped V4 category/national CO2 totals and
recomputes regions from them. Regional fallback uses derived baseline totals for
V4, while the country rows retain their native scenario results and coverage.
The additional V4_Direct_Projected_Totals tab retains original direct CO2/GHG
totals and their historical values for V4 countries, labelled by scenario.
Accounting_Scope distinguishes CO2-only and mixed CO2/GHG regional sums.
Use `python main.py scenarios --only AUS --v4-countries AUS` to test Australia
without editing country routing.

## Gas-enabled V4 scenarios

The gas extension runs inside each scenario, using that scenario's native CH4/N2O
forecasts and mapped CO2. GWP factors and gas mappings are shared; gas/combined
results and Table10s1 comparisons carry scenario labels. The alternate regional
view and its baseline fallback use combined GHG totals for gas-enabled V4
countries. See GAS_UPDATE.md; raw forecasts remain unchanged.
