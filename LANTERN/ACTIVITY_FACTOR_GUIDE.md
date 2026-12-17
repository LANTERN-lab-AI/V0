# Activity and factor forecasts for mapped V4 carbon pools

## What changed

Mapped land-pool amounts are no longer Chronos target series. Chronos forecasts
the mapped activity and annual carbon-stock-change/emission factor separately.
The accounting amount is their product, followed by the existing unit and
carbon-to-CO2 conversion. Country/category totals and regional aggregation use
these reconstructed contributions.

HWP retains its direct net annual CO2 projection (equivalent to a signed annual
carbon stock change). CH4 and N2O retain their direct native-gas-mass projections
and explicit GWP conversion, as permitted. Direct national/category forecasts
remain available as comparisons, including V4_Direct_Projected_Totals.
Extended forecasts are unchanged. This update applies to mapped V4 components;
the supplied mappings cover Australia, Canada, Russia and Turkey. Additional
countries still need an explicit pool mapping before a calculated total exists.

## Run in PyCharm or a terminal

Keep the new `pool_drivers.py` and `lulucf_activity_config.csv` beside `main.py`,
and replace the updated controller files. No additional dependency is needed.
Existing country/scenario settings and the existing run command continue to work.

For an unconditional Australia test:

```bash
python main.py run --single-run --only AUS --v4-countries AUS
```

For the configured sequential scenarios:

```bash
python main.py scenarios --only AUS --v4-countries AUS
```

To inspect history without loading Chronos:

```bash
python main.py pool-check --only AUS
```

The usual output remains `outputs/afolu_combined_results.xlsx`; the pool-check
command retains its separate historical-check filename. `prepare` remains an
independent step. Use `--activity-config PATH` to choose a different CSV.

## Historical factors and units

For each biomass/dead-organic-matter pool the default activity is total category
area. Mineral and organic soil pools use their respective reported soil areas.
The historical annual factor is the mapped stock change divided by that year's
activity. For example:

```
25,000 kt C/year / 100,000 kha = 0.25 t C/ha/year
projected area (kha) * projected factor (t C/ha/year) = kt C/year
CO2 (Mt/year) = carbon change (kt C/year) * (-44/12/1000)
```

Positive carbon-stock-change factors indicate a stock gain; the negative
carbon-to-CO2 conversion turns that into a removal. These signed factors are
annual stock-change intensities, not carbon stock densities.

Where the existing mapping explicitly specifies a reported per-area factor,
such as Australia's forest organic soils, that factor is forecast directly.
It is not replaced by a rounded, parallel per-hectare inventory series. Other
land-pool factors are implied from the exact absolute amounts already mapped,
which preserves the historical accounting identity where activity is usable.

Supplementary reported CO2 is similarly divided by category area. Canada's
explicit same-row burning activity and reported factor remain paired, including
their existing source-unit caveat. Source data and historical inventory amounts
are not overwritten, and no reconciliation residual is fitted.

The flattened source has no physical activity for `Other_CO2`. Its declared
default is the sum of the six reported land-category areas. This is an effective
national-land-area intensity, clearly labelled as a proxy in the output; it is
not a process-specific IPCC emission factor. The national-area proxy is forecast
as its own activity series. It is not constrained to the sum of the projected
category areas.

## Choose activity data

Open `lulucf_activity_config.csv` in Excel. It contains one row per country and
component; keep the CSV format when saving. The columns are:

| Column | Meaning |
|---|---|
| ISO3, Component_ID | Exact country/component identifiers from the pool mapping |
| Activity_Table | Source inventory table; SUM_LAND_CATEGORIES explicitly sums six total areas |
| Activity_Row | Exact source row; blank selects the unique category-total row |
| Activity_Column | Exact source column, such as Total area or Area of mineral soil |
| Activity_Unit | Exact source unit, normally kha |
| Activity_Basis | Explanation retained in the output |

The CSV is read beside the resolved pool-mapping workbook. If absent, the same
explicit category defaults apply and are exported in LULUCF_Activity_Mapping.
An explicit `--activity-config` must exist. Custom absolute-amount mappings
currently support kha activities and t/kt/Mt C or CO2 amounts. Reported
per-activity factors must retain the denominator selectors in their original
pool/supplement mapping; edit that mapping first to change those denominators.

## Where to find the results

The first three workbook tabs, when present, are Historical_and_all_forecast_reg,
V4_Direct_Projected_Totals and LULUCF_Activity_Factors. All existing tabs
remain, and two new ones are added:

| Tab | Contents |
|---|---|
| LULUCF_Activity_Factors | One country/component/year/scenario row, historical and projected activity and factor, their units, native product, provenance, status and assumptions |
| LULUCF_Activity_Mapping | Effective activity selector and factor units per country/component |

Component_Name appears immediately after Component_ID and uses the name in
LULUCF_Pool_Mapping for that country/component. Supplementary CO2 components
use their descriptive supplement note when they have no pool-mapping name.

The most useful columns in LULUCF_Activity_Factors are Activity_Value,
Activity_P25/P50/P75, Emission_Factor, Factor_P25/P50/P75, Factor_Unit,
Native_Amount, Native_Unit and Status. Source_Amount_UID identifies the original
inventory amount. Activity_Source_UIDs identifies each original activity row.
Activity_Series_UID and Factor_Series_UID identify the actual model targets.

LULUCF_Pool_Components also includes the factor/driver audit alongside the
converted contribution. Its existing Value/P25/P50/P75 columns remain in
Mt CO2/year; Conversion_Factor remains a unit/carbon conversion, not an emission
factor. HWP and gas outputs explicitly identify their permitted direct basis.
Existing detailed forecast views now contain reconstructed mapped pool amounts
and the same activity trajectories used for accounting.

## Missing data, scenarios and uncertainty

Each driver uses the country's projection start/end and minimum-observation
setting. Both are submitted through the existing Chronos runner, so configured
scenario covariates apply to both. Later inventory observations cannot enter
either driver's training context. Activity series are reused across components
with the same selectors; factors are pool-specific.

Missing activity, insufficient factor history, inference failure or a negative
central activity makes the projected component unavailable. No direct amount
forecast is substituted. Status and Model_Errors identify the country, component
and year; category/national totals and existing regional Coverage_Status logic
then show the missing contribution. Regional scenario fallback retains its
existing behaviour of using a calculated baseline contribution for that country.

An explicit Source_NO policy supplies zero observations where mapped. A factor
can be fixed to zero for forecasts only when every pre-start source year is NO.
An unavailable activity still blocks that product. Numeric 0/0 remains undefined;
NE, blanks and other notation never become zero. Historical inventory totals
remain reported-data calculations; unavailable historical factor decompositions
are shown in the new audit rather than rewriting valid inventory observations.

Activity and factor P25/P50/P75 are marginal Chronos quantiles. Their central
product is the product of the marginal medians, not a proven median of a joint
product distribution. Product P25/P75 columns preserve the existing output
contract but are interval envelopes from the four endpoint products, not
calibrated product quantiles. Carbon-to-CO2 conversion reverses signed bounds.
If an activity interval extends below zero, outer product bounds are unavailable
unless the central factor and all three factor quantiles are exactly zero; in
that case all product bounds are zero for an available nonnegative central
activity. P50 is calculated independently, so an invalid outer bound does not
erase an available median. Quantile_Coverage_Status records missing quantiles
separately from central coverage. Meaningful negative central activities remain
unavailable. Tiny numerical activity noise in
[-1e-7,0) is normalized to zero with an explicit precision audit. Numerical
quantile crossings within 1e-7 + 1e-6 times the largest absolute row quantile are
normalized around P50; material crossings remain errors. The new output tab
Chronos_Precision_Adjustments records the originals, corrections and tolerances.
See AUS_TOTAL_FIX.md for the Australian missing-total diagnosis.
See ZERO_FACTOR_AND_OUTPUT_UPDATE.md for the zero-factor correction and the
removal of detailed V4:: variables from Historical_and_all_forecast_reg only.

Independent area forecasts do not yet enforce a fixed national area, soil-area
shares or land-transition balances. Likewise, implied factors are descriptive
inventory intensities, not a claim of causal response or a higher inventory tier.

## Validation

Run `python -m unittest discover -s tests -v`. The tests use real inventory history
and deterministic Chronos-compatible test outputs. They check products and
signs, historical identity, cutoffs, missing/negative activity, model failure,
scenario isolation, regional fallback and the permitted HWP/gas exceptions.
They do not establish the quality of an actual Chronos forecast.

Chronos interface reference: https://github.com/amazon-science/chronos-forecasting
