# Australia pool-to-CO2 accounting pilot

Current forecasting method: see ACTIVITY_FACTOR_GUIDE.md. Mapped land pools now
use separately forecast activities and factors rather than directly forecast
absolute changes. The accounting mapping and historical conversions below
remain applicable. HWP and CH4/N2O retain their permitted direct projections.

The update reconstructs Australian land-category and national LULUCF CO2 totals
from explicitly selected V4 series, while retaining the existing directly
projected total. The CO2 accounting is retained separately; the gas extension adds CH4/N2O and combined GHG totals (see GAS_UPDATE.md).
The original strict GHG views remain available. The alternate regional view
uses combined GHG totals when the gas mapping is enabled, as described below.

## Installation and first test

Extract the update into the existing project, replacing matching code files.
Keep your country_config.xlsx, scenario_config and inventory/covariate inputs.
The update supplies lulucf_pool_config.xlsx: place it beside country_config.xlsx.
It contains LULUCF_Totals and LULUCF_Components plus the three gas-mapping sheets described in GAS_UPDATE.md, populated for Australia.
Alternatively copy those two sheets into country_config.xlsx. Embedded sheets
have priority over the companion; --pool-config PATH explicitly overrides both.

First run the independent historical accounting check:

```bash
python main.py pool-check
```

This temporarily selects Australia/V4 in memory and uses actual source history.
It does not load Chronos, run forecasts or edit country settings. Its default
output is outputs/australia_pool_check.xlsx. The original source archive is
omitted from that check to keep the file smaller. The selected historical years
are the source's plain-year columns before the country projection start.
For the supplied V4 dataset these are 1990-2023; no 2024 data are fabricated.

For an unconditional Australia forecast with the new totals:

```bash
python main.py run --single-run --only AUS --v4-countries AUS
```

For the configured scenario runs for Australia:

```bash
python main.py scenarios --only AUS --v4-countries AUS
```

These write the usual outputs/afolu_combined_results.xlsx and combined CSV.
If Australia is already assigned V4 in country_config, --v4-countries is optional.
The override affects routing/Primary_Method for this run only. The usual country
projection years, sectors, minimum observations and scenario selections remain.
--only AUS still restricts regional coverage: other member countries are not
forecast in this single-country test. The original prepare stage stays independent.

## What is calculated

The workbook contains nine targets: forest land, cropland, grassland, wetlands,
settlements, other land, HWP, other CO2, and national LULUCF CO2. The national target
sums those eight mutually exclusive contributions. Detailed country totals and
land-use subdivisions are not added on top of their components.

Most components are annual stock changes in kt C, converted with -44/12/1000
to Mt CO2/year. Positive stock gains become negative emissions. These are stock
changes, not absolute stock levels. Pools reported together as dead organic matter
are used together; no dead-wood/litter split is invented.

Two explicit exceptions are important:

1. HWP uses the reported net CO2 series from Table4.Gs1 (4.G. TOTAL HWP). This is
   a directly projected HWP CO2 contribution, not a reconstruction from HWP stocks.
2. The forest absolute organic-soil stock-change series is NO, while the organic
   soil area and per-hectare change are numeric. The selected rule multiplies
   Table4.A / 4.A. Total forest land / Area of organic soil (kha) by
   Net carbon stock change in soils per area - Organic soils (t C/ha).
   The product is kt C. Including it reproduces the reported forest CO2 subtotal.
   Both source IDs, the intensity, area and product are retained in the audit.

The mapped historical CO2 totals reproduce the supplied reported values for
1990-2023 within 0.000001 Mt CO2. In 2023 the national total is approximately
-95.824502 Mt CO2/year. This historical agreement validates the chosen mapping
for this dataset; it does not demonstrate accuracy of future forecasts or provide
a general mapping for every country's inventory.

## Edit the mapping

LULUCF_Totals has one row per calculation target:

| Field | Meaning |
|---|---|
| ISO3 / Target_ID | Country and unique calculation identifier |
| Label / Enabled | Readable name and TRUE/FALSE switch |
| Total_Method | Both for this pilot; retain calculated and direct results |
| Output_Unit | MtCO2/year |
| Inputs | Comma-separated target IDs for a subtotal/national sum; blank for source components |
| Reference_Table / Reference_Row / Reference_Column | Exact reported CO2 series for comparison |
| Tolerance_Mt | Historical/comparison difference tolerance; example 0.000001 |

LULUCF_Components selects source series using ISO3, Table, Input_row and
Input_column. These source labels, not spreadsheet row numbers, identify a series.

| Field | Meaning |
|---|---|
| Target_ID / Component_ID | Owning target and country-unique component identifier |
| Component_Name | Description |
| Table / Input_row / Input_column | Exact source selectors |
| Expected_Unit | Checked against the source before conversion |
| Quantity_Type | Carbon_stock_change, CO2_emissions, or Carbon_stock_change_per_area |
| Include / Required | Included pilot components must have Required=TRUE |
| Zero_Policy | Never or Source_NO; explicit assumption handling below |
| Area_Table / Area_Row / Area_Column / Area_Unit | Required area selector for the per-area product; pilot supports kha x t C/ha |
| Note | Explanation of the selected rule/assumption |

Carbon_stock_change supports annual totals in t C, kt C or Mt C; CO2_emissions
supports t CO2, kt CO2 or Mt CO2. Per-area inputs cannot be added directly; they
require the explicit area-product rule. Other quantities, e.g. stock levels,
CH4/N2O emissions or CO2-equivalent mass, are not supported by this first version.
The configuration changes national accounting only; existing regional unit/GWP
settings are retained.

Duplicate selectors, duplicate target/component IDs, target cycles, overlapping
target dependencies, and simple subtotal/component overlaps are rejected.
The historical reconciliation is also essential: arbitrary user-authored mappings
can be incomplete or overlap in ways that labels alone cannot identify.
Disabling/excluding a component is an explicit coverage change; no universal
inventory completeness claim is inferred from a complete set of mapped rows.

## Missing values and NO assumptions

Source_NO maps an observed NO cell to zero. Other notation keys, blanks, invalid
numbers and missing source rows do not become zero. A constant projected zero is
allowed only if the selected source series is NO in every available pre-start
year. This assumption is shown per component and propagated to target coverage.

The other-CO2 category has some nonzero historical values and later NO entries.
It therefore requires an actual forecast; a blanket projected zero is not allowed.
Missing component/area forecasts leave the corresponding target and national
total blank, with component identifiers in Coverage_Status. No direct-total or
baseline replacement is silently used to fill a pool component. Regional baseline
fallback remains a separate calculation: an unavailable derived scenario total
may use a valid derived baseline total for that country in the regional sum.
The country row itself remains unavailable and retains its coverage explanation.

## Where to inspect the results

The usual combined workbook retains its existing tabs and adds:

| Tab | Contents |
|---|---|
| LULUCF_Pool_Totals | Category/national calculated CO2, bounds, coverage and zero assumptions |
| LULUCF_Pool_Components | Source values, area inputs, conversion factors and converted contributions |
| LULUCF_Reconciliation | Calculated CO2, direct CO2, difference, tolerance and status |
| LULUCF_Total_Settings | Effective target definitions |
| LULUCF_Pool_Mapping | Effective source-component mapping |

Scenario runs label the first three tabs with Scenario and Scenario_Order. The
mapping/settings appear once. The original directly projected GHG totals and
pool forecasts remain in their original strict views.

### Alternate regional view and direct-total archive

`Historical_and_all_forecast_reg` now substitutes the mapped category and national
GHG totals for gas-enabled V4 countries, for both historical years and forecast years. The
national row is the same calculated sum as `LULUCF_GHG_Totals` / LULUCF_GHG.
Legacy mappings without gas sheets continue to use LULUCF_Pool_Totals / LULUCF_CO2.
Detailed V4:: pool/area source variables are omitted from this alternate view;
their data remain in the original forecast and pool/driver audit tabs.
Direct CO2 references, Table4 GHG totals
and the original national total are removed from this alternate view and retained
in the additional `V4_Direct_Projected_Totals` tab, with their original metadata,
units, methods, years, bounds and scenario labels. Table10s1 references are also
archived for gas-enabled countries. The archive also includes
reported historical values for comparison. Agriculture and Extended estimates
keep their original values; all original strict output tabs remain available.

In the alternate view, the national total variable is labelled `LULUCF_Total`
when V4 is selected, and Target_ID identifies the mapped category/national target.
Estimate_Basis and Accounting_Scope explain the origin and gas coverage. Gas-enabled V4 totals
are MtCO2e/year and include explicit country-specific CH4/N2O GWP conversion.
Legacy CO2-only mappings retain MtCO2/year. A region combining legacy V4 CO2
with other members' reported GHG values is explicitly labelled mixed scope;
it must not be interpreted as a complete all-gas regional inventory.

Regional aggregation is recomputed from these replacement country values and
their bounds. Missing derived scenario totals may use only valid derived
baseline totals in regional sums, never the archived direct forecast. Country
rows are not filled from the baseline. Missing mappings/components remain
unavailable, with Coverage_Status explaining the country-level issue.
An unmapped V4 country needs its own enabled LULUCF_CO2 mapping; Additional mappings cover Canada, Russia and Turkey; see
COUNTRY_POOL_CHECKS.md for country-specific source choices and provisional results. Combined gas-enabled accounting also
requires the LULUCF_GHG target and the explicit gas/GWP sheets in GAS_UPDATE.md.

Historical comparisons test whether the accounting reconstructs reported data.
Forecast comparisons measure disagreement between independently forecast pool
components and the independently forecast direct CO2 total; that difference is
not automatically an accounting error and is not removed by a residual adjustment.

For negative stock-change conversion, P25/P75 are reversed before scaling.
For area products, endpoint combinations of the two marginal intervals define
a product envelope; the central product uses the two central estimates. Summed
component bounds are labelled approximations, not calibrated national quantiles.
Area-product dependence and dependence across pools are not estimated here.

## Validation

The existing regression suite is retained, with eight Australia checks added.
Tests use real Australian inventory history and artificial forecast values.
They cover historical reconciliation, explicit zero rules, missing components,
area-product calculations, quantile reversal, duplicate/unit checks, mapping
cycles, historical-only execution, scenario labels and saved output values.

```bash
python -m unittest discover -s tests -v
```

Chronos/torch model inference has not been run in this delivery environment.
The supplied Australia check workbook contains actual historical calculations
only; it does not contain synthetic forecasts. Future projection behaviour can
be tested with the forecast/scenario commands above in your existing environment.

Methodological reference: IPCC 2006 Guidelines, Volume 4, Chapter 2, section 2.2.3:
https://www.ipcc-nggip.iges.or.jp/public/2006gl/pdf/4_Volume4/V4_02_Ch2_Generic.pdf

Historical checks can select countries with `pool-check --only CAN,RUS,TUR`.
Supplemental CO2 source accounting and open source issues are described in
COUNTRY_POOL_CHECKS.md. Australia's original mapping remains unchanged.
