# Activity-factor update: validation

## Two-workbook export

Seventeen focused tests passed: three export partition/preservation checks,
five pool-output/scenario checks, and nine independent sector-routing checks.
An independent comparison against the previous writer matched all 26 sample
tabs cell by cell, including values, types, number formats, styles, dimensions,
filters and freeze panes. CSV bytes matched. Syntax compilation passed.
Forecasting and aggregation calculations were not changed or rerun with actual
Chronos weights for this export-only update.

## Independent country-sector pipelines

All 78 regression tests passed after adding independent LULUCF/Agriculture
routing. Coverage includes real Australia inventory/pool accounting combined
with Extended Agriculture, sequential scenarios, sector-specific regional
methods and baseline matching, legacy configuration, Skip, and safe/idempotent
workbook upgrade. The command-line upgrade was also checked on a copied workbook.
Syntax compilation passed. Forecast tests use deterministic Chronos-compatible
objects rather than downloaded model weights.

## Activity-factor tab position and component names

Verified the actual Excel export: LULUCF_Activity_Factors is third after the two
existing leading tabs; other tabs retain their relative order. Component_Name
immediately follows Component_ID and matches each country's component mapping
for historical and forecast rows, including two countries sharing Component_ID
A1 with different names. Runs without the activity-factor tab still export.
This presentation-only update does not change forecasting or accounting.

## Current zero-factor and output-cleanup update

All 68 regression tests passed in 195.855 seconds. The final five output-view
checks also passed after the coverage annotation and saved-workbook assertions
were added. These verify that the first tab omits V4:: detail, the original
detail tabs retain it, the first-two-tab order is preserved, and calculated
country/regional estimates and scenario baseline fallback remain intact.

The exact F4 activity triples from afolu_combined_results(5).xlsx for 2058-2060
now yield zero Value/P25/P50/P75 under the exactly zero mapped factor. Tests also
verify independent P50 retention for nonzero per-area factors with invalid outer
activity bounds, and that missing central activity still blocks the component.

Re-summing the supplied output's component and gas contributions after this
correction reproduces its 2057 national bounds, recovers ordered national bounds
for 2058-2060, and preserves all three reported national central estimates.
Actual Chronos model weights were not rerun.

## Australia missing-total precision correction

The 59 distinct regression checks passed across the full regression run and
the final targeted compatibility/replay verification. Final targeted run:
2 tests passed in 43.175 seconds. Six precision-specific unit checks also
passed independently. Precision audit export, isolated package imports and CLI
startup were checked separately.

The exact 53 rejected quantile triplets recorded in the supplied workbook's
Model_Errors were replayed across 28 series. All pass the bounded precision
normalization, and every original median is preserved. A controlled replay of
the C4/F4 activity cases retains complete Australian national Value/P25/P50/P75
and matching single-member regional totals for 2025-2060. Material crossings
remain errors, and signed carbon factors are preserved. Actual Chronos weights
were not rerun; the user must regenerate the workbook with the corrected code.

## Original activity-factor implementation checks

Validated on 21 October 2026 with the supplied input workbooks.

- Full regression suite: 49 tests passed (190.347 seconds).
- Final focused driver suite: 9 tests passed.
  Six of these driver tests overlap the full-suite run. The focused suite
  includes the later scenario, explicit-NO and existing-column regression checks.
- Syntax compilation passed for the modified Python modules.
- Australia last-observation smoke forecast: 1,116 detailed forecast rows,
  52 component/year driver products, no model errors.
- Australia's 26 non-HWP mapped contributions have complete activity-factor
  decompositions for all 34 source years, 1990-2023.
- Historical pool and combined-gas reconciliation checks still pass for
  Australia and Canada. Existing Russia/Turkey forest discrepancies remain
  visible; this update does not fit them away.

Tests use real inventory history and deterministic Chronos-compatible test
objects. They do not download weights, run actual Chronos inference or establish
forecast accuracy. The main added assertions cover product arithmetic, signs,
omission of mapped absolute amounts from model targets, paired organic-soil
activity, permitted HWP/gas exceptions, cutoff isolation, scenario covariates,
missing/negative activity, no fallback after model failure, explicit NO handling,
and driver audit columns when supplementary CO2 is present.
