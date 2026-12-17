# Australia total: numerical precision fix

## Diagnosis of the supplied output

In afolu_combined_results(4).xlsx, the Baseline Australian national GHG total
is missing for all 36 forecast years, 2025-2060. Every mapped CO2 contribution
other than C4 and F4 has a complete central value and bounds for those years.
The native CH4/N2O forecast rows are available.

| Component | Activity | Historical 2023 area | Why forecasts were discarded |
|---|---|---:|---|
| C4: grassland organic soils | Area of organic soil | 1 kha | In 2049, P25=1.0000001192092896 exceeded P50=1 by 1.19e-7 |
| F4: other-land organic soils | Area of organic soil | 0 kha under explicit Source_NO policy | Near-zero quantiles crossed by approximately 2e-8 in 2040 and 2049 |

The old validator rejected the entire forecast horizon for each activity,
despite the very small numerical differences. Missing C4 and F4 then blocked
their category totals, the national total and regional totals that require AUS.

## Correction

ChronosRunner now distinguishes numerical precision from material crossings:

- Tolerance per row is 1e-7 + 1e-6 times the largest absolute P25/P50/P75.
- A crossing inside tolerance is normalized by lowering P25 to P50 or raising
  P75 to P50. The median is retained.
- For declared synthetic Activity: targets only, negative noise in [-1e-7,0)
  is normalized to zero, including uncertainty endpoints. This permits a valid
  zero-activity product rather than losing its bounds to tiny negative noise.
- Signed carbon factors are never clipped. Materially crossed quantiles still
  produce Model_Errors; meaningful negative activities still fail accounting.

Every adjusted row is recorded in Chronos_Precision_Adjustments, with original
and corrected values, tolerance, year, series ID, country/sector metadata and
reason. Scenario runs maintain separate, labelled audits.
The audit tab is added only when adjustments occur, preserving the original tab
set for runs with no numerical corrections.

The aggregation rules, pool mapping, source history, HWP and CH4/N2O exceptions
are unchanged. This does not replace missing contributions with direct totals.

## Install and rerun

Extract the corrected Activity_Factor_Projection_Update.zip into the folder
containing main.py, replacing matching code. It includes all runtime modules
and does not overwrite inventory/configuration workbooks. Run main.py again.
The existing output workbook must be regenerated to apply the correction.

Inspect LULUCF_GHG_Totals for Target_ID=LULUCF_GHG and ISO3=AUS, and the first
Historical_and_all_forecast_reg tab for the corresponding calculated national
and regional trajectories. Use Chronos_Precision_Adjustments to review changes.

Validation includes the exact numerical patterns in the supplied error log,
checking that the reconstructed Australian national and single-member regional
totals retain Value/P25/P50/P75 for all 36 years in a controlled replay. This is
a code regression check, not a rerun of actual Chronos model weights.
