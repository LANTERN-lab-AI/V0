# Zero-factor bounds and a shorter regional output tab

## Calculation correction

For Australia's F4 component in 2058-2060, the organic-soil area P25 is slightly
negative while the mapped central factor and its three quantiles are exactly
zero. The product now has Value=P25=P50=P75=0. It no longer loses its bounds
because the activity's lower endpoint is negative.

The rule requires an exactly zero central factor and three finite, exactly zero
factor quantiles. A zero central factor with nonzero or missing uncertainty does
not qualify. A missing or negative central activity still makes the component
unavailable, even for a zero factor. This does not substitute invented activity
data or increase the previous numerical tolerance.

For nonzero factors, P50 is calculated independently from activity P50 and
factor P50. A missing or invalid outer activity endpoint can leave P25/P75 blank
without erasing a valid median. Product bounds remain marginal-interval
envelopes, not calibrated joint product quantiles.

The same arithmetic in activity_math.py is used for reconstructed absolute
pool amounts, explicitly mapped per-area pool contributions and supplementary
activity-times-factor CO2 sources. Carbon-to-CO2 conversion and bound reversal
are unchanged. HWP and CH4/N2O keep their existing projection methods.

Quantile_Coverage_Status separates uncertainty availability from central-value
coverage in the activity-factor, pool, gas and combined-GHG outputs. Calculated
country rows carry that status into the regional presentation tab.

## Output cleanup

Historical_and_all_forecast_reg omits every Variable beginning with V4::,
including historical and forecast rows, across scenarios and entities. These
are detailed inventory source variables, such as individual pools and areas.

It retains calculated land-category, HWP and national totals, including the
Australian LULUCF_Total, together with Extended country estimates and regional
totals. A country can still have Pipeline=V4 on its calculated-total rows; those
rows are intentionally retained.

The filter runs after aggregation and regional scenario fallback. Detailed
series remain in the original historical/forecast tabs, LULUCF_Pool_Components
and LULUCF_Activity_Factors. V4_Direct_Projected_Totals retains its comparison
data. All existing tabs and the first-two-tab order are preserved.

## Installation

Extract the update into the LANTERN folder containing main.py, replacing the
matching Python files and documentation. Keep activity_math.py in that folder
alongside the other runtime modules. The patch includes all runtime modules
and does not replace country/scenario settings, activity selectors, pool mapping
workbooks or inventory/covariate files.

Run main.py as before to regenerate the output workbook. The supplied earlier
workbook is not overwritten by this code update. No new command-line option or
Excel setting is required.

## Verification

Tests cover the exact three F4 activity patterns from the supplied output,
zero factors with uncertain or missing bounds, invalid central activities,
signed factors, independent medians, historical reconciliation, scenario
isolation, regional baseline fallback and the presentation-only V4 filter.

The controlled Australia replay checks complete country and regional
Value/P25/P50/P75 through 2060 while preserving the detailed source tabs.
These tests do not run actual Chronos model weights.
