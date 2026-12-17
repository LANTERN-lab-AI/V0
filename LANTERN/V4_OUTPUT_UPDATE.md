For gas-enabled mappings, GAS_UPDATE.md supersedes the CO2-only scope described below.
For the current activity-factor forecasting method and new driver outputs, see
ACTIVITY_FACTOR_GUIDE.md. Direct national/category comparisons remain archived;
mapped land-pool forecasts are now reconstructed from their projected drivers.

# V4 totals in the alternate regional view

Current presentation cleanup: Historical_and_all_forecast_reg removes detailed
V4:: source variables after aggregation and scenario fallback. Calculated
category/national totals remain. Detailed outputs are retained in the other
original tabs and pool/driver audits. See ZERO_FACTOR_AND_OUTPUT_UPDATE.md.

Extract these files into your existing LANTERN project folder, replacing matching
code files and adding pool_output_views.py. Keep existing country_config.xlsx,
scenario_config and inventory/covariate inputs, including lulucf_pool_config.xlsx.
Run main.py as before. No new command or Excel setting is needed.

Changed output behaviour:

- Historical_and_all_forecast_reg uses calculated mapped category and national
  CO2 totals for V4 countries. It uses the same values and P25/P50/P75 columns as
  LULUCF_Pool_Totals and recomputes regional sums from those country values.
- The new V4_Direct_Projected_Totals tab retains the original direct V4 totals,
  including their reported history, units, projection methods and scenarios.
- Target_ID identifies the mapped total. The alternate national Variable is
  LULUCF_Total. Estimate_Basis and Accounting_Scope describe the calculation.
- Regional fallback for V4 uses calculated baseline totals only. It does not fill
  the native country scenario row or silently restore a direct forecast.
- Missing mapping/components leave calculated estimates unavailable, with a
  country-level Coverage_Status explanation. A new V4 country requires its own
  enabled LULUCF_CO2 mapping; the supplied mapping covers Australia.
- V4 calculations cover CO2 only at the existing total-land-category level.
  Regions combining these with other countries' reported GHG totals are labelled
  mixed scope. Existing unit/GWP agreement restrictions remain disabled.
- Original strict output views, individual pool series and non-LULUCF projections
  retain their original values. The earlier blank Inputs-cell fix is included.

Validation: real Australian historical reconstruction plus synthetic forecasts,
scenario-isolation checks, saved workbook tabs, missing mapping/components,
regional sums, bounds, direct-total retention and calculated baseline fallback.
Actual Chronos inference must run in your existing environment.
