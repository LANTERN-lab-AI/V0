# CH4 and N2O in LULUCF accounting

Extract this update into the existing LANTERN folder, replacing matching code
files and lulucf_pool_config.xlsx. Keep country_config.xlsx, scenario_config and
inventory/covariate inputs. Run main.py as before. To check history alone:

    python main.py pool-check

The supplied companion mapping now has three additional sheets:

- LULUCF_GHG_Targets: category and national GHG targets, their CO2 targets,
  child-category inputs and exact Table10s1 references.
- LULUCF_Gases: separate CH4 and N2O source selectors for each of the eight
  categories, using total category rows, not overlapping subdivisions.
- LULUCF_GWP: explicit country/gas GWP100 values and their basis/source.

If your mapping has custom edits, copy only these three sheets into your existing
mapping workbook instead of replacing it. An explicit --pool-config file wins;
otherwise embedded gas sheets take precedence over the companion gas sheets.
Old mappings without all three gas sheets remain CO2-only. Partial gas-sheet
sets are rejected. No values or GWP factors are inferred for another country.

The Australia mapping uses CH4 GWP100=28 and N2O GWP100=265 (AR5, without climate-
carbon feedback). These reproduce the supplied Australian Table10s1 series for
all available years 1990-2023. This is an explicit inventory-specific setting;
review it when changing the inventory source or country. Gas masses are converted
from their declared units to Mt gas, then multiplied by the declared GWP100.

Category GHG = mapped category CO2 + CH4 in CO2e + N2O in CO2e.
National GHG = sum of the eight mutually exclusive category/HWP/other GHG totals.
National gas masses are sums of category gas estimates, not independent national
forecasts. CO2 retains the previous stock-change, sign and area-product rules.
No NOx, CO or NMVOC is added as a separate GWP-weighted gas contribution.

Observed NO values are explicitly zero. Projected constant zero is allowed only
when every available pre-start observation is NO and Zero_Policy=Source_NO.
Missing, NE, invalid and absent forecasts remain unavailable, with coverage
messages. An existing invalid forecast is not overwritten with zero. A missing
gas blocks its category GHG total and the national GHG total; the CO2-only
estimate remains available separately. Unavailable derived scenario totals may
use a valid derived baseline total for regional sums only, as in the prior update.

New output tabs:

- LULUCF_GHG_Totals: combined category/national totals (MtCO2e/year), CO2 and
  separate CH4/N2O contributions, GWP values, bounds and coverage.
- LULUCF_Gas_Totals: category/native national gas masses (MtCH4/year or
  MtN2O/year), source values, bounds, GWP conversion and CO2e contributions.
- LULUCF_GHG_Reconciliation: comparison to Table10s1 in consistent MtCO2e/year.
- LULUCF_GHG_Settings, LULUCF_Gas_Mapping and LULUCF_GWP_Settings: effective
  mapping/settings. These are shared across scenarios, while results carry labels.

Existing CO2 tabs remain unchanged. Historical_and_all_forecast_reg uses the
combined GHG totals for gas-enabled V4 countries (Target_ID=LULUCF_GHG for the
national total). It retains calculated CO2 for legacy CO2-only mappings and labels
scope accordingly. Regional sums and baseline contributions use the same chosen
country totals. V4_Direct_Projected_Totals also retains the original Table10s1
reference series, alongside prior direct CO2/GHG totals. Individual source series,
Extended estimates, Agriculture and original strict output views remain available.

Historical reconciliation verifies accounting and GWP consistency. Future
Table10s1 reference forecasts remain independent diagnostics; they are not used
to rescale the gases or pools. Adding CH4/N2O does not enforce agreement with an
independently forecast national total. P25/P50/P75 combined bounds sum the mapped
marginal bounds; they are not calibrated quantiles of a joint national distribution.

Validation includes all 306 historical category/national checks against
Table10s1, native mass and GWP conversion, missing gas/NE rules, explicit NO zero,
category-to-national additivity, bounds, saved outputs and regional fallback.

Additional country mappings and the historical limitations for Canada, Russia
and Turkey are documented in COUNTRY_POOL_CHECKS.md.
