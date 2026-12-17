# Historical checks: Canada, Russia and Turkey

Install this update into your existing LANTERN folder, replacing matching code
files and lulucf_pool_config.xlsx. Keep country_config.xlsx, scenario_config and
all inventory/covariate inputs. The Australia mapping and preferred Excel tab
order are retained. To run only these historical checks, without Chronos:

    python main.py pool-check --only CAN,RUS,TUR

This temporarily selects those countries and V4 in memory. It does not edit
country routing or run forecasts. The default output is now
outputs/historical_pool_check.xlsx for non-Australia selections; pool-check alone
still checks Australia and writes outputs/australia_pool_check.xlsx. A custom
--output path remains available. Use --only CAN, --only RUS or --only TUR for
individual checks. Historical years are limited to the available source years
before each country's configured projection start; the supplied data cover
1990-2023 for these checks.

## Results from the supplied input

All values in the following table are Mt CO2e/year for 2023. Difference means
calculated minus reported Table10s1. Negative values represent net removals.

| Country | Calculated GHG | Table10s1 | Difference | Historical category/national checks |
|---|---:|---:|---:|---|
| Canada | 4.169005 | 4.169005 | approximately 0 | All 306 within tolerance |
| Russia | -1212.858494 | -1171.758119 | -41.100375 | 238 within tolerance; 68 forest/national differences |
| Turkey | -70.077971 | -69.235462 | -0.842509 | 238 within tolerance; 68 forest/national differences |

The national differences for Russia and Turkey are entirely attributable to the
remaining forest CO2 differences. Other mapped category totals reconcile in all
34 years. Russia's annual forest/national differences range from -87.854593 to
-8.570101 Mt CO2/year; Turkey's range from -9.304371 to -0.226930 Mt CO2/year.
The source does not identify the remaining contributions sufficiently to close
those gaps. Original CRF/CRT workbooks and/or inventory documentation are needed.
The mappings mark these forest/national targets Provisional. No residual
adjustment, direct-total replacement, or invented missing-source value is used.
Do not treat the provisional Russia/Turkey national reconstructions as validated.

CH4 and N2O remain explicit category contributions. The declared factors 28 and
265 reproduce the supplied Table4 CO2/CH4/N2O-to-GHG bridge for all 34 years in
these three countries. This numerical agreement supports the selected factors;
the flattened source's own GWP metadata are Unknown, not an authoritative AR5
statement. Review the GWP settings against the original submission when changing
or validating inventories. There is no new regional GWP agreement restriction.

## Country-specific source choices

The new countries use the actual absolute organic-soil stock-change series;
they do not inherit Australia's forest area-times-intensity rule. All selected
pool rows are category totals. Source NO is explicitly zero; NE/IE, invalid and
missing data are not silently zeroed. HWP remains a directly reported net CO2
contribution, rather than a reconstruction from HWP stocks.

Canada requires additional CO2 outside the stock-change tables: Table4(II)
forest and wetland CO2, plus Table4(IV) controlled-burning activity times its
same-row CO2 emission factor for forest, cropland, wetlands and settlements.
These additions reconcile every category and national CO2/GHG historical check.
The detailed controlled-burning rows have the full time series; several parent
rows do not. In the flattened input, the supposed kt burning emissions rows
repeat EF values, and the settlement parent CO2/CH4 fields appear swapped.
Those rows are not used. Some activity-unit metadata are missing/NO; although
the explicit activity-times-EF products reproduce the reported totals exactly,
that source issue needs review against the original Canadian CRF/CRT files.
The configured EF is t per matching activity-data unit, so the product is tonnes
CO2, divided by 1,000,000 to obtain Mt CO2. A missing activity/factor blocks the
category and national total; a declared NO-zero policy applies to each operand.

Russia requires Table4(II) additional forest, wetland and settlement CO2. The
wetland and settlement differences close; the forest difference remains open.
Turkey's supplied forest stock-change subtotal differs from its Table4/Table10s1
forest total, but the required additional CO2 cannot be reconstructed from the
available flattened series. It remains explicitly unreconciled.

## Where to inspect

- LULUCF_Pool_Components: native carbon-pool changes and explicit additional CO2
  contributions. Activity_Series_UID, Activity_Value and Conversion_Factor show
  the Canadian products; the original inputs are unchanged.
- LULUCF_Reconciliation: category and national CO2 comparisons with Table4.
- LULUCF_GHG_Reconciliation: category and national comparisons with Table10s1.
- LULUCF_Pool_Totals / LULUCF_GHG_Totals: calculated values and Mapping_Status.
- LULUCF_CO2_Supplement_Map: exact selectors and notes for the nine additions.

The companion workbook adds LULUCF_CO2_Supplements and country mappings in the
existing sheets. If you customised the existing mappings, copy only the new
country rows and supplement sheet rather than replacing your workbook. The
standard mapping precedence is unchanged; embedded mappings override a companion
mapping. If using embedded country-config sheets, also copy the relevant new
rows/supplement sheet there or use --pool-config to point to the supplied file.

Country/scenario projection settings are unchanged. No new-country Chronos
inference was run here. Several Russian pool series have short numeric histories;
future forecasts may be unavailable under the existing Min_Observations setting.
The supplementary quantity support can use method/scenario forecasts of the
selected source rows, but these historical results do not validate future paths.
