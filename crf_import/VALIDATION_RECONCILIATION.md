# Historical reconciliation tab validation

All 48 tests passed in 84.431 seconds, using the seven supplied 2026 Canada/
Australia sources, the two earlier 2025 Canada sources and synthetic fixtures.
This includes ten new arithmetic/safety tests and a new real-source workbook
check in addition to the preceding 37 tests. Syntax compilation passed.

An independent development comparison against the historical accounting in the
current projection code matched all 630 country/category/year calculated values
or unavailable totals (9 GHG targets x 35 years x 2 countries). The importer does
not import or run that code at runtime, and no forecasts or model weights were
loaded during the checks. The standalone runtime still requires only openpyxl.

## What the new tab shows

Every output gets Data and Reconciliation. The first 35 rows after the header
are National checks for 1990–2024. Category and individual Component rows follow,
with source labels, native values, conversions, mapped GWP100 factors and
available activity/factor information. The supplied sample checks contain
1,820 rows for Australia and 2,030 for Canada, excluding the header.

The Table4 reported-category sum matches Table10s1 within tolerance in all seven
supplied annual source files: three Australian years and four Canadian years.
For the other requested years, annual detail is unavailable and is not filled.

The stricter projection-input reconstruction is labelled Incomplete inputs in
these samples. In annual years that do have source workbooks, this reflects
mixed reported notation keys and blank HWP CH4/N2O fields required by the current
mapping. In missing annual years it also reflects the absent detailed inputs.
No mixed notation or source blank is silently converted to zero to obtain a pass.

For 2024:

| Country | Table10s1, kt CO2e | Known contribution sum, kt CO2e | Main status |
|---|---:|---:|---|
| AUS | -52,144.07759919345 | -52,144.07759918710 | Incomplete inputs |
| CAN | 4,349.784113786472 | 4,349.784113786413 | Incomplete inputs |

The available contributions agree numerically with the reported national totals
within tolerance, but that diagnostic coincidence is not treated as a verified
complete pool total. Calculated_ktCO2e and its full-total Difference remain blank
until all required mapped components are available or their policies are
explicitly reviewed. Available_Sum_Difference is provided separately and labelled
as a diagnostic. The missing input IDs and reasons are shown in the tab.

Examples of annual 2024 unresolved entries:

- AUS: D4 reports IE,NA,NO; HWP CH4/N2O source fields are blank.
- CAN: A5 and grassland pool entries have mixed notation; HWP CH4/N2O fields are blank.

These are mapping/reporting questions for review. The check does not invent a
balancing residual, infer that all combined notation means zero, or change
projection mappings. Directly reported category closure and pool-input closure
have distinct statuses so the former cannot hide incomplete projection inputs.

## Source-label correction

This check exposed an exact reporting-placeholder variant, 4.H. Other (please
specify), that the previous importer did not match to the canonical 4.H. Other.
That alias is now explicitly recognized. Comparing the Data tabs with the
preceding release found only 21 newly captured Other values/notations for AUS
and 28 for CAN, all in Table4. Every unrelated Data cell and all raw-cell archive
content are unchanged. No pre-existing reported numeric observation was adjusted.

## Configuration and limits

The bundled lulucf_pool_config.xlsx is a snapshot of the shared projection
mapping retrieved for this update. Use --reconciliation-config to point at the
same actual workbook used by your projection model if it changes. The path and
SHA256 are recorded in summary.json. Countries lacking a mapping get an explicit
Mapping unavailable status, with no guessed universal pool or GWP recipe.

Displayed implied AD/EF information uses the default category/soil-area mapping.
A separate projection activity-driver override CSV is not loaded by this check;
the historical amount accounting is matched independently, but default driver
details should be reviewed if custom activity definitions are used.

See tests_reconciliation.log for the regression run, README.md for the columns,
and lulucf_pool_config.xlsx for the explicit sources, zero policies and GWPs.
