# Independent pipelines for LULUCF and Agriculture

Keep one row per ISO3 country in the Countries sheet. Two columns now control
the routes independently:

| ISO3 | LULUCF_Pipeline | Agriculture_Pipeline |
|---|---|---|
| AUS | V4 | Extended |
| CAN | Extended | Extended |
| TUR | V4 | Skip |

Each field accepts V4, Extended or Skip. Skip disables only that sector.
An explicit value in a sector column takes precedence over the older Pipeline
and Sectors fields. Existing workbooks continue to work: a blank or absent
sector selector falls back to the original Pipeline/Sectors choice.

## Install and add the columns

1. Extract the code update into the LANTERN folder containing main.py, replacing
   matching Python files. Keep your input/configuration workbooks and CSV files.
2. Run upgrade_country_config.py once in PyCharm, or use:

   ```bash
   python main.py upgrade-config
   ```

   For a differently named configuration use --config PATH. This stage adds the
   two columns to your existing country_config.xlsx and saves a uniquely named
   country_config.before_sector_pipelines.xlsx backup first. Initial values
   preserve each country's previous effective sector choices. Country names,
   dates, method switches, regional membership and dataset paths are retained.
   Existing sector-selector columns and values are preserved. Running the
   command again after both columns exist makes no changes.
3. Open Countries and select each pipeline. For Australia with the supplied
   inputs, choose LULUCF_Pipeline=V4 and Agriculture_Pipeline=Extended. The two
   new fields are appended at the right-hand end of the country table.
4. Save and run main.py as before. The upgrade stage does not run projections,
   download model weights or invoke the separate GHGI preparation stage.

You can add the two correctly spelled columns manually instead of running the
upgrade. Fully populated sector selectors make the old Pipeline/Sectors values
irrelevant to those sector routes; blank selectors retain the legacy fallback.

## Shared settings and methods

Projection_Start, Projection_End, Min_Observations and GWP_Override remain shared
country settings. This update changes pipeline selection only.

V4 always uses Chronos2. The existing method switches and Primary_Method apply
to sectors routed to Extended. For example, with V4 LULUCF and Extended
Agriculture, Primary_Method=Linear_trend selects Linear_trend for Agriculture;
LULUCF still uses Chronos2. Regional Method=Selected resolves this separately
for each member and sector. A named regional method continues to request that
exact method from all members.

The legacy --v4-countries command-line option remains a country-wide override
for the sectors selected by Sectors. Use the two workbook columns and omit
that override when you want independent sector routes. --only limits countries
and disables both sectors of excluded countries for that run only.

## Sources and accounting

Each sector is read from its selected dataset, with its own source identifiers,
historical context and forecast outputs. No observations from the other source
are concatenated into that target's training series.

The supplied V4 Data view.xlsx currently contains LULUCF only. Selecting V4 for
Agriculture requires Agriculture rows in that configured V4 source; this update
does not create those inputs. The supplied Extended source contains both sectors.
Use `python main.py validate` to check requested country-sector availability.

Pool-derived CO2/GHG accounting and the direct-total archive apply only to
countries whose LULUCF sector is V4. Selecting V4 for Agriculture alone never
enables LULUCF pool replacement. Calculated LULUCF totals retain their component,
gas, activity-factor and historical reconciliation audits.

Regional coverage, selected methods and scenario baseline fallback use the
pipeline of the aggregated sector. Sequential scenarios carry the same routing
settings and retain their scenario labels. Extended statistical methods remain
unchanged comparison methods and do not consume scenario covariates.

All existing output tabs remain, distributed between the main and details
workbooks as described in OUTPUT_WORKBOOK_SPLIT.md. The alternate regional view still omits V4:: source
detail while retaining calculated LULUCF category/national totals and Extended
Agriculture totals. Country_Config in the output records the effective settings.

## Verification

Tests cover old workbooks, independent sector combinations, per-sector Skip,
all-sector Skip, safe/idempotent configuration upgrade, invalid selector values,
V4-only method selection, Extended primary methods, no cross-source sector
mixing, regional baseline matching, sequential scenarios and an Australia run
combining real LULUCF inventory history with Extended Agriculture inputs.
Inference tests use deterministic Chronos-compatible predictions; they do not
establish actual forecast accuracy.
