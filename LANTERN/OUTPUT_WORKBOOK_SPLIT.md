# Two output workbooks

Replace the matching code files in your LANTERN folder and run main.py as
before. No input workbooks or configuration settings need to change.

The default main output, outputs/afolu_combined_results.xlsx, contains these
available tabs in this order:

1. Historical_and_all_forecast_reg
2. V4_Direct_Projected_Totals
3. LULUCF_Pool_Components
4. LULUCF_Gas_Totals

All other tabs go to outputs/afolu_combined_results_details.xlsx. They retain
their previous relative order, with LULUCF_Activity_Factors first when present.
Tab names, columns, row order, values, missing cells, number formats, header
styles, widths, filters and freeze panes use the existing serializer unchanged.
The split happens after forecasting, pool calculations and regional aggregation.
Scenario results continue to be combined before the two workbooks are exported.

A custom --output folder/name.xlsx produces folder/name.xlsx and
folder/name_details.xlsx. Existing files at these destinations are overwritten,
following the existing export behavior. The Historical_and_all_forecasts CSV
remains unchanged at folder/name.csv.

Tabs are exported only when the run produces them, just as before. If none of
the four main tabs are produced, only the details workbook is written. No blank
placeholder tabs or copied substitute totals are introduced. Use the files from
the current run when reviewing results.

The download contains all runtime Python modules and documentation. It does
not include or replace your country, scenario, mapping or inventory inputs.
