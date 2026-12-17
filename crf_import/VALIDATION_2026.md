# 2026 source validation and explicit year selection

All **29 tests passed** in 76.612 seconds. The test run includes six integration
checks on the seven new 2026 Canada/Australia originals, six retained integration
checks on the earlier Canada 2025 originals, ten synthetic extraction checks,
and seven year-range/CLI/version-isolation checks. Python syntax compilation
and CLI help also passed. No forecasts were run; original source files were not
modified or saved.

## Explicit years

The normal PyCharm/CLI defaults are START_YEAR=1990 and END_YEAR=2024, inclusive.
Both prepared workbooks have exactly 35 inventory-year columns, 1990–2024.
The settings are near COUNTRY/INPUT_DIR at the top of prepare_crf.py and can be
overridden using --start-year and --end-year. The API also accepts start_year
and end_year; omitting both API arguments preserves automatic-year behavior.

Tests cover inclusive endpoints, missing annual files, invalid/reversed limits,
an outside-range annual file not adding columns, a latest summary reference
outside the requested annual range, CLI overrides, and mixed submissions being
rejected. Outside-range selected files remain in the raw provenance archive;
they do not provide annual detail or add output-year columns.

## Prepared sample coverage

| Country | Detailed annual workbooks supplied | Missing annual years within 1990–2024 | Populated output cells checked |
|---|---|---:|---:|
| CAN | 1996, 2005, 2008, 2024 | 31 | 7,331 |
| AUS | 1992, 2006, 2024 | 32 | 6,210 |

Table10s1 national/category summary history covers **1990–2024** for both
countries, taken from the latest supplied 2024 workbook in each submission.
Detailed pools, areas and factors only have observations for the listed annual
workbooks. Other detailed years are blank and explicitly audited; no values
are interpolated or copied from adjacent years.

Each Data sheet has 2,413 selectors: 2,341 template selectors
plus 72 explicit managed/unmanaged destination selectors. The metadata fields,
B5 header location and year-across-columns format are retained. The catalog
still targets LULUCF; other sectors/subdivisions remain in the raw archive until
reviewed model selectors are added.

## Value and source checks

All **13,541 populated output/audit values** were independently
compared against the original source cell(s), and every saved Data cell was then
checked against its audit record. Numeric comparisons use absolute tolerance
1e-8 and relative tolerance 1e-12; notation/descriptor text is compared exactly.
Explicit coordinate checks also cover the national GHG total, forest area,
forest living-biomass stock change and detailed forest CO2 in every new file.
No template-unit assumption was needed for these samples.

HWP is validated in both formats:

- Canada: sum G12 and G24 in Table4.Gs1, retaining both source coordinates.
- Australia: take the qualified 4.G. TOTAL HWP row's G10 value directly. The
  explanatory suffix does not cause a failed match; subcategories are not added.
- In all seven new files, the imported HWP equals Table4 C29.

Independent source checks confirmed that the national LULUCF GHG value in
Table4 I10 equals the matching own-year value in Table10s1 for all seven files.
For 2024, these national totals are -52,144.077599 kt CO2e (Australia) and
4,349.784114 kt CO2e (Canada). The HWP totals are -5,272.304321 kt CO2
(Australia) and -632.510559 kt CO2 (Canada). Original values and units are
retained in Data; these display numbers are rounded for this report only.

## Audit counts

| Country | Status | Records |
|---|---|---:|
| CAN | Numeric | 2,252 |
| CAN | Notation | 4,915 |
| CAN | Blank_source_cell | 1,112 |
| CAN | Missing_row_label | 1,344 |
| CAN | Missing_column_label_or_year | 144 |
| CAN | Activity_unit_descriptor | 160 |
| CAN | Numeric; Derived_HWP_domestic_plus_exports | 4 |
| CAN | Missing_annual_workbook | 74,524 |
| AUS | Numeric | 2,238 |
| AUS | Notation | 3,849 |
| AUS | Blank_source_cell | 954 |
| AUS | Missing_row_label | 255 |
| AUS | Missing_column_label_or_year | 108 |
| AUS | Activity_unit_descriptor | 120 |
| AUS | Numeric; Canonical_HWP_total_label | 3 |
| AUS | Missing_annual_workbook | 76,928 |

Missing_annual_workbook dominates because only seven annual files were
supplied, rather than each country's full 35-year detailed series. Missing_row
records include template categories absent under those labels in the country.
Missing_column records are the unqualified Table4.1 destinations from the
original template; the separately reported managed/unmanaged destinations are
retained in the additional selectors. Actual source blanks remain blank.

This validates these files and the selected layouts, not every country,
submission or inventory accounting identity. Source differences between Table4
forest totals and Table4.A detailed forest totals are preserved. Pool-derived
reconciliation and projection mappings remain separate tasks.

## Repeat these checks

Place the nine supplied source workbooks (the seven 2026 files and two earlier
2025 Canada files) in a folder, then run:

    CRF_SAMPLE_DIR="/path/to/originals" python -m unittest discover -s tests -v

Real-source classes report a skip if their exact source files are unavailable.
The original workbooks are not bundled in the code download. The 2026 sample
exports, audits, raw-cell archives and summaries are included in results_2026.
