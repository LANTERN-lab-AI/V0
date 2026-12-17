# BLR, ISL and EUA source validation

## Scope and reproduction

The importer was exercised on all ten newly supplied originals, plus the nine
previous AUS/CAN originals. No source workbook was edited. The generated Data
sheet keeps the established layout (headers B5, years I5 onward), with 2,413
selectors and exactly the requested 1990–2024 year columns. Only supplied annual
years can have annual detail; missing annual years remain blank even where the
latest Table10s1 provides national historical totals.

| Identifier | Submission/files supplied | Annual years tested | Output example |
|---|---|---|---|
| BLR | 2026 V1.0, four files | 1990, 1999, 2004, 2024 | new_country_results/Data_view_BLR.xlsx |
| ISL | 2026 V2.0, three files | 1997, 2011, 2024 | new_country_results/Data_view_ISL.xlsx |
| EUA | EUA_CRT files, three files | 1996, 2005, 2024 | new_country_results/Data_view_EUA.xlsx |
| AUS | 2026 V1.0, three files | 1992, 2006, 2024 | results_2026/Data_view_AUS.xlsx |
| CAN | 2026 V2.0, four files | 1996, 2005, 2008, 2024 | results_2026/Data_view_CAN.xlsx |
| CAN | 2025 V0.5, two earlier files | 1996, 2011 | regression fixtures, not bundled originals |

To repeat with all nineteen originals in one folder:

```bash
CRF_SAMPLE_DIR="/path/to/originals" python -m unittest discover -s tests -v
```

The real-source checks require their exact filenames; classes without originals
are skipped. Synthetic tests run without the originals. The included
multicountry_tests.log records the complete run. The ten new-file checks compare
all 15,413 populated audited values with their original source cells, compare
saved Data cells with the extraction audit, and verify year limits and source
coordinates. They separately check forest area, biomass stock change, CO2 and
HWP totals. The complete run passed all **61 tests** in 146.987 seconds, with no skipped
classes. The full suite also retains AUS/CAN extraction, warnings,
reconciliation, year selection and automatic-overwrite regressions.

## Changes required by the new originals

- EUA's HWP worksheet is named `Table4.Gs1 ` with a trailing space. The populated
  approach-B total is G28; the alternative G10 total is blank. Header and unit
  detection now use the relevant preceding reporting block, and the uniquely
  populated canonical total is used. Multiple populated totals are still
  ambiguous. The EUA HWP values and the qualified ISL HWP totals match Table4 C29
  for all supplied annual years. Existing Canadian domestic/export summation and
  Australian canonical total handling remain covered by regression tests.
- EUA Table4(I) contains extra formatted blank columns. A carried-forward header
  had made those appear to be additional Total Emissions columns. Only the
  explicitly labelled upper total header is now accepted in that situation.
- Explicit Table10s1 years with footnotes, such as `1990 (1)`, are recognized.
  Placeholder ranges such as `(Years 1991 to 2019)` are not converted into
  individual year columns or observations.
- Unambiguous numeric strings, including EUA's string `"0"`, are retained as
  numbers with Numeric_text provenance. Locale-dependent comma strings are not
  guessed. Empty strings and missing-value markers remain unavailable.
- Source country/submission labels are recorded in the JSON summary. EUA source
  headers report EUU: a visible alias notice is emitted and the selected EUA
  output code is retained. This does not establish EU27 membership or coverage.
- Reconciliation now includes a reported Table4 national total versus Table10s1
  bridge. For countries without projection mappings it also attempts a complete
  sum of the eight reported Table4 category GHG totals. Neither bridge is a
  substitute for reconstruction from reviewed pool/gas mappings.

## Findings and remaining source limitations

| Country | Reported national totals | Source gaps / limitations |
|---|---|---|
| BLR | Table4 national GHG total matches Table10s1 in all four supplied annual years, within 0.001 kt CO2e. | HWP split-section totals and Table4 HWP total are blank. Some category totals carry combined notation. No complete category sum is reported. |
| ISL | Table4 national GHG total matches Table10s1 in all three supplied annual years, within 0.001 kt CO2e. | Other land is `NA,NO` and Other is `NA`; the conservative category-sum check remains incomplete. HWP is successfully extracted. |
| EUA | Native Table4 totals and category sums are available in the three supplied years. | Table10s1 is an unfilled template, so there is no national reference for reconciliation. Some aggregate-export implied factors are blank. Repeated unqualified labels in Table4(II) remain explicitly ambiguous. |

No BLR, ISL or EUA projection pool/gas/GWP mapping was supplied. Their strict
pool reconstruction therefore remains **Mapping unavailable** for every year;
Calculated_ktCO2e is not fabricated. The bundled mapping still covers the
existing AUS/CAN/RUS/TUR configuration. Reviewed new country mappings and any
additional country-specific catalog selectors are needed before declaring these
countries ready for pool-based projections.

All worksheets' nonempty source cells are retained in the raw archive, including
country-specific content outside the selected Data schema. This is not a claim
that every raw country-specific variable is already mapped into Data. Missing
rows/columns, ambiguous labels, blanks, notation and missing annual workbooks
remain separately auditable. Missing or not-estimated values are not zero-filled.

## Running the delivered version

Edit COUNTRY, INPUT_DIR, START_YEAR and END_YEAR near the top of prepare_crf.py,
or use the command line described in README.md. Sample manifests are included
for BLR, ISL and EUA. They select only the supplied sample years; replace or omit
them when processing a full annual collection. Normal runs overwrite the four
previous generated country outputs automatically. The importer remains separate
from LANTERN projections and never starts Chronos.
