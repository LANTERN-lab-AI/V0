# NE (not estimated) and unreported categories in the generated mapping

- A pool, supplement or gas row with NE in any year gets Zero_Policy
  `Source_notation_NE` (NE counts as zero; NO/NA/IE as before). Its Note lists
  the NE years, and Mapping_Status ends with "NE assumed zero: ...".
- A category the country does not report at all (e.g. BLR HWP, NZL/TUR 4.H,
  cells blank or IE) is left out of the national sum, but only when the
  reported national total equals the sum of the other categories in every
  year. Otherwise it is kept and LANTERN uses its national fallback.
- The report has a new Data_Gaps sheet (NE and blank years per row).
- LULUCF_GHG_Targets gets Review_Pct, Review_Mt, Alert_Pct, Alert_Mt (defaults
  1, 0.1, 5, 1) used by LANTERN's Closure_Flag; edit them per country if needed.

# Automatic LANTERN pool mapping (lulucf_pool_config.xlsx)

Running `prepare_crf.py` for a country now also writes that country's rows in
**LANTERN/lulucf_pool_config.xlsx** (all six sheets, including
LULUCF_CO2_Supplements). Other countries' rows are left untouched. Before each
write, the old workbook is copied to `LANTERN/config_backups/`. Close the
workbook in Excel first, or the run stops with a message.

The generator (`pool_config_builder.py`) only selects reported rows. It never
fits a residual. For each land category it tests every combination of:
- absolute pool rows (kt C) or, where the absolute row is not numeric, area x
  t C/ha products;
- extra reported CO2 from Table4(II) (organic/mineral soils) and Table4(IV)
  (controlled burning and wildfires; reported kt or activity x CO2 factor).
The combination that reproduces the reported Table4 net CO2 in the most years
wins; ties go to the simpler mapping. The GWP set is detected from Table10s1.
Targets that do not reconcile in every year are written as
`Provisional: ...` in Mapping_Status, with the largest difference.

Every run writes `prepared/Data_view_<ISO3>.pool_config_report.xlsx`:
- Summary: Mapping_Status of every target
- Decisions: per-area products, supplements and GWP that were chosen, and why
- Changes: every field that differs from the previous rows (from the LANTERN
  workbook, or `lulucf_pool_config_legacy.xlsx` for a country not yet there)
- Candidates: the best-scoring alternatives per land category
- Reconciliation: calculated vs reported CO2/GHG for every target and year
- Map_*: the generated rows

Options:
```bash
python prepare_crf.py --country CAN                     # extract + regenerate mapping
python prepare_crf.py --country CAN --pool-config-dry-run   # report only
python prepare_crf.py --country CAN --no-pool-config    # leave the mapping alone
python pool_config_builder.py --country CAN             # from an existing prepared file
python pool_config_builder.py --all                     # every prepared/Data_view_*.xlsx
```
Set `GENERATE_POOL_CONFIG=False` at the top of prepare_crf.py to switch the
step off when running from PyCharm.

**Notation keys.** The generated rows use Zero_Policy `Source_notation`: a
cell made up only of NO, NA and IE (for example `IE,NA,NO`) counts as zero; NE
and blanks still block a total. The old `Source_NO` (exact NO only) and `Never`
policies still work. The same rule is used by LANTERN (see LANTERN/notation.py)
and by the Reconciliation sheet here.

The old `crf_import/lulucf_pool_config.xlsx` is renamed
`lulucf_pool_config_legacy.xlsx`. It is only used for comparisons and by the
sample-source tests; LANTERN never reads it.

# Latest validation: Monaco and Türkiye

See **VALIDATION_MCO_TUR.md** for the latest validation, covering five distinct
annual workbooks per country and the repeated HWP NO reporting-block fix.
Prepared samples are in `mco_tur_results/`. The earlier country checks remain
included. This update preserves the existing Data layout and projection mappings.

# Previous validation: Russia and Switzerland

See **VALIDATION_RUS_CHE.md** for the earlier six-file validation and the reviewed
Table4(III)/Table4(IV) label fixes. Prepared samples are in `rus_che_results/`.
The prior country checks and reports remain included.

# Automatic replacement of old outputs

Running prepare_crf.py normally now replaces its previous generated outputs.
No extra PyCharm parameters are needed.

# Standalone CRF/CRT preparation for LANTERN

This is a separate historical-data preparation tool. Running `prepare_crf.py`
never imports `main.py`, loads Chronos, or develops projections. Install it in
its own folder. Your projection code and existing Data view workbook are not
modified. Process one country's source workbooks at a time.

## First run in PyCharm

1. Extract this folder. Use the same Python environment as LANTERN if it already
   has openpyxl. Otherwise install the one dependency with
   `python -m pip install -r requirements.txt`.
2. Put the annual Canada workbooks from **one chosen submission** into
   `CRT/CAN-CRT-2026/`. Keep unrelated workbooks and generated outputs elsewhere.
   The input files must be `.xlsx`. Legacy binary `.xls`, `.xlsb`, and ZIP files
   are not read directly: extract/convert those first, retaining the originals.
3. At the top of `prepare_crf.py`, edit `COUNTRY`, `INPUT_DIR`, `START_YEAR`
   and `END_YEAR` if needed. The default inclusive range is 1990 to 2024.
   For example, set COUNTRY to RUS and use a folder containing only Russia's
   selected submission. No changes to country_config.xlsx are required here.
4. Run **prepare_crf.py**, not main.py.
5. Inspect `prepared/Data_view_CAN.summary.json` and `.audit.csv` before using
   the prepared inventory in projections. Extraction issues stay blank in Data.

A terminal equivalent is:

```bash
python prepare_crf.py --country CAN --input-dir "CRT/CAN-CRT-2026"
```

For another country:

```bash
python prepare_crf.py --country RUS --input-dir "CRT/RUS-CRT-2026"
```

This version has been tested against ten distinct MCO/TUR workbooks, six
RUS/CHE workbooks, ten BLR/ISL/EUA workbooks, seven AUS/CAN 2026 workbooks and
two CAN 2025 workbooks.
See **VALIDATION_RUS_CHE.md** and **VALIDATION_MULTICOUNTRY.md** for source-specific findings.
Prepared BLR/ISL/EUA examples are in `new_country_results/`; AUS/CAN 2026 examples
remain in `results_2026/`. The originals are not bundled. These are sparse sample
sets, not complete annual inventories.

For the new samples, put the originals in a separate folder and run, for example:

```bash
python prepare_crf.py --country BLR --input-dir "/path/to/originals" --manifest BLR_sample_manifest.csv
python prepare_crf.py --country ISL --input-dir "/path/to/originals" --manifest ISL_sample_manifest.csv
python prepare_crf.py --country EUA --input-dir "/path/to/originals" --manifest EUA_sample_manifest.csv
```

Use the sample manifests only when those exact files are present. For your full
annual collection, use a country-specific folder without a sample manifest, or
create a new manifest listing every desired file. Default years remain 1990–2024;
outputs are automatically overwritten. Earlier validation reports are retained
as a record of earlier updates.

## Select the years

Near the top of **prepare_crf.py**, edit:

```python
START_YEAR = 1990
END_YEAR = 2024
```

Both endpoints are included. For PyCharm, these are the defaults when you run
the file. From a terminal you can override them without editing the code:

```bash
python prepare_crf.py --country CAN --input-dir "CRT/CAN-CRT-2026" \
  --start-year 1990 --end-year 2024
```

With this range, Data contains exactly the year columns 1990, 1991, ..., 2024.
Template dates or source summary years outside this range do not add columns.
The selected dates control historical preparation only, not forecast dates.

- Annual detail is extracted only for source inventory years inside the range.
- Every requested year is present even when an annual workbook is missing;
  its detailed data stay blank with Missing_annual_workbook audit records.
- Table10s1 uses the latest supplied workbook from the chosen submission/version
  as a reference, even if that workbook's annual inventory year is outside the
  requested range. Only the requested year columns are extracted from it.
- Unavailable Table10s1 years stay blank and are labelled Missing_summary_year.
- The raw archive still retains all selected source workbooks as provenance;
  outside-range annual files are marked Annual_selected=false in the summary.
- Inverted, incomplete or invalid year ranges are rejected. The summary records
  Requested_start_year, Requested_end_year, Missing_annual_years and
  Summary_source_year.

If calling run() from another Python script, use start_year=1990, end_year=2024.
Omitting both API arguments preserves the older automatic-year behavior;
ordinary PyCharm/command-line runs always use START_YEAR/END_YEAR defaults.

To reproduce only the supplied 2026 samples, add the corresponding manifest:

```bash
python prepare_crf.py --country CAN --input-dir "CRT/CAN-CRT-2026" \
  --manifest CAN_2026_sample_manifest.csv --start-year 1990 --end-year 2024
python prepare_crf.py --country AUS --input-dir "CRT/AUS-CRT-2026" \
  --manifest AUS_2026_sample_manifest.csv --start-year 1990 --end-year 2024
```

Do not mix the 2025 and 2026 workbooks. The importer rejects mixed submission
versions when they are identifiable from their standard filenames.

## Warnings for required projection inputs

The importer now prints warnings for missing/unusable required inputs, including
the country, friendly input name, inventory year and cause. For example:

    WARNING: CAN: cannot find usable forest land area for year 2021 (annual workbook missing).

Warnings do not stop the import, change observations, fill gaps or run forecasts.
They are emitted after extraction has assembled all requested years, so a value
found in the selected summary reference is not warned about prematurely.

The checklist is **projection_requirements.csv**, specified by REQUIRED_INPUTS
near the top of prepare_crf.py. It initially checks the six land-use category
areas, the HWP total and the national LULUCF GHG total. This is a starting list,
not an exhaustive dependency list for every future projection specification.
Keep it aligned with your actual country-specific pool/activity/factor/gas
mappings. The independent importer does not import or inspect main.py.

You may add required pool or factor sources by adding rows to this CSV. Use the
same Sector/Table/Input_row/Input_column/Unit selector as in crf_catalog.csv.
Input_column or Unit may be blank when that is how the source is catalogued.
If a required selector itself is absent from the extraction catalog, a warning
says so; the program does not silently skip that requirement.

Checklist columns:

| Column | Meaning |
|---|---|
| Enabled | True checks the input; False disables it. |
| ISO3 | * applies to all countries; CAN or CAN;AUS restricts it. |
| Name | Friendly name printed in the warning, e.g. forest land area. |
| Sector, Table, Input_row, Input_column, Unit | Exact catalog selector, with existing text normalization. |
| Allow_NO | True accepts a source explicitly reporting NO; False requires a finite number. |

Numeric zero never triggers a warning. NO is distinct from a missing source and
is accepted only when Allow_NO=True. Other reported notation (NE, IE, NA, C or
mixed keys such as IE,NA,NO) is identified as non-numeric reported information,
rather than described as a failed extraction. Blank cells, missing annual files,
missing labels, ambiguous matches, unconfirmed units and uncached formulas have
separate reasons. One warning is emitted per unique input/year, plus a count.

The default checklist can be changed using --requirements PATH.csv. The detailed
warning list is also saved in the existing summary.json under
Required_input_warnings, with Required_input_warning_count and the checklist
path. Warnings themselves add no worksheet; the Reconciliation tab described
below is the separate historical accounting check.

## Reconciliation tab

Every country output workbook now contains **Data** and **Reconciliation**.
At the top of Reconciliation, Level=National gives one comparison per requested
year. Category and Component rows below let you trace the inputs and conversions.
Filter Year/Level/Category to inspect a particular total.

The main comparison reconstructs national historical LULUCF from the configured
projection components: carbon pools, explicitly mapped supplemental CO2, HWP,
and CH4/N2O converted with the declared country GWP100 factors. It is not a sum
of every raw row, because the source contains overlapping totals/subcategories.
It uses the same historical amount formulas as the projection accounting;
it does not develop forecasts or fit a residual to force agreement.

The editable mapping workbook is **lulucf_pool_config.xlsx**, set by
RECONCILIATION_CONFIG at the top of prepare_crf.py. The supplied snapshot is the
current shared projection mapping for AUS, CAN, RUS and TUR. If your projection
mapping has changed locally, point the importer at that actual workbook:

```bash
python prepare_crf.py --country AUS --input-dir "CRT/AUS-CRT-2026" \
  --reconciliation-config "/path/to/LANTERN/lulucf_pool_config.xlsx"
```

It reads LULUCF_Totals, LULUCF_Components, LULUCF_GHG_Targets, LULUCF_Gases,
LULUCF_GWP and optional LULUCF_CO2_Supplements. Add reviewed country mappings
for additional countries. An unmapped country still gets the tab, with
Mapping unavailable and no invented reconstruction. The mapping path/hash is
recorded in summary.json. The importer does not change the mapping workbook.

Important columns:

| Column | Meaning |
|---|---|
| Reported_Table10s1 | Reported category/national historical GHG value. |
| Calculated_ktCO2e | Complete sum of the mapped projection inputs; blank if any required input is unavailable. |
| Difference_ktCO2e | Calculated minus reported; shown only when both are available. |
| Difference_pct | Difference divided by the absolute reported value, times 100; blank for zero reference. |
| Status | Within tolerance, Difference requires review, Incomplete inputs, Reference unavailable, or Mapping unavailable. |
| Missing_Inputs | The specific components or gases blocking a complete total. |
| Zero_Assumptions | Explicit mapping policies treating a sole reported NO as zero. |
| Available_Contribution_Sum | Diagnostic sum of the known contributions, even if incomplete; not a complete national total. |
| Available_Sum_Difference_ktCO2e | That diagnostic sum minus Table10s1; do not interpret as a verified full-total difference. |
| Reported_Category_Sum_ktCO2e | Separate bridge using reported Table4 category GHG totals. |
| Category_Sum_Difference_ktCO2e / Category_Sum_Status | Checks whether those reported categories agree with Table10s1. It can pass while the pool reconstruction is incomplete. |
| Reported_Table4_Total_ktCO2e / Table4_Total_Difference_ktCO2e / Table4_Total_Status | Independently compares the already reported Table4 national GHG total with Table10s1; this is not a reconstruction from pools. |

All emission comparisons are in kt CO2e. Carbon gains have a
negative CO2 sign: kt C x (-44/12). An explicit area (kha) x carbon factor
(t C/ha) yields kt C before this conversion. The tab records source selectors,
values, conversion factors and available area/factor information for each
component. Implied factors for absolute stock-change components use the default
category/soil-area basis. A separate custom activity-driver CSV used in the
projection code is not read here; the historical native-amount reconstruction
remains valid, but those displayed default driver details should be reviewed if
you use custom activity definitions. HWP and direct gas amounts retain their
permitted absolute-amount basis.

Tolerance is read from each GHG mapping target's Tolerance_Mt and converted to
kt (default 1e-6 Mt = 0.001 kt). Incomplete inputs never pass because their known
contributions happen to equal the reference. NA/IE/NE/combined notation is not
silently converted to zero. No balancing residual is introduced.

The check exposed a previously missed source label, 4.H. Other (please specify).
It is now explicitly recognized as the catalog's 4.H. Other in Table4/Table10s1;
this fills previously unextracted Other values/notations from the source.
Later source-layout improvements are documented in VALIDATION_MULTICOUNTRY.md.

See VALIDATION_RECONCILIATION.md for the test results and the real input gaps
exposed in the supplied samples.

## Outputs

For each country, the tool creates:

- `Data_view_CAN.xlsx`: the original Data sheet plus the Reconciliation check; the same Data tab name and metadata
  columns as the supplied Data view. Headers start at B5, year values at I5,
  data at B6. The fields are ID, ISO3 code, Sector, Table, Input_row,
  Input_column, Unit, then chronological inventory years. The space after the
  template's `Unit ` header is retained. Auxiliary To view/Admin sheets from the
  example workbook are not copied. No observation from Australia is copied.
- `Data_view_CAN.audit.csv`: one record per requested selector/year, including
  file, sheet, exact source cell, status and output value. Missing annual files,
  unmatched/ambiguous labels, unconfirmed units, uncached formulas and source
  blanks are distinct problems. This CSV opens in Excel.
- `Data_view_CAN.raw_cells.csv.gz`: every nonempty cell from **every worksheet**
  of the selected source workbooks, with coordinates, source value/formula and
  cached value. This includes country-specific categories outside the catalog.
  A merged header is stored at its original top-left cell. This archive stores
  cell content, not Excel formatting/objects; retain original source files too.
- `Data_view_CAN.summary.json`: status counts, input hashes, selected years and
  files, and template/unit assumptions.

The supplied `crf_catalog.csv` contains 2,341 distinct selectors derived from
Australia's metadata in the attached Data view, covering all 15 LULUCF tables
represented there. Thirty-six exact repeated selectors were removed; these
were in Table4.1. Only selector metadata was retained, with no historical data.
You may edit the catalog, or use your own workbook as the selector source:

```bash
python prepare_crf.py --country CAN --input-dir "CRT/CAN-CRT-2026" \
  --catalog "Data view.xlsx" --template-country AUS
```

The catalog is a starting schema, **not a complete country-independent inventory
of every possible CRF category**. Data includes its selected variables. New
country-specific rows and tables are retained in the raw archive; add reviewed
selectors to the catalog to bring them into Data. The current catalog does not
cover Agriculture. Adding Agriculture requires a reviewed catalog/header
mapping for those tables; merely changing Sector is insufficient.

Canada's Table4.1 explicitly separates managed and unmanaged destination land.
The importer adds those source-labelled destination columns for the catalog's
existing transition row categories. In each supplied country
this adds 72 selectors
(2,413 output rows total). The original unqualified template destinations remain
blank where the source has no such column; their Missing_column audit entries
are not loss of the newly retained, separately labelled Canadian values.
Other country-specific subdivisions remain available in the raw archive until
a reviewed selector is added; they are not silently mapped to Australian rows.

## Select inventory years and versions explicitly

The inventory year differs from the submission year. Do not mix submissions in
one country folder. The tool uses an explicit manifest first; otherwise it
looks for labelled inventory-year metadata or consistent year values in the first
row of the Table sheets. It also recognizes the structured ISO-CRT-submission-Vversion-inventory-year
filename. For other filenames it requires a unique candidate year. Ambiguity stops the import instead of guessing.

Create manifest.csv with **actual filenames and their inventory years**, e.g.:

```csv
File,Year
CAN_2025_1990.xlsx,1990
CAN_2025_1991.xlsx,1991
CAN_2025_2023.xlsx,2023
```

Run with `--manifest manifest.csv`, or set MANIFEST near the top of the script.
The manifest selects only listed files. Duplicate inventory years are rejected:
choose the desired version instead of relying on file sorting. When only the
filename supplies the year, `--submission-year 2025` can exclude 2025 from the
candidate years. Explicit metadata conflicts still require a manifest.

Table10s1 is treated as a time-series table: its year-labelled columns are read
from the latest selected inventory-year workbook. Older versions cannot silently
overwrite that summary. Other tables use the year of each annual workbook.
If a summary year lacks an annual workbook, the corresponding detailed values
remain blank and are reported as Missing_annual_workbook.

## Matching and units

Matching normalizes whitespace, case, Unicode typography and trailing numeric
footnotes. Meaningful qualifiers such as `(managed)` or `(unmanaged)` remain.
Merged headers, flattened grouped headers and the two-level headers used in
Tables4.A–F are supported. Numeric footnotes including (9.10) and repeated
(6)(7) are removed; literal Excel _x000d_ escapes are normalized.
Source rows and columns must match uniquely; the tool never first-picks an
ambiguous label. Some historical/country-specific layouts will need overrides.

Values retain their source signs and numeric zero. Source notation NO, NE, NA,
IE and C remains text, including combinations such as IE,NA,NO. Blank cells and extraction failures never become NO or
zero. Formulas are read using saved cached results: openpyxl does not calculate
Excel formulas. An uncached formula is logged and left blank; open/recalculate
and save the original workbook in Excel/LibreOffice if required.

By default, the expected unit must be found in the matched column's header area.
If it cannot be confirmed, the value is left blank and flagged. A whole-table
unit heading or a differently expressed unit may therefore require a mapping.
There is no automatic unit conversion or GWP recalculation. Avoid treating a
unit mismatch as a missing-data problem. After manually checking the units of
an entire source set, `--accept-template-units` explicitly permits the expected
catalog unit when that check cannot be automated; every such value is audited.
This option is off by default.

## Explicit country-specific cell mappings

Use overrides.csv for reviewed exceptions rather than changing extraction code.
The optional Year is an inventory year; blank applies to every annual workbook.
Selectors must match the catalog; Unit corresponds to its `Unit ` field.

```csv
Table,Input_row,Input_column,Unit,Year,Sheet,Cell,Multiplier
Table4.A,4.A. Total forest land,Total area,kha,2023,Table4.A,C10,0.001
```

**This is an illustrative coordinate, not a mapping validated for Canada.**
The override selects a cell and explicitly confirms the target unit. Multiplier
converts source units to the catalog unit (e.g. ha to kha = 0.001). Use 1 when
no conversion is needed. Run with `--overrides overrides.csv` or set OVERRIDES.
A Cell like `G10;G20` explicitly sums multiple numeric contributions, useful
for a reviewed split HWP total. Any missing/non-numeric contribution makes the
sum unavailable: notation is not automatically replaced with zero. For the
observed HWP layout with one 4.G(I) domestic section and one 4.G(II) export
section, the canonical 4.G. TOTAL HWP is now derived from both numeric totals
and labelled Derived_HWP_domestic_plus_exports in the audit. This was checked
against Table4 C29 in the supplied Canada workbooks. A single Australian
4.G. TOTAL HWP row with an explanatory suffix is also recognized; its reported
value is used directly, without adding its subcategories. Missing/ambiguous sections
do not produce a total, and subcategories are not double-counted.

## Using prepared data in projections later

Keep each country's prepared output separate for QA first. This tool does not
append to or replace your existing multicountry Data view. A later deliberate
merge should union years and check selector/unit duplicates, then update the
V4 dataset path. Alternatively, for a one-country test, point V4's Datasets
entry at Data_view_CAN.xlsx, Sheet=Data and Header_Row=5 in the projection
configuration and select only CAN. The projection input settings remain a
separate step. Pool/EF/AD accounting mappings also need country validation:
importing CRF data alone does not establish reconciliation to Table10s1.

Normal runs automatically replace this import's previous workbook, extraction
audit, raw-cell archive and JSON summary. No --overwrite parameter is needed in
PyCharm. OVERWRITE_OUTPUT=True near the top of prepare_crf.py controls the
default. Use --no-overwrite to retain the previous stop-if-existing behavior,
or a different output name to keep another run. Source files are never saved.

## Validation and improvements over My_functions.py

- Independent entry point, no plotting, forecasting, pickle or Excel automation.
- One country per run; explicit paths and years rather than hard-coded ranges.
- Reusable selector catalog; duplicate-template checks.
- Workbook reads rather than repeated xlwings application launches.
- Separate missing, notation, formula, ambiguity and unit diagnostics.
- Raw cell archive and file hashes preserve evidence for mappings and new rows.
- No unrestricted stripping of parenthetical category information.
- Table10s1 summary extracted as a full year-labelled series.
- A failed parse is staged away from the final Data view output.

Run `python -m unittest discover -s tests -v` to exercise the synthetic fixtures.
These checks cover merged headers, summary-year extraction, preserved zero and
notation, missing rows, blank cells, uncached formulas, duplicate matches/years,
manifest selection, unit guards, explicit scales/sums and overwrite protection.


## Repeating the source regression tests

The original CRF/CRT source files are not bundled. Set CRF_SAMPLE_DIR to the
folder containing them and run the tests to include the applicable real-file integration
checks alongside the synthetic and year-range tests:

```bash
CRF_SAMPLE_DIR="/path/to/originals" python -m unittest discover -s tests -v
```

Without the required originals, each applicable real-file class reports a skip. The provided
validation report records the full run against your supplied originals.

## Additional country layouts and provenance

HWP headers/units are matched within the reporting block above each candidate
row. A unique populated canonical total is selected when the alternative total
blocks are blank. Multiple populated canonical totals are flagged
Ambiguous_HWP_reporting_blocks; none is selected arbitrarily. The narrowly
defined exception is agreement on a sole NO in every populated canonical total:
this remains the text NO, with all contributing cells recorded, after each
block passes the unit check. This does not choose or sum reporting approaches. Qualified HWP
labels and trailing whitespace in sheet names are supported. The existing
reviewed domestic-plus-export rule is retained when no populated canonical
total is available. Missing HWP contributions remain unavailable.

Strict numeric text such as "0" or "-1.2e-3" is read as a number and audited as
Numeric_text. Commas/localized numeric formats are not guessed. Whitespace-only
cells and reported dash/ellipsis markers remain unavailable. Raw originals are
preserved in the cell archive. Explicit summary year labels can carry a numeric
footnote; grouped year placeholders are never expanded into data columns.

The source's reported country/submission headers are recorded per workbook in
summary.json. EUA files supplied for this validation report EUU. EUA/EUU is an
explicit accepted alias with a visible warning; the selected output identifier
EUA is retained. No assumption about EU membership or geographic coverage is
made. Other detected three-letter country mismatches are rejected.

For countries without reviewed projection mappings, Reconciliation retains
Status=Mapping unavailable for the pool reconstruction. It additionally compares
the native Table4 national GHG total and the eight non-overlapping reported
Table4 category totals with Table10s1 where available. The reported category sum
requires all categories: only a sole reported NO is accepted as zero, with no
conversion of NA, IE, NE, mixed notation or missing values. These bridges use
already reported kt CO2e and do not invent GWP factors. The Table4 total bridge
uses a tolerance of 0.001 kt CO2e. An unavailable reference never passes.

## Reviewed legacy-label compatibility

The explicit ROW_LABEL_ALIASES in layouts.py support eight Table4(III) source
labels with corrected destination names, plus Table4(IV)'s Other (please specify).
Legacy output selectors/IDs remain unchanged. Alternative matches carry
Reviewed_row_label_alias in the audit; the source label and exact cell remain
traceable in the raw archive. Both spellings present means ambiguous, never a
first-row selection. See VALIDATION_RUS_CHE.md for the exact label pairs and
which new values were recovered. Other unrecognized labels remain missing.

## Repeated HWP NO reporting and duplicate downloads

Monaco reports NO in the totals of both HWP approaches A and B. When every
populated canonical HWP total is a sole NO and its units are confirmed, Data now
retains NO. The audit status is Notation; Agreed_NO_HWP_reporting_blocks, with
both source cells (G10;G20 in the supplied Monaco originals). Here the semicolon
lists corroborating cells, not numbers to add. No numerical value is inferred.
Mixed keys (for example NA,NO), different states, NO combined with numeric zero,
and multiple numeric totals remain ambiguous. Required-input checks accept
this reported NO only where Allow_NO=True, as for the supplied HWP requirement.

The newly supplied 2024(1) files are identical to the earlier 2024 files for MCO
and TUR. Keep one copy of each annual workbook in the input folder, or use the
included sample manifests to select one. The importer deliberately rejects
multiple workbooks for the same inventory year; it does not silently choose a
version or combine duplicate downloads. Inventory year comes from workbook
metadata when available, so the (1) download suffix does not alter it.
