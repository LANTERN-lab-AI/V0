# Russia and Switzerland: original-source validation

## Files and outputs

Six original workbooks were tested without editing their contents:

| Country | Submission | Inventory years | Prepared output |
|---|---|---|---|
| RUS | 2026 V1.0 | 1997, 2006, 2024 | rus_che_results/Data_view_RUS.xlsx |
| CHE | 2026 V1.0 | 1995, 2005, 2024 | rus_che_results/Data_view_CHE.xlsx |

Each output retains the Data and Reconciliation tabs, existing Data layout,
2,413 selectors, and the full requested 1990–2024 year columns. The latest 2024
Table10s1 supplies the national historical series for all 35 requested years;
annual detail is available only for the three supplied annual files per country.
Missing annual details remain blank with Missing_annual_workbook provenance.
The raw archive includes every worksheet's nonempty source cells, including
country-specific detail outside the selected Data schema. Original workbooks
are not bundled in this package.

## Changes made

The original template-derived catalog contains eight Table4(III) labels whose
written destination land use disagrees with the category code. Switzerland's
source rows use the correct destination labels, as does Russia's E.2.e row.
This previously caused values to be left blank as Missing_row_label.

The importer now accepts the following explicitly reviewed alternatives. The
legacy catalog label and output ID remain unchanged for compatibility with
existing mappings; consult the actual source label below when interpreting
these rows. The audit marks alternative matches with Reviewed_row_label_alias
and records the exact source cell. The original label remains in the raw archive.
This is not a fuzzy match or a general rule to ignore category descriptions.
If both legacy and alternative rows occur, extraction is flagged ambiguous.

| Table | Legacy catalog/output label | Reviewed source label |
|---|---|---|
| Table4(III) | 4(III).C.2.c. Wetlands converted to cropland | 4(III).C.2.c. Wetlands converted to grasslands |
| Table4(III) | 4(III).C.2.d. Settlements converted to cropland | 4(III).C.2.d. Settlements converted to grasslands |
| Table4(III) | 4(III).C.2.e. Other land converted to cropland | 4(III).C.2.e. Other land converted to grasslands |
| Table4(III) | 4(III).D.2.a. Forest land converted to grasslands | 4(III).D.2.a. Forest land converted to wetlands |
| Table4(III) | 4(III).D.2.b. Cropland converted to grasslands | 4(III).D.2.b. Cropland converted to wetlands |
| Table4(III) | 4(III).D.2.d. Settlements converted to cropland | 4(III).D.2.d. Settlements converted to wetlands |
| Table4(III) | 4(III).D.2.e. Other land converted to cropland | 4(III).D.2.e. Other land converted to wetlands |
| Table4(III) | 4(III).E.2.e. Other land converted to cropland | 4(III).E.2.e. Other land converted to settlements |
| Table4(IV) | 4(IV).H. Other | 4(IV).H. Other (please specify) |

The final mapping also recognizes Table4(IV)'s qualified Other label. In these
six originals its mapped cells are blank, and remain blank; recognizing the row
does not invent emissions. All aliases are declared in layouts.py as
ROW_LABEL_ALIASES. No unit, sign, GWP, projection mapping or zero policy was
changed. The changes can recover previously blank values in earlier countries
where the same reviewed source labels occur; the earlier country tests are
rerun on the updated code.

## Source and accounting findings

- Both countries' native Table4 national GHG totals agree with their latest
  Table10s1 values for every supplied annual year, within 0.001 kt CO2e.
  Independently summing the reported eight Table4 category GHG totals also agrees
  for all six annual observations. These are reported-total checks, not proof
  that all pool components reconstruct national emissions.
- HWP is extracted from the qualified canonical total at Table4.Gs1 G11 in all
  six files. Each value matches Table4 C29. Forest area, absolute living-biomass
  change and forest CO2 match Table4.A D10, P10 and U10 respectively.
- The label fixes recover 96 numeric values and 72 notation values in CHE
  Table4(III), plus 21 notation values in RUS Table4(III). These are selector/year
  cells across the supplied samples, not new independent national observations.
- Russia's Table4(I) has only the aggregate row and omits the catalog's country
  subcategory rows. Its 630 Missing_row_label audit entries are genuine source
  omissions, not a reason to copy aggregate values into all subcategories.
  Other missing detailed wetlands/mineralization subcategories likewise remain
  missing when not present in the originals.
- Russia's existing pool/gas mapping cannot produce a complete pool-derived
  national total from these inputs. For example, forest organic-soil carbon is
  reported as IE,NA,NO, and the mapped HWP CH4/N2O source cells are blank. Other
  required inputs contain mixed notation too. Reconciliation explicitly lists
  these in Missing_Inputs and keeps Calculated_ktCO2e blank. The supplied mapping
  has not been scientifically validated for Russia merely because the national
  reported-total bridges pass; additional source/accounting review is required.
- CHE has no country pool/gas/GWP mapping in the supplied mapping workbook.
  Its pool reconstruction remains Mapping unavailable, while the reported-total
  checks work. A reviewed mapping is needed before pool-based projections.

## Validation and running

The Russia/Switzerland integration checks compare all 11,101 populated audit
values with the original source cells and check all saved Data values against
the audit. They independently check the key forest/HWP coordinates, complete
national summary years, both reported-total bridges, recovered CHE labels,
genuine omitted Russian subcategories and preservation of mixed notation.
Four small tests additionally check exact alias handling, table scoping,
ambiguity when both labels exist, and refusal to match an unreviewed label with
the same code. The full regression suite includes the previous 19 originals
from AUS, CAN, BLR, ISL and EUA (25 original workbooks in total).
The full run passed **72 tests in 177.256 seconds**, with no skipped classes.
See all_country_tests.log for the detailed result. A comparison with the previous
prepared outputs found no changed or lost populated values for AUS, CAN, BLR,
ISL or EUA. The reviewed aliases additionally recover 168 previously blank cells
for AUS, 56 for CAN, 21 for ISL and 96 for EUA; BLR has no additional populated
cells from this change. These recovered values are checked against their actual
source cells by the regression suite.

For a normal country run, edit COUNTRY, INPUT_DIR, START_YEAR and END_YEAR in
prepare_crf.py, or use:

```bash
python prepare_crf.py --country RUS --input-dir "/path/to/russian/originals"
python prepare_crf.py --country CHE --input-dir "/path/to/swiss/originals"
```

Defaults remain inclusive 1990–2024 and automatic replacement of old generated
outputs. RUS_sample_manifest.csv and CHE_sample_manifest.csv reproduce just the
supplied three-file sample sets; use them only with those exact files. For a
complete annual collection, omit these sample selections or create a full list.
This remains a standalone importer: no projection model is executed.

To rerun all source tests, set CRF_SAMPLE_DIR to the folder containing the 25
originals and run python -m unittest discover -s tests -v. Source-dependent
classes are skipped if their originals are not available.
