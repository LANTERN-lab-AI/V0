# Monaco and Türkiye validation

## Source coverage and outputs

The current and earlier attachments provide ten distinct annual source workbooks
and two identical downloaded copies of 2024. All belong to submission 2026 V1.0.

| Country | Annual years tested | Prepared output |
|---|---|---|
| MCO | 1990, 1993, 2007, 2012, 2024 | mco_tur_results/Data_view_MCO.xlsx |
| TUR | 1993, 1996, 2009, 2011, 2024 | mco_tur_results/Data_view_TUR.xlsx |

The SHA-256 hashes of each 2024.xlsx and 2024(1).xlsx pair are identical. The
included sample manifests select the (1) copy and the four other annual files,
so there is one observation per inventory year. Originals are not bundled.
Do not place both copies in a normal country input folder unless a manifest
selects one: duplicate years deliberately remain an error.

The outputs contain Data and Reconciliation with the established metadata,
2,413 selectors, and the inclusive 1990–2024 year columns. Only five supplied
years have annual detail. National Table10s1 history comes from the latest 2024
workbook and covers all 35 requested years. Missing annual files are not filled
from national totals. Every worksheet's nonempty source cells are also retained
in the raw archive, including country-specific content outside the Data catalog.

## Runtime correction

Monaco has two populated canonical HWP totals: Approach A G10 and Approach B G20.
Both explicitly report the sole notation key NO in every supplied year. The
previous importer marked these as Ambiguous_HWP_reporting_blocks and left its
canonical HWP output blank, even though both source totals agree that the
activity does not occur.

The updated code preserves the text NO when every populated canonical total
reports exactly NO and each block has confirmed units. The audit records both
cells and Notation; Agreed_NO_HWP_reporting_blocks. It does not select a method,
add reporting approaches, infer a numerical zero or copy a national total into
a missing pool. A sole NO is distinct from NA,NO, IE,NO, blank cells and numeric
zero. Multiple numeric totals (even if equal), conflicting states and mixed
notation remain ambiguous. The existing explicit template-unit override remains
available and audited, but was not used for these sources.

Required-input warnings no longer incorrectly flag HWP as unavailable for
Monaco's supplied years, because the existing checklist explicitly accepts NO.
Warnings for absent annual years remain. The numeric precision, signs, GWP
settings, scientific pool/gas mapping and output Data structure are unchanged.

## Findings

- Both countries' reported Table4 national GHG totals match Table10s1 for all
  five supplied annual years, within the existing 0.001 kt CO2e tolerance.
- Monaco reports forest area, forest carbon-stock changes and forest emissions
  as NO. These remain notation text in Data. Monaco's reported Table4 category
  sum also matches Table10s1 using the explicitly documented sole-NO policy for
  that separate diagnostic. Monaco has no reviewed pool/gas mapping in the
  supplied workbook, so pool reconstruction remains Mapping unavailable.
- Türkiye's HWP source is the qualified total at Table4.Gs1 G11, which matches
  Table4 C29 for every supplied year. Forest area, living-biomass stock change
  and forest CO2 match Table4.A D10, P10 and U10.
- Türkiye's reported Other category contains IE, so the strict category-sum
  diagnostic remains Incomplete reported categories. Its existing pool/gas
  reconstruction is also incomplete: examples include IE,NO for cropland CH4,
  NA,NO for grassland CH4, blank HWP CH4/N2O sources, and missing/IE inputs in
  Other. These are retained and listed in Missing_Inputs; none is forced to zero
  to obtain an apparent match. Passing the national reported-total check does
  not validate the pool mapping or establish readiness for pool-based forecasts.
- The remaining missing detailed rows in the supplied nitrogen/soil/wetland
  tables are genuinely absent source subcategories. Parent values are not
  propagated into them. Prior reviewed Table4(III) aliases continue to recover
  Türkiye's applicable source rows without changing output identifiers.

## Validation

The new integration tests compare all 16,950 populated audit values (7,865 MCO
and 9,085 TUR) with independent reads
of the original cells, and every saved Data value with the audit. They check
key forest and HWP coordinates, national history, reported-total comparisons,
notation preservation, warning behavior and the identical 2024 copies. Five
synthetic tests cover agreed NO, NO versus numeric zero, identical numeric totals,
mixed notation, and an unconfirmed unit in one reporting block.

The full regression run includes the previous 25 originals from AUS, CAN, BLR,
ISL, EUA, RUS and CHE, plus the ten distinct MCO/TUR originals: 35 distinct
workbooks in total. All **84 tests passed in 331.849 seconds**, with no skipped
classes. All output values, including blanks, in the seven earlier countries'
prepared Data sheets are unchanged from the previous version (compared using
the extraction audits, with each workbook independently checked against its
audit by the tests). See all_country_tests.log for the detailed result.

## Running

Use prepare_crf.py independently of the projection model. Edit COUNTRY,
INPUT_DIR, START_YEAR and END_YEAR at the top, or run:

```bash
python prepare_crf.py --country MCO --input-dir "/path/to/monaco/originals"
python prepare_crf.py --country TUR --input-dir "/path/to/turkiye/originals"
```

Defaults remain inclusive 1990–2024 with automatic overwrite of previous
outputs. Add --manifest MCO_sample_manifest.csv or TUR_sample_manifest.csv to
reproduce the five-file samples; those manifests require the exact supplied
filenames. For a complete annual collection, omit the sample manifest or replace
it with a complete list. No Chronos or projection code is executed.
