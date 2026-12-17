# LANTERN

LANTERN projects national and regional AFOLU (agriculture, forestry and other land use) greenhouse-gas emissions and removals. It builds the history from countries' reported inventories (UNFCCC CRT/CRF tables) and projects it forward with Amazon Chronos-2 and a set of statistical methods, optionally under SSP scenario covariates (population, GDP).

**Version 0.1.0 — first public release.** This repository contains the code and configuration only. **No input data are included** (see [Input data](#input-data)).

## Repository layout

```
crf_import/   Historical data processing: reads countries' annual CRT/CRF workbooks,
              builds the harmonised "Data view" history and the LULUCF pool mapping
              (LANTERN/lulucf_pool_config.xlsx), and reconciles it against reported totals.
LANTERN/      Projections: country and regional forecasts (Chronos-2 and statistical
              methods), LULUCF pool/gas totals, scenarios, regional aggregation, Excel/CSV output.
```

The two folders must stay side by side: `crf_import` writes the pool mapping into `../LANTERN/`.

## Installation

Python 3.10 or later.

```bash
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

`torch` and `chronos-forecasting` are needed only for Chronos-2 forecasts. Without them, run with `--statistical-only`.

## Workflow

### 1. Process historical inventory data (`crf_import`)

Place a country's annual CRT workbooks in `crf_import/CRT/<ISO3>-CRT-<year>/`, then:

```bash
cd crf_import
python prepare_crf.py --country CAN --input-dir "CRT/CAN-CRT-2026"
```

This writes `crf_import/prepared/Data_view_<ISO3>.xlsx` (with an audit, a summary and a reconciliation report) and updates that country's rows in `LANTERN/lulucf_pool_config.xlsx` (the previous version is backed up to `LANTERN/config_backups/`). See [`crf_import/README.md`](crf_import/README.md) for all options.

The prepared country sheets are combined into the projection input `LANTERN/inputs/Data view.xlsx` (sheet `Data`, headers on row 5).

### 2. Run projections (`LANTERN`)

```bash
cd LANTERN
python main.py validate                  # check configuration and input files, no inference
python main.py run                       # configured projections
python main.py run --only AUS,CAN        # smaller test run
python main.py run --statistical-only    # no Chronos / torch needed
python main.py scenarios                 # SSP scenario runs (scenario_config.csv)
```

Results are written to `LANTERN/outputs/`. Settings live in `country_config.xlsx` (countries, regions, methods, projection years), `lulucf_pool_config.xlsx`, `lulucf_activity_config.csv` and `scenario_config.csv`. See [`LANTERN/README.md`](LANTERN/README.md), [`LANTERN/CODE_GUIDE.md`](LANTERN/CODE_GUIDE.md) and [`LANTERN/SCENARIO_GUIDE.md`](LANTERN/SCENARIO_GUIDE.md).

## Input data

The data are not distributed with this repository. To run the model, obtain them from their sources and place them as follows:

| Data | Location | Source |
|---|---|---|
| Annual CRT/CRF inventory workbooks per country | `crf_import/CRT/<ISO3>-CRT-<year>/` | UNFCCC national inventory submissions |
| Harmonised detailed inventory ("V4" pipeline) | `LANTERN/inputs/Data view.xlsx` | Built from step 1 |
| Country-sector GHG totals ("Extended" pipeline) | `LANTERN/inputs/GHG-NDC-LTS-2026.xlsx` | GHG-NDC-LTS dataset |
| Historical and SSP population and GDP series | `LANTERN/Projection data/` | SSP database; World Bank |

File names and sheets expected for each dataset are set in `LANTERN/country_config.xlsx` (sheet `Datasets`) and `LANTERN/scenario_config.csv`.

## Tests

```bash
cd LANTERN && python -m pytest tests
cd crf_import && python -m pytest tests
```

Tests that need original CRT workbooks are skipped unless `CRF_SAMPLE_DIR` points to a folder containing them.

## Licence

[Apache License 2.0](LICENSE).
