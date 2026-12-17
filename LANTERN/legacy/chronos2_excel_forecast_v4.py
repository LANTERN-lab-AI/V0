"""
Chronos-2 forecasting for annual time series stored row-wise in an Excel workbook.

Designed for the workbook layout in "Data view.xlsx":
- sheet: Data
- Excel row 5 contains the headers
- metadata columns: ID, ISO3 code, Sector, Table, Input_row, Input_column, Unit
- annual historical observations beginning in 1990
- the latest historical year is detected automatically from the workbook

The script:
1. Reads the wide-format Excel data and automatically detects the latest populated year.
2. Creates a unique series_uid for every source row (the workbook ID is not unique).
3. Converts inventory notation keys / non-numeric entries (e.g. NO, NE, NA, IE) to NaN.
4. Keeps only series with at least MIN_NUMERIC_OBSERVATIONS numeric observations.
5. Converts the eligible series to Chronos-2 long format.
6. Generates annual forecasts with point and probabilistic estimates.
   The annual frequency is inferred from the regular YYYY-01-01 timestamp grid for
   compatibility with Chronos-2 versions that do not accept predict_df(freq=...).
7. Writes an auditable Excel workbook containing forecasts, combined history + forecasts,
   and the status of every original source row.

Install dependencies first, for example:
    pip install -U "chronos-forecasting>=2.0" pandas openpyxl torch
"""

from __future__ import annotations

from pathlib import Path
import importlib.metadata
import math
import re
import sys
import time

import numpy as np
import pandas as pd
import torch
from chronos import Chronos2Pipeline


# =============================================================================
# USER SETTINGS
# =============================================================================

INPUT_FILE = Path("Data view.xlsx")
INPUT_SHEET = "Data"
HEADER_EXCEL_ROW = 5          # Header is on row 5 in Excel (pandas uses header=4)
OUTPUT_FILE = Path("chronos2_projections.xlsx")

HISTORICAL_START_YEAR = 1990  # Earliest year to include in the historical context
# The latest historical year is detected automatically from the year columns that
# actually contain data. For example, if the workbook extends to 2025, forecasts
# will automatically start in 2026.
FORECAST_END_YEAR = 2060      # Change this if a different projection horizon is desired

# Sparse series can technically be passed to Chronos-2, but very short histories are
# usually not useful for long-horizon projections. Change to 3, 5, etc. if desired.
MIN_NUMERIC_OBSERVATIONS = 10

QUANTILE_LEVELS = [0.1, 0.5, 0.9]
MODEL_BATCH_SIZE = 256
SERIES_PER_CHUNK = 500        # External chunking limits RAM use for large workbooks

# Optional filters for test runs. Use None to include everything.
# Examples: FILTER_ISO3 = {"AUS", "CAN"}; FILTER_SECTOR = {"LULUCF"}
FILTER_ISO3: set[str] | None = None
FILTER_SECTOR: set[str] | None = None
FILTER_TABLE: set[str] | None = None

# "auto" selects CUDA when available, otherwise CPU.
# CPU is compatible but may be much slower for thousands of series.
DEVICE = "auto"

MODEL_NAME = "amazon/chronos-2"


# =============================================================================
# HELPERS
# =============================================================================

def choose_device(requested: str) -> str:
    """Return a device string accepted by Chronos-2 / transformers."""
    requested = requested.lower()
    if requested == "auto":
        return "cuda" if torch.cuda.is_available() else "cpu"
    if requested == "cuda" and not torch.cuda.is_available():
        raise RuntimeError("DEVICE='cuda' was requested, but CUDA is not available.")
    if requested not in {"cpu", "cuda"}:
        raise ValueError("DEVICE must be one of: 'auto', 'cpu', 'cuda'.")
    return requested


def _parse_year_column(column_name: object) -> int | None:
    """Return a four-digit calendar year from an Excel column header, if present."""
    text = str(column_name).strip()
    match = re.fullmatch(r"(\d{4})(?:\.0)?", text)
    return int(match.group(1)) if match else None


def detect_historical_years(raw: pd.DataFrame) -> list[str]:
    """Detect the latest populated historical year and return a continuous annual range."""
    year_columns: dict[int, str] = {}
    for column in raw.columns:
        year = _parse_year_column(column)
        if year is not None and year >= HISTORICAL_START_YEAR:
            year_columns[year] = str(column).strip()

    if HISTORICAL_START_YEAR not in year_columns:
        raise ValueError(
            f"Could not find the required starting year column {HISTORICAL_START_YEAR}."
        )

    # Use the latest year column that actually contains at least one value. This prevents
    # pre-formatted but completely blank future year columns from being mistaken for history.
    populated_years: list[int] = []
    for year, column in year_columns.items():
        values = raw[column]
        has_data = (values.notna() & values.astype(str).str.strip().ne("")).any()
        if has_data:
            populated_years.append(year)

    if not populated_years:
        raise ValueError("No populated annual data columns were found in the workbook.")

    historical_end_year = max(populated_years)
    historical_years = [str(y) for y in range(HISTORICAL_START_YEAR, historical_end_year + 1)]

    # Chronos expects a regular annual timeline. If an intermediate year column is absent,
    # create it as NaN rather than silently shortening or irregularizing the time axis.
    missing_year_columns = [year for year in historical_years if year not in raw.columns]
    if missing_year_columns:
        print(
            "Warning: missing intermediate year columns were added as NaN: "
            + ", ".join(missing_year_columns)
        )
        for year in missing_year_columns:
            raw[year] = np.nan

    return historical_years


def read_and_prepare_wide_data(path: Path) -> tuple[pd.DataFrame, list[str], list[str]]:
    """Read the workbook, detect its historical period, create row IDs, and clean history."""
    if not path.exists():
        raise FileNotFoundError(f"Input workbook not found: {path.resolve()}")

    raw = pd.read_excel(
        path,
        sheet_name=INPUT_SHEET,
        header=HEADER_EXCEL_ROW - 1,
        engine="openpyxl",
    )
    raw = raw.dropna(axis=1, how="all").reset_index(drop=True)

    # Normalize column names. This also removes the trailing blank in the workbook's "Unit " column.
    raw.columns = [str(c).strip() for c in raw.columns]

    required_metadata = [
        "ID",
        "ISO3 code",
        "Sector",
        "Table",
        "Input_row",
        "Input_column",
        "Unit",
    ]

    missing_metadata = [c for c in required_metadata if c not in raw.columns]
    if missing_metadata:
        raise ValueError(
            "The workbook structure does not match the expected layout. "
            f"Missing metadata columns: {missing_metadata}"
        )

    # Remove rows with no source ID before detecting populated years, so stray cells outside
    # the actual data table cannot make the script think that history extends further in time.
    raw = raw.loc[raw["ID"].notna()].copy().reset_index(drop=True)
    historical_years = detect_historical_years(raw)

    # Preserve the exact source location because ID is not unique in this workbook.
    # Header is Excel row 5, therefore first data row is Excel row 6.
    raw["source_excel_row"] = np.arange(HEADER_EXCEL_ROW + 1, HEADER_EXCEL_ROW + 1 + len(raw))
    raw["series_uid"] = raw["source_excel_row"].map(lambda r: f"ROW_{int(r):06d}")

    # Keep an audit count of non-empty but non-numeric historical cells (e.g. NO, NE, NA, IE).
    original_history = raw[historical_years].copy()
    numeric_history = original_history.apply(pd.to_numeric, errors="coerce")

    raw["numeric_observations"] = numeric_history.notna().sum(axis=1)
    raw["non_numeric_historical_cells"] = (
        original_history.notna() & numeric_history.isna()
    ).sum(axis=1)

    # Chronos-2 uses NaN as the missing-value marker. Replace the original notation keys in the
    # modeling copy with NaN by assigning the numeric version back to the year columns.
    raw[historical_years] = numeric_history

    return raw, required_metadata, historical_years


def apply_optional_filters(df: pd.DataFrame) -> pd.DataFrame:
    """Apply optional country/sector/table filters without changing the source data."""
    mask = pd.Series(True, index=df.index)
    if FILTER_ISO3 is not None:
        mask &= df["ISO3 code"].astype(str).isin(FILTER_ISO3)
    if FILTER_SECTOR is not None:
        mask &= df["Sector"].astype(str).isin(FILTER_SECTOR)
    if FILTER_TABLE is not None:
        mask &= df["Table"].astype(str).isin(FILTER_TABLE)
    return df.loc[mask].copy()


def build_series_status(df: pd.DataFrame, metadata_cols: list[str]) -> pd.DataFrame:
    """Create an audit table describing whether each original row will be forecast."""
    status = df[
        ["series_uid", "source_excel_row"]
        + metadata_cols
        + ["numeric_observations", "non_numeric_historical_cells"]
    ].copy()

    status["eligible_for_forecast"] = status["numeric_observations"] >= MIN_NUMERIC_OBSERVATIONS
    status["status"] = np.where(
        status["eligible_for_forecast"],
        "Eligible for forecast",
        "Skipped: insufficient numerical history",
    )
    return status


def wide_chunk_to_chronos_long(chunk: pd.DataFrame, historical_years: list[str]) -> pd.DataFrame:
    """Convert row-wise annual data to Chronos-2 long-format input."""
    long_df = chunk[["series_uid"] + historical_years].melt(
        id_vars="series_uid",
        value_vars=historical_years,
        var_name="year",
        value_name="target",
    )

    long_df["year"] = long_df["year"].astype(int)
    long_df["timestamp"] = pd.to_datetime(long_df["year"].astype(str) + "-01-01")
    long_df["target"] = pd.to_numeric(long_df["target"], errors="coerce").astype(float)

    # Chronos only needs these three columns here. Passing metadata would cause it to be treated
    # as past covariates, which is not intended for this workflow.
    return long_df[["series_uid", "timestamp", "target"]].sort_values(
        ["series_uid", "timestamp"]
    ).reset_index(drop=True)


def forecast_all_series(
    pipeline: Chronos2Pipeline,
    eligible: pd.DataFrame,
    historical_years: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Forecast eligible series in chunks. Returns forecasts plus a table of any model errors."""
    historical_end_year = int(historical_years[-1])
    prediction_length = FORECAST_END_YEAR - historical_end_year
    if prediction_length <= 0:
        raise ValueError(
            f"FORECAST_END_YEAR ({FORECAST_END_YEAR}) must be later than the latest "
            f"detected historical year ({historical_end_year})."
        )

    forecast_parts: list[pd.DataFrame] = []
    error_records: list[dict[str, object]] = []

    n_series = len(eligible)
    n_chunks = math.ceil(n_series / SERIES_PER_CHUNK)

    for chunk_number, start in enumerate(range(0, n_series, SERIES_PER_CHUNK), start=1):
        stop = min(start + SERIES_PER_CHUNK, n_series)
        chunk = eligible.iloc[start:stop].copy()
        context_df = wide_chunk_to_chronos_long(chunk, historical_years)

        print(
            f"Forecasting chunk {chunk_number}/{n_chunks}: "
            f"series {start + 1:,}-{stop:,} of {n_series:,}"
        )

        try:
            pred = pipeline.predict_df(
                context_df,
                prediction_length=prediction_length,
                quantile_levels=QUANTILE_LEVELS,
                id_column="series_uid",
                timestamp_column="timestamp",
                target="target",
                batch_size=MODEL_BATCH_SIZE,
                # Do not pass freq= here. Some Chronos-2 releases do not expose
                # freq as a predict_df argument and forward it to predict(), where
                # it raises: TypeError: Unexpected keyword arguments: ['freq'].
                # Because this script constructs a complete annual timestamp grid
                # (YYYY-01-01), Chronos/pandas can infer the annual frequency safely.
                validate_inputs=True,
            )
            forecast_parts.append(pred)

        except Exception as chunk_error:
            # A single unusual series should not prevent the other series from being projected.
            print(
                f"  Chunk failed ({type(chunk_error).__name__}: {chunk_error}). "
                "Retrying its series one at a time..."
            )
            for _, one_series in chunk.iterrows():
                one_df = wide_chunk_to_chronos_long(one_series.to_frame().T, historical_years)
                try:
                    pred_one = pipeline.predict_df(
                        one_df,
                        prediction_length=prediction_length,
                        quantile_levels=QUANTILE_LEVELS,
                        id_column="series_uid",
                        timestamp_column="timestamp",
                        target="target",
                        batch_size=1,
                        validate_inputs=True,
                    )
                    forecast_parts.append(pred_one)
                except Exception as series_error:
                    error_records.append(
                        {
                            "series_uid": one_series["series_uid"],
                            "source_excel_row": one_series["source_excel_row"],
                            "error_type": type(series_error).__name__,
                            "error_message": str(series_error),
                        }
                    )
                    print(f"    Skipped {one_series['series_uid']}: {series_error}")

    if not forecast_parts:
        raise RuntimeError("Chronos-2 did not produce any forecasts.")

    forecasts = pd.concat(forecast_parts, ignore_index=True)
    errors = pd.DataFrame(error_records)
    return forecasts, errors


def clean_forecast_output(pred: pd.DataFrame) -> pd.DataFrame:
    """Rename Chronos output columns and add calendar year."""
    out = pred.copy()
    out["timestamp"] = pd.to_datetime(out["timestamp"])
    out["year"] = out["timestamp"].dt.year

    rename_map = {
        "predictions": "chronos2_point",
        "0.1": "chronos2_p10",
        "0.5": "chronos2_p50",
        "0.9": "chronos2_p90",
    }
    out = out.rename(columns=rename_map)

    wanted = [
        "series_uid",
        "year",
        "timestamp",
        "chronos2_point",
        "chronos2_p10",
        "chronos2_p50",
        "chronos2_p90",
    ]
    missing = [c for c in wanted if c not in out.columns]
    if missing:
        raise ValueError(f"Unexpected Chronos-2 output. Missing columns: {missing}")
    return out[wanted]


def build_wide_outputs(
    eligible: pd.DataFrame,
    forecasts: pd.DataFrame,
    metadata_cols: list[str],
    historical_years: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Build point-forecast-only and combined historical + point-forecast wide tables."""
    metadata_order = ["series_uid", "source_excel_row"] + metadata_cols + ["numeric_observations"]
    meta = eligible[metadata_order].copy()

    point_wide = forecasts.pivot(
        index="series_uid", columns="year", values="chronos2_point"
    ).reset_index()
    point_wide.columns = [str(c) for c in point_wide.columns]

    forecast_wide = meta.merge(point_wide, on="series_uid", how="left")
    historical_end_year = int(historical_years[-1])
    forecast_years = [str(y) for y in range(historical_end_year + 1, FORECAST_END_YEAR + 1)]
    forecast_wide = forecast_wide[metadata_order + forecast_years]

    history = eligible[metadata_order + historical_years].copy()
    combined = history.merge(point_wide, on="series_uid", how="left")
    combined = combined[metadata_order + historical_years + forecast_years]

    return forecast_wide, combined


def attach_metadata_to_long_forecast(
    eligible: pd.DataFrame,
    forecasts: pd.DataFrame,
    metadata_cols: list[str],
) -> pd.DataFrame:
    """Attach workbook metadata to every long-format forecast row."""
    metadata_order = ["series_uid", "source_excel_row"] + metadata_cols + ["numeric_observations"]
    meta = eligible[metadata_order].copy()
    out = forecasts.merge(meta, on="series_uid", how="left", validate="many_to_one")
    final_order = metadata_order + [
        "year",
        "timestamp",
        "chronos2_point",
        "chronos2_p10",
        "chronos2_p50",
        "chronos2_p90",
    ]
    return out[final_order].sort_values(["source_excel_row", "year"]).reset_index(drop=True)


def write_output_workbook(
    output_path: Path,
    run_info: pd.DataFrame,
    status: pd.DataFrame,
    forecast_long: pd.DataFrame,
    forecast_wide: pd.DataFrame,
    combined: pd.DataFrame,
    errors: pd.DataFrame,
) -> None:
    """Write all results to one Excel workbook using openpyxl.

    openpyxl is also used to read .xlsx input files, so this avoids requiring
    the optional xlsxwriter package solely for output.
    """
    from openpyxl.utils import get_column_letter

    frames = {
        "Run_Info": run_info,
        "Series_Status": status,
        "Forecast_Long": forecast_long,
        "Forecast_Wide": forecast_wide,
        "Historical_Forecast": combined,
    }
    if not errors.empty:
        frames["Model_Errors"] = errors

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, frame in frames.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)

            # Light usability formatting; no changes to the data itself.
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            if len(frame.columns) > 0:
                last_col = get_column_letter(len(frame.columns))
                last_row = len(frame) + 1  # +1 for the header row
                ws.auto_filter.ref = f"A1:{last_col}{last_row}"


def main() -> None:
    started = time.time()

    print(f"Reading: {INPUT_FILE.resolve()}")
    data, metadata_cols, historical_years = read_and_prepare_wide_data(INPUT_FILE)

    status_all = build_series_status(data, metadata_cols)
    filtered = apply_optional_filters(data)
    filtered_ids = set(filtered["series_uid"])
    excluded_by_filter = ~status_all["series_uid"].isin(filtered_ids)
    status_all.loc[excluded_by_filter, "eligible_for_forecast"] = False
    status_all.loc[excluded_by_filter, "status"] = "Skipped: excluded by optional filter"

    eligible = filtered.loc[
        filtered["numeric_observations"] >= MIN_NUMERIC_OBSERVATIONS
    ].copy().reset_index(drop=True)

    historical_end_year = int(historical_years[-1])
    print(f"Detected historical period: {HISTORICAL_START_YEAR}-{historical_end_year}")
    print(f"Forecast period: {historical_end_year + 1}-{FORECAST_END_YEAR}")
    print(f"Total source rows: {len(data):,}")
    print(f"Rows after optional filters: {len(filtered):,}")
    print(
        f"Eligible numeric series (>= {MIN_NUMERIC_OBSERVATIONS} observations): "
        f"{len(eligible):,}"
    )

    if eligible.empty:
        raise RuntimeError("No time series are eligible for forecasting under the current settings.")

    try:
        chronos_version = importlib.metadata.version("chronos-forecasting")
        print(f"Installed chronos-forecasting version: {chronos_version}")
    except importlib.metadata.PackageNotFoundError:
        pass

    device = choose_device(DEVICE)
    print(f"Loading {MODEL_NAME} on device: {device}")
    pipeline = Chronos2Pipeline.from_pretrained(MODEL_NAME, device_map=device)

    raw_forecasts, errors = forecast_all_series(pipeline, eligible, historical_years)
    forecasts = clean_forecast_output(raw_forecasts)

    # Remove any series that ultimately failed at model inference from the output metadata tables.
    successful_ids = set(forecasts["series_uid"].unique())
    eligible_success = eligible.loc[eligible["series_uid"].isin(successful_ids)].copy()

    forecast_long = attach_metadata_to_long_forecast(
        eligible_success, forecasts, metadata_cols
    )
    forecast_wide, combined = build_wide_outputs(
        eligible_success, forecasts, metadata_cols, historical_years
    )

    # Update the audit status to reflect the actual model outcome.
    status_all.loc[status_all["series_uid"].isin(successful_ids), "status"] = "Forecasted"
    if not errors.empty:
        failed_ids = set(errors["series_uid"].astype(str))
        status_all.loc[status_all["series_uid"].isin(failed_ids), "eligible_for_forecast"] = False
        status_all.loc[status_all["series_uid"].isin(failed_ids), "status"] = "Skipped: Chronos-2 model error"

    elapsed_minutes = (time.time() - started) / 60.0
    historical_end_year = int(historical_years[-1])
    prediction_length = FORECAST_END_YEAR - historical_end_year
    run_info = pd.DataFrame(
        {
            "Setting": [
                "Input file",
                "Input sheet",
                "Historical period",
                "Forecast period",
                "Prediction length (years)",
                "Minimum numeric observations",
                "Quantile levels",
                "Model",
                "Device",
                "Model batch size",
                "Series per chunk",
                "Total source rows",
                "Eligible series after filters",
                "Successfully forecast series",
                "Model-error series",
                "Elapsed minutes",
            ],
            "Value": [
                str(INPUT_FILE),
                INPUT_SHEET,
                f"{HISTORICAL_START_YEAR}-{historical_end_year}",
                f"{historical_end_year + 1}-{FORECAST_END_YEAR}",
                prediction_length,
                MIN_NUMERIC_OBSERVATIONS,
                ", ".join(map(str, QUANTILE_LEVELS)),
                MODEL_NAME,
                device,
                MODEL_BATCH_SIZE,
                SERIES_PER_CHUNK,
                len(data),
                len(eligible),
                len(successful_ids),
                0 if errors.empty else errors["series_uid"].nunique(),
                round(elapsed_minutes, 2),
            ],
        }
    )

    print(f"Writing output workbook: {OUTPUT_FILE.resolve()}")
    write_output_workbook(
        OUTPUT_FILE,
        run_info,
        status_all,
        forecast_long,
        forecast_wide,
        combined,
        errors,
    )

    print("Done.")
    print(f"Successfully forecast series: {len(successful_ids):,}")
    print(f"Forecast rows: {len(forecast_long):,}")
    if not errors.empty:
        print(f"Series with model errors: {errors['series_uid'].nunique():,}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"\nERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise
