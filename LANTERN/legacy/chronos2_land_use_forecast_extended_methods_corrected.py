"""
Forecast country-level Agriculture and LULUCF data from the 'Data' tab of
GHG-NDC-LTS-2026.xlsx using Amazon Chronos-2 plus simple statistical baselines.

This corrected version is designed for your workbook structure, where the
'Data' sheet has its actual table header on Excel row 12 and the historical
years are stored as wide columns from 1990 onward.

Output workbook:
    chronos2_country_sector_forecasts_extended.xlsx

Main output tabs:
    Historical_and_all_forecasts  -> historical rows + Chronos-2 + all simple forecasts
    Chronos2_forecasts            -> Chronos-2 forecast rows only, including p10/p50/p90
    Statistical_forecasts         -> simple statistical forecast rows only
    Historical_data               -> historical observations only
    Wide_value_for_plotting       -> one row per country-sector-method, years as columns

Install dependencies:
    pip install "chronos-forecasting[extras]>=2.2" pandas openpyxl numpy

Run from the folder containing GHG-NDC-LTS-2026.xlsx:
    python chronos2_land_use_forecast_extended_methods_corrected.py
"""

from __future__ import annotations

import os
import warnings
from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd
from chronos import BaseChronosPipeline, Chronos2Pipeline
from openpyxl import load_workbook

warnings.filterwarnings("ignore")
os.environ.setdefault("CUDA_VISIBLE_DEVICES", "0")

# ---------------------------------------------------------------------
# User settings
# ---------------------------------------------------------------------
INPUT_FILE = Path("GHG-NDC-LTS-2026.xlsx")
SHEET_NAME = "Data"
OUTPUT_EXCEL = Path("chronos2_country_sector_forecasts_extended.xlsx")
OUTPUT_CSV = Path("chronos2_country_sector_forecasts_extended.csv")

# In this workbook, the real table header on the Data sheet is Excel row 12.
# pandas is zero-indexed, therefore header=11.
HEADER_ROW = 11

SECTORS_TO_FORECAST = ["LULUCF", "Agriculture"]
HISTORICAL_START_YEAR = 1990
HISTORICAL_END_YEAR = 2024
FORECAST_END_YEAR = 2060

QUANTILE_LEVELS = [0.1, 0.5, 0.9]
MIN_OBSERVATIONS_PER_SERIES = 8
DEVICE_MAP = "cpu"  # change to "cuda" if your machine has GPU support

# Excel sheet names must be <=31 characters.
COMBINED_SHEET = "Historical_and_all_forecasts"
CHRONOS_SHEET = "Chronos2_forecasts"
STATS_SHEET = "Statistical_forecasts"
HISTORY_SHEET = "Historical_data"
WIDE_SHEET = "Wide_value_for_plotting"


# ---------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------
def clean_column_name(col):
    """Normalize Excel headers while preserving year columns as integers."""
    if isinstance(col, (int, float)) and not pd.isna(col):
        if float(col).is_integer():
            return int(col)

    if isinstance(col, str):
        stripped = col.strip()
        try:
            as_float = float(stripped)
            if as_float.is_integer():
                return int(as_float)
        except ValueError:
            pass
        return " ".join(stripped.replace("\n", " ").split())

    return col


def require_columns(df: pd.DataFrame, required: Iterable[str]) -> None:
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing expected columns in sheet '{SHEET_NAME}': {missing}. "
            f"Check HEADER_ROW={HEADER_ROW}. Available columns include: {list(df.columns)[:25]}"
        )


def read_and_prepare_data(input_file: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Read the wide Excel table and return Chronos long-format data + metadata."""
    if not input_file.exists():
        raise FileNotFoundError(
            f"Could not find {input_file}. Put this script in the same folder as the workbook, "
            "or update INPUT_FILE."
        )

    wide = pd.read_excel(input_file, sheet_name=SHEET_NAME, header=HEADER_ROW)
    wide.columns = [clean_column_name(c) for c in wide.columns]

    required_cols = ["ISO3 code", "Country", "Sector", "Unit"]
    require_columns(wide, required_cols)

    year_cols = [
        c for c in wide.columns
        if isinstance(c, int) and HISTORICAL_START_YEAR <= c <= HISTORICAL_END_YEAR
    ]

    if not year_cols:
        raise ValueError(
            "No historical year columns were found. The Data tab is expected to have "
            "wide year columns such as 1990, 1991, ..., 2023."
        )

    wide = wide.dropna(subset=["ISO3 code", "Country", "Sector"]).copy()
    wide["Sector"] = wide["Sector"].astype(str).str.strip()
    wide = wide[wide["Sector"].isin(SECTORS_TO_FORECAST)].copy()

    if wide.empty:
        raise ValueError(f"No rows found for sectors: {SECTORS_TO_FORECAST}")

    long = wide[required_cols + year_cols].melt(
        id_vars=required_cols,
        value_vars=year_cols,
        var_name="year",
        value_name="target",
    )

    long["target"] = pd.to_numeric(long["target"], errors="coerce")
    long = long.dropna(subset=["target"]).copy()
    long["year"] = long["year"].astype(int)
    long["timestamp"] = pd.to_datetime(long["year"].astype(str) + "-01-01")
    long["item_id"] = (
        long["ISO3 code"].astype(str).str.strip()
        + "__"
        + long["Sector"].astype(str).str.strip()
    )

    counts = long.groupby("item_id")["target"].count()
    valid_ids = counts[counts >= MIN_OBSERVATIONS_PER_SERIES].index
    long = long[long["item_id"].isin(valid_ids)].copy()

    if long.empty:
        raise ValueError(
            "No time series remain after filtering for minimum observations. "
            "Try lowering MIN_OBSERVATIONS_PER_SERIES."
        )

    context_df = long[["item_id", "timestamp", "target"]].sort_values(
        ["item_id", "timestamp"]
    )

    metadata = long[["item_id", "ISO3 code", "Country", "Sector", "Unit"]].drop_duplicates()

    return context_df, metadata


def normalize_chronos_columns(pred_df: pd.DataFrame) -> pd.DataFrame:
    """Normalize Chronos quantile column names to string names: 0.1, 0.5, 0.9."""
    pred_df = pred_df.copy()

    rename_map = {}
    for col in pred_df.columns:
        s = str(col)
        if s in {"0.1", "0.5", "0.9"}:
            rename_map[col] = s
        elif s in {"q0.1", "q0.5", "q0.9"}:
            rename_map[col] = s.replace("q", "")
        elif s in {"p10", "p50", "p90"}:
            rename_map[col] = {"p10": "0.1", "p50": "0.5", "p90": "0.9"}[s]

    pred_df = pred_df.rename(columns=rename_map)

    if "0.5" not in pred_df.columns:
        raise ValueError(
            "Could not identify the Chronos median forecast column. "
            f"Returned columns: {list(pred_df.columns)}"
        )

    return pred_df


def add_year(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["timestamp"] = pd.to_datetime(df["timestamp"])
    df["year"] = df["timestamp"].dt.year
    return df


def linear_forecast(values: np.ndarray, horizon_index: int) -> float:
    """Ordinary least-squares linear trend, extrapolated by horizon_index."""
    x = np.arange(len(values), dtype=float)
    slope, intercept = np.polyfit(x, values.astype(float), 1)
    return float(intercept + slope * (len(values) + horizon_index))


def drift_forecast(values: np.ndarray, horizon_index: int) -> float:
    """Random-walk-with-drift forecast based on first and last historical value."""
    if len(values) < 2:
        return float(values[-1])
    average_annual_change = (values[-1] - values[0]) / (len(values) - 1)
    return float(values[-1] + average_annual_change * (horizon_index + 1))


def cagr_forecast(values: np.ndarray, horizon_index: int) -> float:
    """Compound annual growth forecast. Uses NaN when CAGR is not meaningful."""
    first_value = float(values[0])
    last_value = float(values[-1])

    # CAGR is not meaningful for zero, negative, or sign-changing series.
    # This matters for LULUCF, which often has negative emissions/sinks.
    if first_value <= 0 or last_value <= 0:
        return np.nan

    cagr = (last_value / first_value) ** (1 / (len(values) - 1)) - 1
    return float(last_value * ((1 + cagr) ** (horizon_index + 1)))


def create_statistical_forecasts(context_df: pd.DataFrame) -> pd.DataFrame:
    """Create simple forecasts for each item_id and future year."""
    future_years = list(range(HISTORICAL_END_YEAR + 1, FORECAST_END_YEAR + 1))
    rows = []

    for item_id, group in context_df.groupby("item_id"):
        group = group.sort_values("timestamp")
        values = group["target"].astype(float).to_numpy()

        if len(values) < MIN_OBSERVATIONS_PER_SERIES:
            continue

        last_value = float(values[-1])
        mean_last_5 = float(np.mean(values[-5:]))
        mean_last_10 = float(np.mean(values[-10:])) if len(values) >= 10 else float(np.mean(values))

        # A 10-year moving-average forecast is recursively updated: the 2024 forecast
        # uses 2014-2023, 2025 uses 2015-2023 + 2024 forecast, and so on.
        recursive_ma_values = list(values.astype(float))

        for h, year in enumerate(future_years):
            timestamp = pd.Timestamp(f"{year}-01-01")
            moving_average_10 = float(np.mean(recursive_ma_values[-10:]))
            recursive_ma_values.append(moving_average_10)

            method_values = {
                "Mean_last_5_years": mean_last_5,
                "Mean_last_10_years": mean_last_10,
                "Moving_average_10_years": moving_average_10,
                "Last_observation_carried_forward": last_value,
                "Linear_trend": linear_forecast(values, h),
                "Drift_trend": drift_forecast(values, h),
                "CAGR_trend_positive_only": cagr_forecast(values, h),
            }

            for method, value in method_values.items():
                rows.append({
                    "item_id": item_id,
                    "timestamp": timestamp,
                    "year": year,
                    "forecast_method": method,
                    "data_type": "forecast",
                    "observed_value": np.nan,
                    "forecast_p10": np.nan,
                    "forecast_median": value,
                    "forecast_p90": np.nan,
                    "value_for_plotting": value,
                })

    return pd.DataFrame(rows)


def create_output_tables(
    context_df: pd.DataFrame,
    raw_chronos_df: pd.DataFrame,
    metadata: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Create historical, Chronos, statistical, combined, and wide output tables."""
    # Historical rows
    historical_df = context_df.merge(metadata, on="item_id", how="left")
    historical_df = add_year(historical_df)
    historical_df["forecast_method"] = "Historical"
    historical_df["data_type"] = "historical"
    historical_df = historical_df.rename(columns={"target": "observed_value"})
    historical_df["forecast_p10"] = np.nan
    historical_df["forecast_median"] = np.nan
    historical_df["forecast_p90"] = np.nan
    historical_df["value_for_plotting"] = historical_df["observed_value"]

    # Chronos rows
    chronos_df = normalize_chronos_columns(raw_chronos_df)
    chronos_df = chronos_df.merge(metadata, on="item_id", how="left")
    chronos_df = add_year(chronos_df)
    chronos_df["forecast_method"] = "Chronos2"
    chronos_df["data_type"] = "forecast"
    chronos_df["observed_value"] = np.nan
    chronos_df = chronos_df.rename(
        columns={"0.1": "forecast_p10", "0.5": "forecast_median", "0.9": "forecast_p90"}
    )
    chronos_df["value_for_plotting"] = chronos_df["forecast_median"]

    # Statistical rows
    stats_df = create_statistical_forecasts(context_df)
    stats_df = stats_df.merge(metadata, on="item_id", how="left")

    preferred_cols = [
        "ISO3 code", "Country", "Sector", "Unit", "item_id", "timestamp", "year",
        "data_type", "forecast_method", "observed_value", "forecast_p10",
        "forecast_median", "forecast_p90", "value_for_plotting",
    ]

    def select_cols(df: pd.DataFrame) -> pd.DataFrame:
        other = [c for c in df.columns if c not in preferred_cols]
        return df[[c for c in preferred_cols if c in df.columns] + other]

    historical_df = select_cols(historical_df)
    chronos_df = select_cols(chronos_df)
    stats_df = select_cols(stats_df)

    combined_df = pd.concat([historical_df, chronos_df, stats_df], ignore_index=True, sort=False)
    combined_df = combined_df.sort_values(
        ["Country", "Sector", "forecast_method", "year"], na_position="last"
    ).reset_index(drop=True)
    combined_df = select_cols(combined_df)

    wide_df = combined_df.pivot_table(
        index=["ISO3 code", "Country", "Sector", "Unit", "data_type", "forecast_method"],
        columns="year",
        values="value_for_plotting",
        aggfunc="first",
    ).reset_index()

    return historical_df, chronos_df, stats_df, combined_df, wide_df


def verify_output(output_excel: Path) -> None:
    """Verify that the workbook contains the requested sheets and main forecast methods."""
    wb = load_workbook(output_excel, read_only=True, data_only=True)
    required_sheets = {COMBINED_SHEET, CHRONOS_SHEET, STATS_SHEET, HISTORY_SHEET, WIDE_SHEET}
    missing_sheets = required_sheets - set(wb.sheetnames)
    if missing_sheets:
        raise RuntimeError(f"Output workbook is missing sheets: {missing_sheets}")

    ws = wb[COMBINED_SHEET]
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    method_col = headers.index("forecast_method") + 1
    data_type_col = headers.index("data_type") + 1

    methods = set()
    data_types = set()
    for row in ws.iter_rows(min_row=2, max_row=min(ws.max_row, 10000), values_only=True):
        methods.add(row[method_col - 1])
        data_types.add(row[data_type_col - 1])

    expected_methods = {
        "Historical", "Chronos2", "Mean_last_5_years", "Mean_last_10_years",
        "Moving_average_10_years", "Last_observation_carried_forward",
        "Linear_trend", "Drift_trend", "CAGR_trend_positive_only",
    }
    missing_methods = expected_methods - methods
    if missing_methods:
        raise RuntimeError(f"Combined sheet is missing forecast methods: {missing_methods}")

    if {"historical", "forecast"} - data_types:
        raise RuntimeError("Combined sheet does not contain both historical and forecast rows.")

    print(f"Verified workbook sheets: {wb.sheetnames}")
    print(f"Verified combined sheet contains {len(methods)} methods and both historical/forecast rows.")


# ---------------------------------------------------------------------
# Main workflow
# ---------------------------------------------------------------------
def main() -> None:
    prediction_length = FORECAST_END_YEAR - HISTORICAL_END_YEAR
    if prediction_length <= 0:
        raise ValueError("FORECAST_END_YEAR must be later than HISTORICAL_END_YEAR.")

    context_df, metadata = read_and_prepare_data(INPUT_FILE)

    print(f"Prepared {context_df['item_id'].nunique()} country-sector time series.")
    print(f"Historical years: {HISTORICAL_START_YEAR}-{HISTORICAL_END_YEAR}")
    print(f"Forecast years: {HISTORICAL_END_YEAR + 1}-{FORECAST_END_YEAR}")

    print("Loading Chronos-2 model...")
    pipeline: Chronos2Pipeline = BaseChronosPipeline.from_pretrained(
        "amazon/chronos-2",
        device_map=DEVICE_MAP,
    )

    print("Running Chronos-2 forecasts...")
    raw_chronos_df = pipeline.predict_df(
        context_df,
        prediction_length=prediction_length,
        quantile_levels=QUANTILE_LEVELS,
    )

    print("Creating statistical benchmark forecasts...")
    historical_df, chronos_df, stats_df, combined_df, wide_df = create_output_tables(
        context_df=context_df,
        raw_chronos_df=raw_chronos_df,
        metadata=metadata,
    )

    print("Exporting workbook...")
    combined_df.to_csv(OUTPUT_CSV, index=False)

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        combined_df.to_excel(writer, sheet_name=COMBINED_SHEET, index=False)
        chronos_df.to_excel(writer, sheet_name=CHRONOS_SHEET, index=False)
        stats_df.to_excel(writer, sheet_name=STATS_SHEET, index=False)
        historical_df.to_excel(writer, sheet_name=HISTORY_SHEET, index=False)
        wide_df.to_excel(writer, sheet_name=WIDE_SHEET, index=False)

    verify_output(OUTPUT_EXCEL)

    print("Done.")
    print(f"Saved Excel workbook: {OUTPUT_EXCEL.resolve()}")
    print(f"Saved combined CSV: {OUTPUT_CSV.resolve()}")
    print(f"Main tab: {COMBINED_SHEET}")


if __name__ == "__main__":
    main()
