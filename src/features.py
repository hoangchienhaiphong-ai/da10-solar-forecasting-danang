"""Leakage-free causal feature engineering and temporal dataset splitting for DA10.

Strictly enforces pre-registered rules in `prereg/PreRegistration_DA10.md`:
- Row indexed by `(feature_date = t, target_date = t + 1)`
- Observational features use ONLY data at dates `<= t` (lags up to `t - 7`)
- Target date `t + 1` contributes ONLY deterministic astronomical variables:
  `TOA_SW_DWN_next`, `sin_DOY_next`, `cos_DOY_next`
- Train/Val split: `target_date <= 2023-12-31` (`feature_date <= 2023-12-30`)
- Test split: `target_date in [2024-01-01, 2025-12-31]` (`731` target days)
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import pandas as pd

ALLOWED_NEXT_DAY_COLS: tuple[str, ...] = (
    "TOA_SW_DWN_next",
    "sin_DOY_next",
    "cos_DOY_next",
)

FEATURE_GROUPS: dict[str, list[str]] = {
    "Cụm Thiên văn (t+1)": [
        "TOA_SW_DWN_next",
        "sin_DOY_next",
        "cos_DOY_next",
    ],
    "Cụm Lịch sử Bức xạ (<=t)": [
        "ALLSKY_t",
        "ALLSKY_lag1",
        "ALLSKY_lag2",
        "ALLSKY_lag3",
        "ALLSKY_lag7",
        "ALLSKY_roll3_mean",
        "ALLSKY_roll7_mean",
        "ALLSKY_roll7_std",
        "KT_t",
        "KT_lag1",
        "KT_roll3_mean",
        "CLR_RATIO_t",
    ],
    "Cụm Mây - Ẩm - Mưa (<=t)": [
        "CLOUD_AMT_t",
        "CLOUD_AMT_lag1",
        "CLOUD_AMT_roll3_mean",
        "CLOUD_AMT_diff1",
        "RH2M_t",
        "RH2M_diff1",
        "PRECTOTCORR_log_t",
        "PRECTOTCORR_roll3_sum",
    ],
    "Cụm Nhiệt - Áp - Gió (<=t)": [
        "T2M_t",
        "DTR_t",
        "DTR_lag1",
        "PS_t",
        "PS_diff1",
        "WS10M_t",
        "WS10M_roll3_mean",
    ],
}

FEATURE_COLS: list[str] = [col for cols in FEATURE_GROUPS.values() for col in cols]
assert len(FEATURE_COLS) == 30, f"Expected 30 pre-registered features, got {len(FEATURE_COLS)}"

WEATHER_OBS_COLS: list[str] = [
    "ALLSKY_SFC_SW_DWN",
    "CLRSKY_SFC_SW_DWN",
    "T2M",
    "T2M_MAX",
    "T2M_MIN",
    "RH2M",
    "PS",
    "WS10M",
    "PRECTOTCORR",
    "CLOUD_AMT",
]

TRAIN_END_TARGET_DATE = pd.Timestamp("2023-12-31")
TEST_START_TARGET_DATE = pd.Timestamp("2024-01-01")
TEST_END_TARGET_DATE = pd.Timestamp("2025-12-31")


def load_raw_daily_csv(csv_path: Path, fill_value: float = -999.0) -> pd.DataFrame:
    """Load raw NASA POWER daily CSV, enforce chronological sorting and replace fill_value with NaN."""
    df = pd.read_csv(csv_path)
    df["date"] = pd.to_datetime(df["date"])
    df = df.sort_values("date").drop_duplicates(subset=["date"]).reset_index(drop=True)
    # Check continuous daily calendar without hidden date gaps
    expected_days = (df["date"].iloc[-1] - df["date"].iloc[0]).days + 1
    if len(df) != expected_days:
        raise ValueError(f"Non-contiguous daily series: expected {expected_days} days, got {len(df)}")
    num_cols = [c for c in df.columns if c not in ("date", "date_str")]
    df[num_cols] = df[num_cols].replace(fill_value, np.nan)
    return df


def build_supervised_table(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Construct causal day-ahead supervised dataframe from raw daily NASA POWER table.

    Every row represents forecasting `y_target = ALLSKY_SFC_SW_DWN` at `target_date = t + 1`
    using observational features up to `feature_date = t` and astronomical geometry at `t + 1`.
    """
    df = raw_df.sort_values("date").reset_index(drop=True).copy()

    out = pd.DataFrame()
    out["feature_date"] = df["date"]
    out["target_date"] = df["date"] + pd.Timedelta(days=1)

    # Verify next row corresponds to exact t + 1 date before taking target & TOA_next
    next_row_date = df["date"].shift(-1)
    valid_next_mask = next_row_date == out["target_date"]

    # Target variable at tau = t + 1
    out["y_target"] = df["ALLSKY_SFC_SW_DWN"].shift(-1)

    # --- Group 1: Deterministic Astronomical Geometry at tau = t + 1 ---
    doy_next = out["target_date"].dt.dayofyear.astype(float)
    out["TOA_SW_DWN_next"] = df["TOA_SW_DWN"].shift(-1)
    out["sin_DOY_next"] = np.sin(2.0 * np.pi * doy_next / 365.25)
    out["cos_DOY_next"] = np.cos(2.0 * np.pi * doy_next / 365.25)

    # --- Group 2: Radiative State & History at <= t ---
    allsky = df["ALLSKY_SFC_SW_DWN"]
    toa = df["TOA_SW_DWN"]
    clrsky = df["CLRSKY_SFC_SW_DWN"]
    kt = allsky / toa.clip(lower=1e-6)
    clr_ratio = (allsky / clrsky.clip(lower=1e-6)).clip(0.0, 1.5)

    out["ALLSKY_t"] = allsky
    out["ALLSKY_lag1"] = allsky.shift(1)
    out["ALLSKY_lag2"] = allsky.shift(2)
    out["ALLSKY_lag3"] = allsky.shift(3)
    out["ALLSKY_lag7"] = allsky.shift(7)
    out["ALLSKY_roll3_mean"] = allsky.rolling(window=3, min_periods=3).mean()
    out["ALLSKY_roll7_mean"] = allsky.rolling(window=7, min_periods=7).mean()
    out["ALLSKY_roll7_std"] = allsky.rolling(window=7, min_periods=7).std(ddof=1)
    out["KT_t"] = kt
    out["KT_lag1"] = kt.shift(1)
    out["KT_roll3_mean"] = kt.rolling(window=3, min_periods=3).mean()
    out["CLR_RATIO_t"] = clr_ratio

    # --- Group 3: Cloud, Moisture & Precipitation Dynamics at <= t ---
    cloud = df["CLOUD_AMT"]
    rh = df["RH2M"]
    prec = df["PRECTOTCORR"].clip(lower=0.0)

    out["CLOUD_AMT_t"] = cloud
    out["CLOUD_AMT_lag1"] = cloud.shift(1)
    out["CLOUD_AMT_roll3_mean"] = cloud.rolling(window=3, min_periods=3).mean()
    out["CLOUD_AMT_diff1"] = cloud - cloud.shift(1)
    out["RH2M_t"] = rh
    out["RH2M_diff1"] = rh - rh.shift(1)
    out["PRECTOTCORR_log_t"] = np.log1p(prec)
    out["PRECTOTCORR_roll3_sum"] = prec.rolling(window=3, min_periods=3).sum()

    # --- Group 4: Thermal, Pressure & Wind Dynamics at <= t ---
    t2m = df["T2M"]
    dtr = df["T2M_MAX"] - df["T2M_MIN"]
    ps = df["PS"]
    ws = df["WS10M"]

    out["T2M_t"] = t2m
    out["DTR_t"] = dtr
    out["DTR_lag1"] = dtr.shift(1)
    out["PS_t"] = ps
    out["PS_diff1"] = ps - ps.shift(1)
    out["WS10M_t"] = ws
    out["WS10M_roll3_mean"] = ws.rolling(window=3, min_periods=3).mean()

    # Auxiliary metadata columns for seasonal / extreme regime evaluation (NOT in FEATURE_COLS)
    out["target_month"] = out["target_date"].dt.month
    out["target_doy"] = out["target_date"].dt.dayofyear
    out["is_wet_season"] = out["target_month"].isin([9, 10, 11, 12])
    # Auxiliary target-day cloud/rain strictly for post-hoc stress-test stratification (NEVER in FEATURE_COLS)
    out["aux_target_cloud_amt"] = df["CLOUD_AMT"].shift(-1)
    out["aux_target_prectotcorr"] = df["PRECTOTCORR"].shift(-1)

    # Keep only rows with valid t+1 target and complete 7-day backward warmup
    required_cols = ["y_target"] + FEATURE_COLS
    out = out.loc[valid_next_mask].dropna(subset=required_cols).reset_index(drop=True)
    return out


def split_train_test(supervised_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Split supervised dataframe strictly by `target_date`.

    - Train: `target_date <= 2023-12-31` (automatically excludes `feature_date == 2023-12-31`)
    - Test:  `2024-01-01 <= target_date <= 2025-12-31` (`731` target days)
    """
    train_df = (
        supervised_df.loc[supervised_df["target_date"] <= TRAIN_END_TARGET_DATE]
        .copy()
        .reset_index(drop=True)
    )
    test_df = (
        supervised_df.loc[
            (supervised_df["target_date"] >= TEST_START_TARGET_DATE)
            & (supervised_df["target_date"] <= TEST_END_TARGET_DATE)
        ]
        .copy()
        .reset_index(drop=True)
    )
    return train_df, test_df
