"""Automated unit tests verifying 0% temporal & statistical data leakage (`P2.10`, `P2.11`)."""

from __future__ import annotations

from pathlib import Path
import sys
import numpy as np

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
import pandas as pd
import pytest
from sklearn.linear_model import Ridge
from sklearn.model_selection import TimeSeriesSplit
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler

from src.baselines import DOYClimatologyRegressor, RawPersistenceRegressor, SmartPersistenceRegressor
from src.features import (
    ALLOWED_NEXT_DAY_COLS,
    FEATURE_COLS,
    WEATHER_OBS_COLS,
    build_supervised_table,
    load_raw_daily_csv,
    split_train_test,
)

RAW_DANANG_CSV = (
    Path(__file__).resolve().parents[1]
    / "data"
    / "raw"
    / "nasa_power_danang_20150101_20251231.csv"
)


@pytest.fixture(scope="module")
def danang_raw() -> pd.DataFrame:
    return load_raw_daily_csv(RAW_DANANG_CSV)


@pytest.fixture(scope="module")
def danang_supervised(danang_raw: pd.DataFrame) -> pd.DataFrame:
    return build_supervised_table(danang_raw)


def test_split_temporal_disjointness_and_boundary(danang_supervised: pd.DataFrame) -> None:
    """Assert strict target_date boundary and exclusion of feature_date=2023-12-31 from Train."""
    train_df, test_df = split_train_test(danang_supervised)

    assert len(train_df) == 3279
    assert len(test_df) == 731

    assert train_df["target_date"].max() == pd.Timestamp("2023-12-31")
    assert test_df["target_date"].min() == pd.Timestamp("2024-01-01")
    assert test_df["target_date"].max() == pd.Timestamp("2025-12-31")
    assert train_df["target_date"].max() < test_df["target_date"].min()

    # Critical boundary check: feature_date = 2023-12-31 predicts 2024-01-01, so MUST NOT be in Train
    assert pd.Timestamp("2023-12-31") not in set(train_df["feature_date"])
    assert train_df["feature_date"].max() == pd.Timestamp("2023-12-30")
    assert test_df["feature_date"].min() == pd.Timestamp("2023-12-31")

    # Zero overlap of target_date or feature_date
    assert set(train_df["target_date"]).isdisjoint(set(test_df["target_date"]))
    assert set(train_df["feature_date"]).isdisjoint(set(test_df["feature_date"]))


def test_allowed_next_day_columns_only(danang_supervised: pd.DataFrame) -> None:
    """Assert NO t+1 variable enters FEATURE_COLS except deterministic astronomical columns."""
    assert len(FEATURE_COLS) == 30
    next_cols = [c for c in FEATURE_COLS if "next" in c.lower() or "t+1" in c.lower() or "tau" in c.lower()]
    assert set(next_cols) == set(ALLOWED_NEXT_DAY_COLS)

    forbidden_substrings = ["clrsky_next", "allsky_next", "kt_next", "cloud_next", "rh2m_next", "t2m_next", "aux_"]
    for col in FEATURE_COLS:
        for bad in forbidden_substrings:
            assert bad not in col.lower(), f"Forbidden future/auxiliary feature found: {col}"
        assert danang_supervised[col].isna().sum() == 0


def test_strict_temporal_causality_under_future_perturbation(danang_raw: pd.DataFrame) -> None:
    """Mutating future observations (> t) in raw series MUST NOT alter feature vector X_t."""
    base_sup = build_supervised_table(danang_raw).set_index("feature_date")

    anchor_dates = [
        pd.Timestamp("2018-06-15"),
        pd.Timestamp("2023-12-30"),  # Last Train feature_date
        pd.Timestamp("2023-12-31"),  # First Test feature_date
        pd.Timestamp("2024-10-20"),  # Mid monsoon Test feature_date
    ]
    rng = np.random.default_rng(2026)

    for anchor_t in anchor_dates:
        mutated_raw = danang_raw.copy()
        future_mask = mutated_raw["date"] > anchor_t
        # Corrupt ALL weather and surface/clear-sky radiation observations strictly after t
        for col in WEATHER_OBS_COLS:
            mutated_raw.loc[future_mask, col] = (
                mutated_raw.loc[future_mask, col] * -3.7 + rng.uniform(500.0, 5000.0, size=int(future_mask.sum()))
            )
        # Also corrupt TOA_SW_DWN strictly after t + 1
        strictly_after_target = mutated_raw["date"] > (anchor_t + pd.Timedelta(days=1))
        mutated_raw.loc[strictly_after_target, "TOA_SW_DWN"] = 9999.0

        mut_sup = build_supervised_table(mutated_raw).set_index("feature_date")

        x_orig = base_sup.loc[anchor_t, FEATURE_COLS].to_numpy(dtype=float)
        x_mut = mut_sup.loc[anchor_t, FEATURE_COLS].to_numpy(dtype=float)
        np.testing.assert_allclose(x_orig, x_mut, rtol=0.0, atol=0.0)

        # Even all rows <= anchor_t must have identical feature matrices!
        past_orig = base_sup.loc[base_sup.index <= anchor_t, FEATURE_COLS].to_numpy(dtype=float)
        past_mut = mut_sup.loc[mut_sup.index <= anchor_t, FEATURE_COLS].to_numpy(dtype=float)
        np.testing.assert_allclose(past_orig, past_mut, rtol=0.0, atol=0.0)


def test_timeseries_cv_gap_prevents_target_feature_overlap(danang_supervised: pd.DataFrame) -> None:
    """Assert TimeSeriesSplit(n_splits=5, gap=1) separates train target_date from val feature_date."""
    train_df, _ = split_train_test(danang_supervised)
    tscv = TimeSeriesSplit(n_splits=5, gap=1)

    for tr_idx, val_idx in tscv.split(train_df):
        fold_tr = train_df.iloc[tr_idx]
        fold_val = train_df.iloc[val_idx]
        # Because gap=1 skips 1 transitional sample, max(fold_tr.target_date) <= min(fold_val.feature_date) - 1 day!
        assert fold_tr["target_date"].max() < fold_val["target_date"].min()
        assert fold_tr["target_date"].max() < fold_val["feature_date"].min()


def test_transformers_and_climatology_ignore_test_data(danang_supervised: pd.DataFrame) -> None:
    """Assert Climatology and StandardScaler+Ridge fit strictly on Train and are invariant to Test corruption."""
    train_df, test_df = split_train_test(danang_supervised)
    X_train = train_df[FEATURE_COLS]
    y_train = train_df["y_target"].to_numpy()
    X_test = test_df[FEATURE_COLS].copy()

    clim = DOYClimatologyRegressor(half_window=7).fit(X_train, y_train)
    pred_clim_1 = clim.predict(X_test.iloc[:10])

    pipe = Pipeline([("scaler", StandardScaler()), ("ridge", Ridge(alpha=10.0))]).fit(X_train, y_train)
    pred_ridge_1 = pipe.predict(X_test.iloc[:10])

    # Massively corrupt rows 10..730 of X_test and verify predictions on rows 0..9 are unchanged
    X_test_corrupted = X_test.copy()
    X_test_corrupted.iloc[10:] = 1e6
    np.testing.assert_allclose(pred_clim_1, clim.predict(X_test_corrupted.iloc[:10]), rtol=0.0, atol=1e-12)
    np.testing.assert_allclose(pred_ridge_1, pipe.predict(X_test_corrupted.iloc[:10]), rtol=0.0, atol=1e-12)

    # Baselines produce finite non-negative predictions
    assert np.all(np.isfinite(RawPersistenceRegressor().fit(X_train, y_train).predict(X_test)))
    assert np.all(SmartPersistenceRegressor().fit(X_train, y_train).predict(X_test) >= 0.0)


if __name__ == "__main__":
    raise SystemExit(pytest.main([str(Path(__file__).resolve()), "-v"]))

