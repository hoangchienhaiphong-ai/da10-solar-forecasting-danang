"""Distribution-free Split Conformal Prediction (90% PI) overall and by monsoon season."""

from __future__ import annotations

from typing import Any, Callable
import numpy as np
import pandas as pd

from src.features import FEATURE_COLS


def evaluate_split_conformal(
    train_df: pd.DataFrame,
    test_df: pd.DataFrame,
    model_builder: Callable[[int], Any],
    seeds: list[int],
    alpha: float = 0.10,
    cal_start_target_date: str = "2023-01-01",
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Fit 5-seed ensemble on 2015-2022, calibrate on 2023, and evaluate 90% PI on 2024-2025 Test.

    Strictly preserves temporal ordering:
    - Proper Train: target_date < 2023-01-01 (2015-01-09 .. 2022-12-31)
    - Calibration:  2023-01-01 <= target_date <= 2023-12-31 (365 days)
    - Test:         2024-01-01 <= target_date <= 2025-12-31 (731 days)
    """
    cal_start = pd.Timestamp(cal_start_target_date)
    tr_sub = train_df.loc[train_df["target_date"] < cal_start].reset_index(drop=True)
    cal_sub = train_df.loc[train_df["target_date"] >= cal_start].reset_index(drop=True)

    assert tr_sub["target_date"].max() < cal_sub["target_date"].min()
    assert cal_sub["target_date"].max() < test_df["target_date"].min()

    X_tr, y_tr = tr_sub[FEATURE_COLS], tr_sub["y_target"].to_numpy(dtype=float)
    X_cal, y_cal = cal_sub[FEATURE_COLS], cal_sub["y_target"].to_numpy(dtype=float)
    X_te, y_te = test_df[FEATURE_COLS], test_df["y_target"].to_numpy(dtype=float)

    cal_preds = []
    te_preds = []
    for s in seeds:
        est = model_builder(s)
        est.fit(X_tr, y_tr)
        cal_preds.append(est.predict(X_cal))
        te_preds.append(est.predict(X_te))

    y_hat_cal = np.mean(np.vstack(cal_preds), axis=0)
    y_hat_te = np.mean(np.vstack(te_preds), axis=0)

    # Nonconformity scores on calibration set: absolute residual
    scores = np.abs(y_cal - y_hat_cal)
    n_cal = len(scores)
    q_level = min(1.0, np.ceil((n_cal + 1) * (1.0 - alpha)) / n_cal)
    q_hat = float(np.quantile(scores, q_level, method="higher"))

    lower = np.clip(y_hat_te - q_hat, 0.0, None)
    upper = y_hat_te + q_hat
    covered = (y_te >= lower) & (y_te <= upper)
    widths = upper - lower

    pred_df = pd.DataFrame(
        {
            "target_date": test_df["target_date"].to_numpy(),
            "is_wet_season": test_df["is_wet_season"].to_numpy(),
            "y_true": y_te,
            "y_pred_conformal_center": y_hat_te,
            "pi90_lower": lower,
            "pi90_upper": upper,
            "pi90_width": widths,
            "covered_90": covered,
        }
    )

    y_range = float(np.max(y_te) - np.min(y_te))
    regimes = [
        ("Toàn tập Test (2024–2025)", np.ones(len(test_df), dtype=bool)),
        ("Mùa khô (Tháng 1–8)", ~test_df["is_wet_season"].to_numpy(dtype=bool)),
        ("Mùa mưa bão (Tháng 9–12)", test_df["is_wet_season"].to_numpy(dtype=bool)),
    ]
    summary_rows = []
    for regime_name, mask in regimes:
        cov_pct = float(np.mean(covered[mask]) * 100.0)
        mpiw = float(np.mean(widths[mask]))
        nmpiw_pct = float(mpiw / y_range * 100.0) if y_range > 0 else np.nan
        summary_rows.append(
            {
                "Regime": regime_name,
                "N_days": int(mask.sum()),
                "Nominal_Coverage_pct": (1.0 - alpha) * 100.0,
                "Empirical_Coverage_pct": cov_pct,
                "Coverage_Gap_pct": cov_pct - (1.0 - alpha) * 100.0,
                "MPIW_kWh_m2_day": mpiw,
                "PINAW_pct_of_range": nmpiw_pct,
                "Cal_Quantile_q90": q_hat,
                "N_cal": n_cal,
            }
        )

    return pd.DataFrame(summary_rows), pred_df
