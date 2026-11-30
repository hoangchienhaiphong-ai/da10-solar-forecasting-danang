"""End-to-end reproducible experimental benchmark & analysis pipeline for DA10.

Strictly executes the pre-registered protocol (`prereg/PreRegistration_DA10.md`):
1. Descriptive statistics & Train/Test temporal verification
2. Fair 5-fold TimeSeriesSplit(n_splits=5, gap=1) hyperparameter search (`n_iter=20`)
   with full run logging (including invalid/failed boundary checks) -> `benchmark_all_runs.csv`
3. Residual ACF block-length selection -> `acf_diagnostics.json`
4. 5-seed refitting (`[42, 123, 456, 789, 2026]`) & computational cost profiling
5. SINGLE Test evaluation (`2024-01-01 .. 2025-12-31`, `N = 731`) with 95% Block Bootstrap CIs
6. Diebold-Mariano HAC-HLN + Wilcoxon + Holm-Bonferroni family-wise adjustment
7. Split Conformal Prediction (90% PI) overall & by monsoon season
8. Exact TreeSHAP attribution, 5-seed/cross-model stability & correlated group aggregation
9. Stress tests: Extreme 5% Rain/Cloud days & Zero-shot Spatial Transfer to Hue (`N = 723`)
10. Publication-grade 300 DPI figures (`results/figures/fig01..fig08`)
"""

from __future__ import annotations

import io
import json
import platform
import sys
import time
from pathlib import Path
from typing import Any

import joblib
import numpy as np
import pandas as pd
import psutil
from sklearn.base import clone
from sklearn.ensemble import RandomForestRegressor
from sklearn.linear_model import Ridge
from sklearn.model_selection import ParameterSampler, TimeSeriesSplit
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler
from xgboost import XGBRegressor

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.baselines import DOYClimatologyRegressor, RawPersistenceRegressor, SmartPersistenceRegressor
from src.conformal import evaluate_split_conformal
from src.features import (
    FEATURE_COLS,
    build_supervised_table,
    load_raw_daily_csv,
    split_train_test,
)
from src.plotting import (
    plot_fig01_climatology_and_split,
    plot_fig02_model_benchmark_ci,
    plot_fig03_acf_block_selection,
    plot_fig04_conformal_90pi_monsoon,
    plot_fig05_shap_beeswarm,
    plot_fig06_shap_dependence_physics,
    plot_fig07_shap_stability_and_groups,
    plot_fig08_stress_extreme_and_hue,
)
from src.shap_analysis import run_shap_stability_and_physics
from src.stats_tests import (
    apply_holm_adjustment,
    compute_metrics,
    dm_hac_hln_test,
    moving_block_bootstrap_ci,
    seasonal_difference_bootstrap,
    select_block_length_from_acf,
)

SEEDS: list[int] = [42, 123, 456, 789, 2026]
N_ITER_TUNING: int = 20
TUNING_SEED: int = 42


def get_system_hardware_info() -> dict[str, Any]:
    mem = psutil.virtual_memory()
    return {
        "os": f"{platform.system()} {platform.release()}",
        "python_version": platform.python_version(),
        "processor": platform.processor(),
        "physical_cores": psutil.cpu_count(logical=False),
        "logical_cores": psutil.cpu_count(logical=True),
        "ram_total_gb": round(mem.total / (1024**3), 2),
    }


def evaluate_cv_candidate(
    estimator: Any,
    X_train: pd.DataFrame,
    y_train: np.ndarray,
    tscv: TimeSeriesSplit,
) -> tuple[float, float, float, np.ndarray, np.ndarray]:
    """Run 5-fold TimeSeriesSplit CV, returning mean/std RMSE, mean MAE, and concatenated OOF predictions."""
    fold_rmses = []
    fold_maes = []
    oof_true = []
    oof_pred = []
    for tr_idx, val_idx in tscv.split(X_train):
        est = clone(estimator)
        est.fit(X_train.iloc[tr_idx], y_train[tr_idx])
        pred = est.predict(X_train.iloc[val_idx])
        err = pred - y_train[val_idx]
        fold_rmses.append(float(np.sqrt(np.mean(err**2))))
        fold_maes.append(float(np.mean(np.abs(err))))
        oof_true.append(y_train[val_idx])
        oof_pred.append(pred)
    return (
        float(np.mean(fold_rmses)),
        float(np.std(fold_rmses, ddof=1)),
        float(np.mean(fold_maes)),
        np.concatenate(oof_true),
        np.concatenate(oof_pred),
    )


def serialized_size_kb(model: Any) -> float:
    buf = io.BytesIO()
    joblib.dump(model, buf)
    return float(len(buf.getvalue()) / 1024.0)


def compute_descriptive_table(raw_df: pd.DataFrame) -> pd.DataFrame:
    raw_vars = [
        ("ALLSKY_SFC_SW_DWN", "kWh/m²/ngày", "CERES SYN1deg"),
        ("CLRSKY_SFC_SW_DWN", "kWh/m²/ngày", "CERES SYN1deg"),
        ("TOA_SW_DWN", "kWh/m²/ngày", "CERES SYN1deg"),
        ("CLOUD_AMT", "%", "CERES SYN1deg"),
        ("T2M", "°C", "MERRA-2"),
        ("T2M_MAX", "°C", "MERRA-2"),
        ("T2M_MIN", "°C", "MERRA-2"),
        ("RH2M", "%", "MERRA-2"),
        ("PS", "kPa", "MERRA-2"),
        ("WS10M", "m/s", "MERRA-2"),
        ("PRECTOTCORR", "mm/ngày", "MERRA-2"),
    ]
    rows = []
    for col, unit, src in raw_vars:
        s = raw_df[col]
        rows.append(
            {
                "Variable": col,
                "Unit": unit,
                "Source": src,
                "N_days": int(s.notna().sum()),
                "Missing": int(s.isna().sum()),
                "Mean": float(s.mean()),
                "SD": float(s.std(ddof=1)),
                "Median": float(s.median()),
                "IQR": float(s.quantile(0.75) - s.quantile(0.25)),
                "Min": float(s.min()),
                "Max": float(s.max()),
                "Skewness": float(s.skew()),
            }
        )
    return pd.DataFrame(rows)


def run_full_pipeline(project_root: Path = PROJECT_ROOT) -> dict[str, Any]:
    raw_dir = project_root / "data" / "raw"
    proc_dir = project_root / "data" / "processed"
    res_dir = project_root / "results"
    fig_dir = res_dir / "figures"
    proc_dir.mkdir(parents=True, exist_ok=True)
    res_dir.mkdir(parents=True, exist_ok=True)
    fig_dir.mkdir(parents=True, exist_ok=True)

    hw_info = get_system_hardware_info()
    print(f"=== System Profile: {hw_info} ===")

    # 1. Load & prepare Da Nang and Hue supervised tables
    danang_raw = load_raw_daily_csv(raw_dir / "nasa_power_danang_20150101_20251231.csv")
    hue_raw = load_raw_daily_csv(raw_dir / "nasa_power_hue_20240101_20251231.csv")

    desc_df = compute_descriptive_table(danang_raw)
    desc_df.to_csv(res_dir / "descriptive_stats.csv", index=False)

    danang_sup = build_supervised_table(danang_raw)
    train_df, test_df = split_train_test(danang_sup)
    hue_sup = build_supervised_table(hue_raw)

    train_df.to_csv(proc_dir / "danang_train_2015_2023.csv", index=False)
    test_df.to_csv(proc_dir / "danang_test_2024_2025.csv", index=False)
    hue_sup.to_csv(proc_dir / "hue_zeroshot_2024_2025.csv", index=False)

    X_train = train_df[FEATURE_COLS]
    y_train = train_df["y_target"].to_numpy(dtype=float)
    X_test = test_df[FEATURE_COLS]
    y_test = test_df["y_target"].to_numpy(dtype=float)

    print(f"Train rows: {len(train_df)} ({train_df['target_date'].min().date()} -> {train_df['target_date'].max().date()})")
    print(f"Test rows:  {len(test_df)} ({test_df['target_date'].min().date()} -> {test_df['target_date'].max().date()})")
    print(f"Hue rows:   {len(hue_sup)} ({hue_sup['target_date'].min().date()} -> {hue_sup['target_date'].max().date()})")

    # 2. Fair 5-fold TimeSeriesSplit(n_splits=5, gap=1) hyperparameter search (n_iter = 20)
    tscv = TimeSeriesSplit(n_splits=5, gap=1)
    benchmark_logs: list[dict[str, Any]] = []
    run_counter = 0

    def log_run(
        stage: str,
        model_name: str,
        params_dict: dict[str, Any],
        seed_val: int | str,
        cv_rmse_m: float | None,
        cv_rmse_s: float | None,
        cv_mae_m: float | None,
        elapsed: float,
        status: str,
        error_msg: str = "",
    ) -> None:
        nonlocal run_counter
        run_counter += 1
        benchmark_logs.append(
            {
                "run_id": run_counter,
                "stage": stage,
                "model": model_name,
                "params_json": json.dumps(params_dict, sort_keys=True),
                "seed": seed_val,
                "cv_rmse_mean": cv_rmse_m,
                "cv_rmse_std": cv_rmse_s,
                "cv_mae_mean": cv_mae_m,
                "elapsed_sec": round(elapsed, 4),
                "status": status,
                "error": error_msg,
            }
        )

    # 2a. Log failed boundary-validation checks explicitly (verifying error logging pipeline per P3.16 / Mục 8.3)
    invalid_Boundary_Cases = [
        ("Ridge", {"alpha": -1.0}, lambda: Pipeline([("scaler", StandardScaler()), ("model", Ridge(alpha=-1.0))])),
        ("RandomForest", {"max_depth": 0, "n_estimators": 200}, lambda: RandomForestRegressor(max_depth=0, n_estimators=200, random_state=42)),
        ("XGBoost", {"learning_rate": -0.05, "n_estimators": 200}, lambda: XGBRegressor(learning_rate=-0.05, n_estimators=200, random_state=42)),
    ]
    for m_name, bad_params, factory in invalid_Boundary_Cases:
        t0 = time.perf_counter()
        try:
            evaluate_cv_candidate(factory(), X_train, y_train, tscv)
            log_run("cv_boundary_validation", m_name, bad_params, TUNING_SEED, None, None, None, time.perf_counter() - t0, "unexpected_pass", "")
        except Exception as exc:
            err_txt = f"{type(exc).__name__}: {str(exc).splitlines()[0][:180]}"
            log_run("cv_boundary_validation", m_name, bad_params, TUNING_SEED, np.nan, np.nan, np.nan, time.perf_counter() - t0, "failed", err_txt)

    # 2b. Deterministic baselines on 5-fold CV
    for b_name, b_est, b_params in [
        ("Raw Persistence", RawPersistenceRegressor(), {}),
        ("DOY Climatology", DOYClimatologyRegressor(half_window=7), {"half_window": 7}),
        ("Smart Persistence", SmartPersistenceRegressor(), {"formula": "KT_t * TOA_next"}),
    ]:
        t0 = time.perf_counter()
        rm_m, rm_s, ma_m, _, _ = evaluate_cv_candidate(b_est, X_train, y_train, tscv)
        log_run("cv_baseline", b_name, b_params, "deterministic", rm_m, rm_s, ma_m, time.perf_counter() - t0, "success")

    # 2c. Ridge tuning (n_iter = 20 log-spaced alphas)
    ridge_alphas = np.logspace(-3, 4, N_ITER_TUNING)
    best_ridge_alpha = None
    best_ridge_cv = np.inf
    for alpha_val in ridge_alphas:
        p_dict = {"alpha": float(round(alpha_val, 6))}
        est = Pipeline([("scaler", StandardScaler()), ("model", Ridge(alpha=float(alpha_val)))])
        t0 = time.perf_counter()
        rm_m, rm_s, ma_m, _, _ = evaluate_cv_candidate(est, X_train, y_train, tscv)
        log_run("cv_tuning_20", "Ridge", p_dict, TUNING_SEED, rm_m, rm_s, ma_m, time.perf_counter() - t0, "success")
        if rm_m < best_ridge_cv:
            best_ridge_cv = rm_m
            best_ridge_alpha = float(alpha_val)

    # 2d. Random Forest tuning (n_iter = 20)
    rf_space = {
        "n_estimators": [100, 150, 200],
        "max_depth": [5, 7, 9, 12],
        "min_samples_leaf": [3, 5, 10, 15, 25],
        "min_samples_split": [6, 12, 20],
        "max_features": ["sqrt", 0.4, 0.6, 0.8],
    }
    rf_candidates = list(ParameterSampler(rf_space, n_iter=N_ITER_TUNING, random_state=TUNING_SEED))
    best_rf_params: dict[str, Any] = {}
    best_rf_cv = np.inf
    for p_dict in rf_candidates:
        est = RandomForestRegressor(**p_dict, n_jobs=2, random_state=TUNING_SEED)
        t0 = time.perf_counter()
        rm_m, rm_s, ma_m, _, _ = evaluate_cv_candidate(est, X_train, y_train, tscv)
        log_run("cv_tuning_20", "Random Forest", p_dict, TUNING_SEED, rm_m, rm_s, ma_m, time.perf_counter() - t0, "success")
        if rm_m < best_rf_cv:
            best_rf_cv = rm_m
            best_rf_params = dict(p_dict)

    # 2e. XGBoost tuning (n_iter = 20)
    xgb_space = {
        "n_estimators": [100, 180, 280, 400],
        "learning_rate": [0.015, 0.03, 0.05, 0.08, 0.10],
        "max_depth": [3, 4, 5, 6],
        "min_child_weight": [2, 5, 10, 15],
        "subsample": [0.7, 0.8, 0.9, 1.0],
        "colsample_bytree": [0.6, 0.75, 0.9, 1.0],
        "reg_alpha": [0.0, 0.1, 1.0],
        "reg_lambda": [1.0, 3.0, 10.0],
    }
    xgb_candidates = list(ParameterSampler(xgb_space, n_iter=N_ITER_TUNING, random_state=TUNING_SEED))
    best_xgb_params: dict[str, Any] = {}
    best_xgb_cv = np.inf
    best_xgb_oof_true = None
    best_xgb_oof_pred = None
    for p_dict in xgb_candidates:
        est = XGBRegressor(
            **p_dict,
            objective="reg:squarederror",
            tree_method="hist",
            n_jobs=2,
            random_state=TUNING_SEED,
        )
        t0 = time.perf_counter()
        rm_m, rm_s, ma_m, oof_t, oof_p = evaluate_cv_candidate(est, X_train, y_train, tscv)
        log_run("cv_tuning_20", "XGBoost", p_dict, TUNING_SEED, rm_m, rm_s, ma_m, time.perf_counter() - t0, "success")
        if rm_m < best_xgb_cv:
            best_xgb_cv = rm_m
            best_xgb_params = dict(p_dict)
            best_xgb_oof_true = oof_t
            best_xgb_oof_pred = oof_p

    print(f"Best CV RMSE -> Ridge: {best_ridge_cv:.4f} (alpha={best_ridge_alpha:.4g}) | RF: {best_rf_cv:.4f} | XGB: {best_xgb_cv:.4f}", flush=True)

    # 3. Select Moving Block Bootstrap block length L from Train OOF residuals BEFORE touching Test
    assert best_xgb_oof_true is not None and best_xgb_oof_pred is not None
    acf_train_info = select_block_length_from_acf(best_xgb_oof_true - best_xgb_oof_pred, max_lag=30, min_synoptic_block=7)
    block_len = acf_train_info["selected_block_length"]
    print(f"Selected Block Bootstrap Length L = {block_len} days (first insig Train OOF lag = {acf_train_info['k_acf_first_insig']})")

    # 4. Refit all 6 models on full Train (2015-2023) & profile computational cost + 5 seeds
    cost_rows: list[dict[str, Any]] = []
    seed_rows: list[dict[str, Any]] = []
    test_preds: dict[str, np.ndarray] = {}

    # Baselines 1-3 + Ridge
    deterministic_specs = [
        ("Raw Persistence", "B1: Raw Persistence", RawPersistenceRegressor(), {}),
        ("DOY Climatology", "B2: DOY Climatology", DOYClimatologyRegressor(half_window=7), {"half_window": 7}),
        ("Smart Persistence", "B3: Smart Persistence", SmartPersistenceRegressor(), {"formula": "KT_t * TOA_next"}),
        (
            "Ridge",
            "B4: Ridge Regression",
            Pipeline([("scaler", StandardScaler()), ("model", Ridge(alpha=float(best_ridge_alpha)))]),
            {"alpha": float(best_ridge_alpha)},
        ),
    ]
    fitted_single_models: dict[str, Any] = {}
    for short_name, disp_name, est_proto, p_dict in deterministic_specs:
        est = clone(est_proto)
        t0 = time.perf_counter()
        est.fit(X_train, y_train)
        train_sec = time.perf_counter() - t0

        t1 = time.perf_counter()
        pred_te = est.predict(X_test)
        infer_ms = (time.perf_counter() - t1) * 1000.0

        fitted_single_models[short_name] = est
        test_preds[short_name] = pred_te
        cost_rows.append(
            {
                "Model": disp_name,
                "Seeds_Evaluated": 1,
                "Train_Time_Per_Seed_s": train_sec,
                "Total_5Seed_Train_Time_s": train_sec,
                "Infer_Time_731Days_ms": infer_ms,
                "Model_Size_KB": serialized_size_kb(est),
            }
        )
        log_run("refit_full_train", short_name, p_dict, "deterministic", None, None, None, train_sec, "success")

    rmse_clim_test = float(np.sqrt(np.mean((test_preds["DOY Climatology"] - y_test) ** 2)))
    rmse_smart_test = float(np.sqrt(np.mean((test_preds["Smart Persistence"] - y_test) ** 2)))

    # Multi-seed ML models (Random Forest & XGBoost across 5 fixed seeds)
    rf_models_by_seed: dict[int, Any] = {}
    xgb_models_by_seed: dict[int, Any] = {}

    for short_name, disp_name, best_p, builder, store_dict in [
        (
            "Random Forest",
            "M1: Random Forest (5-seed)",
            best_rf_params,
            lambda s: RandomForestRegressor(**best_rf_params, n_jobs=2, random_state=s),
            rf_models_by_seed,
        ),
        (
            "XGBoost",
            "M2: XGBoost (5-seed)",
            best_xgb_params,
            lambda s: XGBRegressor(
                **best_xgb_params,
                objective="reg:squarederror",
                tree_method="hist",
                n_jobs=2,
                random_state=s,
            ),
            xgb_models_by_seed,
        ),
    ]:
        seed_preds = []
        train_times = []
        infer_times = []
        sizes_kb = []
        for s in SEEDS:
            est = builder(s)
            t0 = time.perf_counter()
            est.fit(X_train, y_train)
            tr_s = time.perf_counter() - t0

            t1 = time.perf_counter()
            p_te = est.predict(X_test)
            inf_ms = (time.perf_counter() - t1) * 1000.0

            store_dict[s] = est
            seed_preds.append(p_te)
            train_times.append(tr_s)
            infer_times.append(inf_ms)
            sizes_kb.append(serialized_size_kb(est))

            m_s = compute_metrics(y_test, p_te, rmse_clim=rmse_clim_test, rmse_smart=rmse_smart_test)
            seed_rows.append({"Model": short_name, "Seed": s, **m_s})
            log_run("refit_full_train_5seeds", short_name, best_p, s, best_rf_cv if short_name == "Random Forest" else best_xgb_cv, None, None, tr_s, "success")

        ens_pred = np.mean(np.vstack(seed_preds), axis=0)
        test_preds[short_name] = ens_pred
        cost_rows.append(
            {
                "Model": disp_name,
                "Seeds_Evaluated": len(SEEDS),
                "Train_Time_Per_Seed_s": float(np.mean(train_times)),
                "Total_5Seed_Train_Time_s": float(np.sum(train_times)),
                "Infer_Time_731Days_ms": float(np.sum(infer_times)),
                "Model_Size_KB": float(np.sum(sizes_kb)),
            }
        )

    # Save all benchmark runs (including failed runs) & seed stability + compute cost
    bench_df = pd.DataFrame(benchmark_logs)
    bench_df.to_csv(res_dir / "benchmark_all_runs.csv", index=False)

    seed_df = pd.DataFrame(seed_rows)
    seed_summary_rows = []
    for m_name in ["Random Forest", "XGBoost"]:
        sub = seed_df.loc[seed_df["Model"] == m_name]
        seed_summary_rows.append(
            {
                "Model": m_name,
                "RMSE_seed_mean": float(sub["RMSE"].mean()),
                "RMSE_seed_sd": float(sub["RMSE"].std(ddof=1)),
                "MAE_seed_mean": float(sub["MAE"].mean()),
                "MAE_seed_sd": float(sub["MAE"].std(ddof=1)),
                "SS_smart_seed_mean": float(sub["SS_smart"].mean()),
                "SS_smart_seed_sd": float(sub["SS_smart"].std(ddof=1)),
                "R2_seed_mean": float(sub["R2"].mean()),
                "R2_seed_sd": float(sub["R2"].std(ddof=1)),
                "Ensemble_5Seed_RMSE": float(np.sqrt(np.mean((test_preds[m_name] - y_test) ** 2))),
            }
        )
    seed_df.to_csv(res_dir / "seed_individual_runs.csv", index=False)
    pd.DataFrame(seed_summary_rows).to_csv(res_dir / "seed_stability_metrics.csv", index=False)

    cost_df = pd.DataFrame(cost_rows)
    cost_df.to_csv(res_dir / "computational_cost.csv", index=False)

    # Also compute Test residual ACF diagnostic for comparison
    acf_test_info = select_block_length_from_acf(y_test - test_preds["XGBoost"], max_lag=30, min_synoptic_block=7)
    (res_dir / "acf_diagnostics.json").write_text(
        json.dumps({"train_oof_acf": acf_train_info, "test_residual_acf": acf_test_info, "hardware": hw_info, "best_params": {"Ridge": {"alpha": best_ridge_alpha}, "RandomForest": best_rf_params, "XGBoost": best_xgb_params}}, indent=2),
        encoding="utf-8",
    )

    # 5. Primary Test Metrics + 95% Moving Block Bootstrap CIs (B = 1000)
    model_order = [
        ("Raw Persistence", "B1: Raw Persistence"),
        ("DOY Climatology", "B2: DOY Climatology"),
        ("Smart Persistence", "B3: Smart Persistence"),
        ("Ridge", "B4: Ridge Regression"),
        ("Random Forest", "M1: Random Forest"),
        ("XGBoost", "M2: XGBoost"),
    ]
    main_rows = []
    for key, disp in model_order:
        m = compute_metrics(y_test, test_preds[key], rmse_clim=rmse_clim_test, rmse_smart=rmse_smart_test)
        ci = moving_block_bootstrap_ci(
            y_true=y_test,
            y_pred=test_preds[key],
            y_clim=test_preds["DOY Climatology"],
            y_smart=test_preds["Smart Persistence"],
            block_len=block_len,
            n_boot=1000,
            seed=42,
        )
        row: dict[str, Any] = {"Model_Key": key, "Model_Display": disp}
        for k_metric, val in m.items():
            row[k_metric] = val
            row[f"{k_metric}_ci_low"] = ci[k_metric][0]
            row[f"{k_metric}_ci_high"] = ci[k_metric][1]
        main_rows.append(row)
    main_metrics_df = pd.DataFrame(main_rows)
    main_metrics_df.to_csv(res_dir / "test_main_metrics.csv", index=False)

    # Save daily Test predictions for full auditability
    pred_table = pd.DataFrame(
        {
            "feature_date": test_df["feature_date"],
            "target_date": test_df["target_date"],
            "is_wet_season": test_df["is_wet_season"],
            "y_true": y_test,
            **{f"pred_{k.replace(' ', '_')}": test_preds[k] for k, _ in model_order},
        }
    )
    pred_table.to_csv(res_dir / "test_daily_predictions.csv", index=False)

    # 6. Statistical Hypothesis Tests: DM-HAC-HLN + Wilcoxon + Holm-Bonferroni
    comparison_pairs = [
        ("H1a: XGBoost vs Smart Persistence", "XGBoost", "Smart Persistence"),
        ("H1b: XGBoost vs Ridge", "XGBoost", "Ridge"),
        ("Ref: XGBoost vs DOY Climatology", "XGBoost", "DOY Climatology"),
        ("ML1: Random Forest vs Smart Persistence", "Random Forest", "Smart Persistence"),
        ("ML1: Random Forest vs Ridge", "Random Forest", "Ridge"),
        ("ML_Compare: XGBoost vs Random Forest", "XGBoost", "Random Forest"),
    ]
    stat_rows = []
    for label, m1, m2 in comparison_pairs:
        rmse1 = float(main_metrics_df.loc[main_metrics_df["Model_Key"] == m1, "RMSE"].iloc[0])
        rmse2 = float(main_metrics_df.loc[main_metrics_df["Model_Key"] == m2, "RMSE"].iloc[0])
        rel_red_pct = (rmse2 - rmse1) / rmse2 * 100.0
        res = dm_hac_hln_test(y_test, test_preds[m1], test_preds[m2], horizon=1)
        stat_rows.append(
            {
                "Comparison": label,
                "Model_1": m1,
                "Model_2": m2,
                "RMSE_1": rmse1,
                "RMSE_2": rmse2,
                "RMSE_Reduction_pct": rel_red_pct,
                **res,
            }
        )
    stat_df = pd.DataFrame(stat_rows)
    stat_df = apply_holm_adjustment(stat_df, "dm_hln_p_one_sided", alpha=0.05)
    stat_df = apply_holm_adjustment(stat_df, "dm_hln_p_two_sided", alpha=0.05)
    stat_df = apply_holm_adjustment(stat_df, "wilcoxon_p_two_sided", alpha=0.05)
    stat_df.to_csv(res_dir / "statistical_tests_dm_holm.csv", index=False)

    # 7. Seasonal Monsoon (Sep-Dec) vs Dry (Jan-Aug) analysis (H2b)
    best_tree_key = "XGBoost" if main_metrics_df.loc[main_metrics_df["Model_Key"] == "XGBoost", "RMSE"].iloc[0] <= main_metrics_df.loc[main_metrics_df["Model_Key"] == "Random Forest", "RMSE"].iloc[0] else "Random Forest"
    seasonal_xgb = seasonal_difference_bootstrap(
        y_true=y_test,
        y_pred=test_preds["XGBoost"],
        y_smart=test_preds["Smart Persistence"],
        is_wet_season=test_df["is_wet_season"].to_numpy(dtype=bool),
        block_len=block_len,
        n_boot=1000,
        seed=42,
    )
    (res_dir / "seasonal_monsoon_analysis.json").write_text(json.dumps(seasonal_xgb, indent=2), encoding="utf-8")
    seasonal_table = pd.DataFrame(
        [
            {
                "Season": "Mùa khô (Tháng 1–8)",
                "N_days": seasonal_xgb["dry_days"],
                "Mean_ALLSKY": float(np.mean(y_test[~test_df["is_wet_season"].to_numpy(dtype=bool)])),
                **seasonal_xgb["dry_metrics"],
                "nRMSE_ci_low": seasonal_xgb["dry_nRMSE_ci95"][0],
                "nRMSE_ci_high": seasonal_xgb["dry_nRMSE_ci95"][1],
            },
            {
                "Season": "Mùa mưa bão (Tháng 9–12)",
                "N_days": seasonal_xgb["wet_days"],
                "Mean_ALLSKY": float(np.mean(y_test[test_df["is_wet_season"].to_numpy(dtype=bool)])),
                **seasonal_xgb["wet_metrics"],
                "nRMSE_ci_low": seasonal_xgb["wet_nRMSE_ci95"][0],
                "nRMSE_ci_high": seasonal_xgb["wet_nRMSE_ci95"][1],
            },
        ]
    )
    seasonal_table.to_csv(res_dir / "seasonal_monsoon_analysis.csv", index=False)

    # 8. Split Conformal Prediction (90% PI) overall & by season
    conf_summary_df, conf_pred_df = evaluate_split_conformal(
        train_df=train_df,
        test_df=test_df,
        model_builder=lambda s: XGBRegressor(
            **best_xgb_params,
            objective="reg:squarederror",
            tree_method="hist",
            n_jobs=2,
            random_state=s,
        ),
        seeds=SEEDS,
        alpha=0.10,
        cal_start_target_date="2023-01-01",
    )
    conf_summary_df.to_csv(res_dir / "conformal_90pi_results.csv", index=False)
    conf_pred_df.to_csv(res_dir / "conformal_90pi_daily.csv", index=False)

    # 9. Exact TreeSHAP explainability, stability & correlated groups
    shap_out = run_shap_stability_and_physics(
        xgb_models=xgb_models_by_seed,
        rf_models=rf_models_by_seed,
        X_test=X_test,
    )
    shap_out["feature_importance_df"].to_csv(res_dir / "shap_feature_importance.csv", index=False)
    shap_out["group_importance_df"].to_csv(res_dir / "shap_group_importance.csv", index=False)
    shap_out["physical_consistency_df"].to_csv(res_dir / "shap_physical_consistency.csv", index=False)
    (res_dir / "shap_stability_summary.json").write_text(json.dumps(shap_out["stability_summary"], indent=2), encoding="utf-8")

    # 10. Stress Tests: (a) Extreme 5% Rain/Cloud days on Da Nang Test; (b) Zero-shot Hue Transfer
    # Define top 5% extreme rain/cloud days by composite standardized rain + cloud severity on target day (post-hoc stratification only!)
    rain_p95 = float(np.quantile(test_df["aux_target_prectotcorr"], 0.95))
    severity = (
        test_df["aux_target_prectotcorr"].rank(pct=True) * 0.5
        + test_df["aux_target_cloud_amt"].rank(pct=True) * 0.5
    )
    n_ext = int(np.ceil(0.05 * len(test_df)))  # 37 days
    ext_idx = np.argsort(severity.to_numpy())[-n_ext:]
    ext_mask = np.zeros(len(test_df), dtype=bool)
    ext_mask[ext_idx] = True

    ext_rows = []
    for m_key in ["Smart Persistence", "Ridge", "Random Forest", "XGBoost"]:
        for r_label, mask in [
            (f"Ngày bình thường 95% (N={int((~ext_mask).sum())})", ~ext_mask),
            (f"Ngày mưa/mây cực đoan 5% (N={int(ext_mask.sum())})", ext_mask),
        ]:
            rmse_s_sub = float(np.sqrt(np.mean((test_preds["Smart Persistence"][mask] - y_test[mask]) ** 2)))
            met = compute_metrics(y_test[mask], test_preds[m_key][mask], rmse_smart=rmse_s_sub)
            ext_rows.append(
                {
                    "Model": m_key,
                    "Regime": r_label,
                    "N_days": int(mask.sum()),
                    "Mean_Obs_ALLSKY": float(np.mean(y_test[mask])),
                    "Mean_Precip_mm": float(np.mean(test_df["aux_target_prectotcorr"].to_numpy()[mask])),
                    "Mean_Cloud_pct": float(np.mean(test_df["aux_target_cloud_amt"].to_numpy()[mask])),
                    "Rain_P95_Threshold_mm": rain_p95,
                    **met,
                }
            )
    extreme_df = pd.DataFrame(ext_rows)
    extreme_df.to_csv(res_dir / "extreme_5pct_analysis.csv", index=False)

    # Zero-shot transfer to Hue (16.4637N, 107.5909E) without retraining
    X_hue = hue_sup[FEATURE_COLS]
    y_hue = hue_sup["y_target"].to_numpy(dtype=float)
    hue_preds = {
        "Raw Persistence": RawPersistenceRegressor().fit(X_train, y_train).predict(X_hue),
        "DOY Climatology": fitted_single_models["DOY Climatology"].predict(X_hue),
        "Smart Persistence": SmartPersistenceRegressor().fit(X_train, y_train).predict(X_hue),
        "Ridge": fitted_single_models["Ridge"].predict(X_hue),
        "Random Forest": np.mean(np.vstack([m.predict(X_hue) for m in rf_models_by_seed.values()]), axis=0),
        "XGBoost": np.mean(np.vstack([m.predict(X_hue) for m in xgb_models_by_seed.values()]), axis=0),
    }
    rmse_clim_hue = float(np.sqrt(np.mean((hue_preds["DOY Climatology"] - y_hue) ** 2)))
    rmse_smart_hue = float(np.sqrt(np.mean((hue_preds["Smart Persistence"] - y_hue) ** 2)))
    hue_rows = []
    for key, disp in model_order:
        met_h = compute_metrics(y_hue, hue_preds[key], rmse_clim=rmse_clim_hue, rmse_smart=rmse_smart_hue)
        hue_rows.append({"Model_Key": key, "Model_Display": disp, "N_days": len(y_hue), **met_h})
    hue_df = pd.DataFrame(hue_rows)
    hue_df.to_csv(res_dir / "zeroshot_hue_transfer.csv", index=False)

    # 11. Generate all 8 publication-grade 300 DPI figures
    plot_fig01_climatology_and_split(danang_raw, fig_dir)
    plot_fig02_model_benchmark_ci(main_metrics_df, fig_dir)
    plot_fig03_acf_block_selection(acf_train_info, acf_test_info, fig_dir)
    plot_fig04_conformal_90pi_monsoon(conf_summary_df, conf_pred_df, fig_dir)
    plot_fig05_shap_beeswarm(shap_out["xgb_shap_ensemble"], X_test, shap_out["feature_importance_df"], fig_dir)
    plot_fig06_shap_dependence_physics(shap_out["xgb_shap_ensemble"], X_test, shap_out["physical_consistency_df"], fig_dir)
    plot_fig07_shap_stability_and_groups(shap_out["feature_importance_df"], shap_out["group_importance_df"], shap_out["stability_summary"], fig_dir)
    plot_fig08_stress_extreme_and_hue(extreme_df, hue_df, fig_dir)

    print("\n=== ALL RESULTS & 8 FIGURES GENERATED SUCCESSFULLY ===")
    return {
        "main_metrics_df": main_metrics_df,
        "stat_df": stat_df,
        "conf_summary_df": conf_summary_df,
        "seasonal_xgb": seasonal_xgb,
        "shap_stability": shap_out["stability_summary"],
        "hue_df": hue_df,
        "best_tree_key": best_tree_key,
    }


if __name__ == "__main__":
    run_full_pipeline()
