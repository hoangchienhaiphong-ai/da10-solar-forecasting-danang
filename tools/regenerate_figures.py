"""Re-render the 8 300-DPI figures from frozen `results/*.csv` and `data/` WITHOUT modifying any CSV/JSON result."""

from __future__ import annotations

import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import shap
from xgboost import XGBRegressor

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.features import FEATURE_COLS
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


def main() -> None:
    res = ROOT / "results"
    figs = res / "figures"
    figs.mkdir(parents=True, exist_ok=True)

    raw_df = pd.read_csv(ROOT / "data" / "raw" / "nasa_power_danang_20150101_20251231.csv", parse_dates=["date"])
    train_df = pd.read_csv(ROOT / "data" / "processed" / "danang_train_2015_2023.csv")
    test_df = pd.read_csv(ROOT / "data" / "processed" / "danang_test_2024_2025.csv")

    main_df = pd.read_csv(res / "test_main_metrics.csv")
    acf_json = json.loads((res / "acf_diagnostics.json").read_text(encoding="utf-8"))
    conf_sum = pd.read_csv(res / "conformal_90pi_results.csv")
    conf_daily = pd.read_csv(res / "conformal_90pi_daily.csv", parse_dates=["target_date"])
    feat_df = pd.read_csv(res / "shap_feature_importance.csv")
    grp_df = pd.read_csv(res / "shap_group_importance.csv")
    phys_df = pd.read_csv(res / "shap_physical_consistency.csv")
    stab_json = json.loads((res / "shap_stability_summary.json").read_text(encoding="utf-8"))
    ext_df = pd.read_csv(res / "extreme_5pct_analysis.csv")
    hue_df = pd.read_csv(res / "zeroshot_hue_transfer.csv")

    # Compute deterministic 5-seed ensemble SHAP matrix using locked best_params (read-only on results)
    X_train = train_df[FEATURE_COLS]
    y_train = train_df["y_target"].to_numpy(dtype=float)
    X_test = test_df[FEATURE_COLS]
    best_xgb_params = acf_json["best_params"]["XGBoost"]
    seeds = [42, 123, 456, 789, 2026]
    shap_mats = []
    for s in seeds:
        mdl = XGBRegressor(
            **best_xgb_params,
            objective="reg:squarederror",
            tree_method="hist",
            n_jobs=2,
            random_state=s,
        )
        mdl.fit(X_train, y_train)
        exp = shap.TreeExplainer(mdl)
        shap_mats.append(np.asarray(exp.shap_values(X_test), dtype=float))
    shap_ens = np.mean(np.stack(shap_mats, axis=0), axis=0)

    p1 = plot_fig01_climatology_and_split(raw_df, figs)
    p2 = plot_fig02_model_benchmark_ci(main_df, figs)
    p3 = plot_fig03_acf_block_selection(acf_json["train_oof_acf"], acf_json["test_residual_acf"], figs)
    p4 = plot_fig04_conformal_90pi_monsoon(conf_sum, conf_daily, figs)
    p5 = plot_fig05_shap_beeswarm(shap_ens, X_test, feat_df, figs)
    p6 = plot_fig06_shap_dependence_physics(shap_ens, X_test, phys_df, figs)
    p7 = plot_fig07_shap_stability_and_groups(feat_df, grp_df, stab_json, figs)
    p8 = plot_fig08_stress_extreme_and_hue(ext_df, hue_df, figs)
    for p in (p1, p2, p3, p4, p5, p6, p7, p8):
        print(f"[OK] {p.name} ({p.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
