"""Exact TreeSHAP attribution, 5-seed & cross-model rank stability, and correlated group analysis."""

from __future__ import annotations

from typing import Any
import numpy as np
import pandas as pd
from scipy import stats
import shap

from src.features import FEATURE_COLS, FEATURE_GROUPS


def run_shap_stability_and_physics(
    xgb_models: dict[int, Any],
    rf_models: dict[int, Any],
    X_test: pd.DataFrame,
) -> dict[str, Any]:
    """Compute exact TreeSHAP values across 5 seeds for XGBoost and Random Forest on X_test."""
    xgb_shap_per_seed: dict[int, np.ndarray] = {}
    rf_shap_per_seed: dict[int, np.ndarray] = {}

    for seed, model in xgb_models.items():
        explainer = shap.TreeExplainer(model)
        vals = np.asarray(explainer.shap_values(X_test), dtype=float)
        xgb_shap_per_seed[seed] = vals

    for seed, model in rf_models.items():
        explainer = shap.TreeExplainer(model)
        vals = np.asarray(explainer.shap_values(X_test), dtype=float)
        rf_shap_per_seed[seed] = vals

    # Mean |SHAP| matrix: shape (n_seeds, n_features)
    seeds = sorted(xgb_shap_per_seed.keys())
    xgb_abs_mat = np.vstack([np.mean(np.abs(xgb_shap_per_seed[s]), axis=0) for s in seeds])
    rf_abs_mat = np.vstack([np.mean(np.abs(rf_shap_per_seed[s]), axis=0) for s in seeds])

    # Ensemble SHAP matrix across 5 seeds: shape (n_test, n_features)
    xgb_shap_ens = np.mean(np.stack([xgb_shap_per_seed[s] for s in seeds], axis=0), axis=0)
    rf_shap_ens = np.mean(np.stack([rf_shap_per_seed[s] for s in seeds], axis=0), axis=0)

    feat_df = pd.DataFrame(
        {
            "feature": FEATURE_COLS,
            "group": [
                next(g for g, cols in FEATURE_GROUPS.items() if f in cols)
                for f in FEATURE_COLS
            ],
            "xgb_mean_abs_shap": np.mean(xgb_abs_mat, axis=0),
            "xgb_sd_abs_shap": np.std(xgb_abs_mat, axis=0, ddof=1),
            "rf_mean_abs_shap": np.mean(rf_abs_mat, axis=0),
            "rf_sd_abs_shap": np.std(rf_abs_mat, axis=0, ddof=1),
        }
    )
    feat_df["xgb_rank"] = feat_df["xgb_mean_abs_shap"].rank(ascending=False, method="min").astype(int)
    feat_df["rf_rank"] = feat_df["rf_mean_abs_shap"].rank(ascending=False, method="min").astype(int)
    feat_df = feat_df.sort_values("xgb_mean_abs_shap", ascending=False).reset_index(drop=True)

    # Seed-to-seed Spearman rank correlation stability
    xgb_seed_corrs = []
    rf_seed_corrs = []
    for i in range(len(seeds)):
        for j in range(i + 1, len(seeds)):
            xgb_seed_corrs.append(float(stats.spearmanr(xgb_abs_mat[i], xgb_abs_mat[j]).statistic))
            rf_seed_corrs.append(float(stats.spearmanr(rf_abs_mat[i], rf_abs_mat[j]).statistic))

    cross_rho_res = stats.spearmanr(
        np.mean(xgb_abs_mat, axis=0),
        np.mean(rf_abs_mat, axis=0),
    )

    # Correlated feature group additive SHAP attribution: Phi_G = sum_{j in G} phi_j
    group_rows = []
    xgb_group_total = 0.0
    rf_group_total = 0.0
    temp_groups = []
    for g_name, cols in FEATURE_GROUPS.items():
        col_indices = [FEATURE_COLS.index(c) for c in cols]
        xgb_g_per_seed = [
            float(np.mean(np.abs(np.sum(xgb_shap_per_seed[s][:, col_indices], axis=1))))
            for s in seeds
        ]
        rf_g_per_seed = [
            float(np.mean(np.abs(np.sum(rf_shap_per_seed[s][:, col_indices], axis=1))))
            for s in seeds
        ]
        xm = float(np.mean(xgb_g_per_seed))
        rm = float(np.mean(rf_g_per_seed))
        xgb_group_total += xm
        rf_group_total += rm
        temp_groups.append(
            {
                "group": g_name,
                "n_features": len(cols),
                "xgb_group_mean_abs_shap": xm,
                "xgb_group_sd_abs_shap": float(np.std(xgb_g_per_seed, ddof=1)),
                "rf_group_mean_abs_shap": rm,
                "rf_group_sd_abs_shap": float(np.std(rf_g_per_seed, ddof=1)),
            }
        )
    for row in temp_groups:
        row["xgb_share_pct"] = row["xgb_group_mean_abs_shap"] / xgb_group_total * 100.0
        row["rf_share_pct"] = row["rf_group_mean_abs_shap"] / rf_group_total * 100.0
        group_rows.append(row)
    group_df = pd.DataFrame(group_rows).sort_values("xgb_group_mean_abs_shap", ascending=False).reset_index(drop=True)

    # Hypothesis H2a: Physical directional consistency checks on Test set
    physics_checks = [
        ("CLOUD_AMT_t", "negative", "Độ che phủ mây cao làm tăng phản xạ/hấp thụ mây -> giảm bức xạ mặt đất"),
        ("RH2M_t", "negative", "Độ ẩm cao gắn với cột hơi nước dày & mây tầng thấp -> giảm bức xạ mặt đất"),
        ("TOA_SW_DWN_next", "positive", "Bức xạ đỉnh khí quyển ngày t+1 cao -> nâng trần năng lượng bức xạ tới mặt đất"),
        ("DTR_t", "positive", "Biên độ nhiệt ngày cao phản ánh bầu trời quang mây, phát xạ sóng dài mạnh -> tăng bức xạ"),
    ]
    phys_rows = []
    for feat_name, expected_dir, mechanism in physics_checks:
        j = FEATURE_COLS.index(feat_name)
        x_vals = X_test[feat_name].to_numpy(dtype=float)
        sp_xgb = stats.spearmanr(x_vals, xgb_shap_ens[:, j])
        sp_rf = stats.spearmanr(x_vals, rf_shap_ens[:, j])
        xgb_ok = (sp_xgb.statistic < 0) if expected_dir == "negative" else (sp_xgb.statistic > 0)
        rf_ok = (sp_rf.statistic < 0) if expected_dir == "negative" else (sp_rf.statistic > 0)
        phys_rows.append(
            {
                "feature": feat_name,
                "expected_sign": expected_dir,
                "xgb_spearman_rho": float(sp_xgb.statistic),
                "xgb_p_value": float(sp_xgb.pvalue),
                "xgb_consistent": bool(xgb_ok),
                "rf_spearman_rho": float(sp_rf.statistic),
                "rf_p_value": float(sp_rf.pvalue),
                "rf_consistent": bool(rf_ok),
                "physical_mechanism": mechanism,
            }
        )
    phys_df = pd.DataFrame(phys_rows)

    return {
        "feature_importance_df": feat_df,
        "group_importance_df": group_df,
        "physical_consistency_df": phys_df,
        "xgb_shap_ensemble": xgb_shap_ens,
        "rf_shap_ensemble": rf_shap_ens,
        "stability_summary": {
            "xgb_pairwise_seed_spearman_mean": float(np.mean(xgb_seed_corrs)),
            "xgb_pairwise_seed_spearman_min": float(np.min(xgb_seed_corrs)),
            "rf_pairwise_seed_spearman_mean": float(np.mean(rf_seed_corrs)),
            "rf_pairwise_seed_spearman_min": float(np.min(rf_seed_corrs)),
            "xgb_vs_rf_spearman_rho": float(cross_rho_res.statistic),
            "xgb_vs_rf_spearman_p": float(cross_rho_res.pvalue),
        },
    }
