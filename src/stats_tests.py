"""Statistical evaluation metrics, Moving Block Bootstrap CIs, DM-HAC-HLN, Wilcoxon & Holm."""

from __future__ import annotations

from typing import Any
import numpy as np
import pandas as pd
from scipy import stats
from statsmodels.stats.multitest import multipletests
from statsmodels.tsa.stattools import acf


def compute_metrics(
    y_true: np.ndarray,
    y_pred: np.ndarray,
    rmse_clim: float | None = None,
    rmse_smart: float | None = None,
) -> dict[str, float]:
    """Compute full pre-registered deterministic solar forecast metrics (MAPE excluded per P1.8)."""
    y_t = np.asarray(y_true, dtype=float)
    y_p = np.asarray(y_pred, dtype=float)
    err = y_p - y_t  # positive MBE = over-forecasting
    mse = float(np.mean(err**2))
    rmse = float(np.sqrt(mse))
    mae = float(np.mean(np.abs(err)))
    mean_obs = float(np.mean(y_t))
    nrmse_pct = float(rmse / mean_obs * 100.0) if mean_obs > 0 else np.nan
    mbe = float(np.mean(err))
    ss_tot = float(np.sum((y_t - mean_obs) ** 2))
    r2 = float(1.0 - np.sum(err**2) / ss_tot) if ss_tot > 0 else np.nan

    out: dict[str, float] = {
        "RMSE": rmse,
        "MAE": mae,
        "nRMSE_pct": nrmse_pct,
        "MBE": mbe,
        "R2": r2,
    }
    if rmse_clim is not None and rmse_clim > 0:
        out["SS_clim"] = float(1.0 - rmse / rmse_clim)
    if rmse_smart is not None and rmse_smart > 0:
        out["SS_smart"] = float(1.0 - rmse / rmse_smart)
    return out


def select_block_length_from_acf(residuals: np.ndarray, max_lag: int = 30, min_synoptic_block: int = 7) -> dict[str, Any]:
    """Select Moving Block Bootstrap block length L from residual ACF."""
    res = np.asarray(residuals, dtype=float)
    n = len(res)
    acf_vals = acf(res, nlags=max_lag, fft=True)
    ci_bound = 1.96 / np.sqrt(n)
    insig_lags = [k for k in range(1, max_lag + 1) if abs(acf_vals[k]) < ci_bound]
    k_acf = int(insig_lags[0]) if insig_lags else max_lag
    block_len = int(max(min_synoptic_block, k_acf))
    return {
        "n_obs": n,
        "ci_bound": float(ci_bound),
        "k_acf_first_insig": k_acf,
        "selected_block_length": block_len,
        "acf_values": [float(v) for v in acf_vals],
    }


def _draw_moving_block_indices(n: int, block_len: int, rng: np.random.Generator) -> np.ndarray:
    if block_len <= 1:
        return rng.integers(0, n, size=n)
    n_blocks = int(np.ceil(n / block_len))
    starts = rng.integers(0, n - block_len + 1, size=n_blocks)
    idx = np.concatenate([np.arange(s, s + block_len) for s in starts])[:n]
    return idx


def moving_block_bootstrap_ci(
    y_true: np.ndarray,
    y_pred: np.ndarray,
    y_clim: np.ndarray,
    y_smart: np.ndarray,
    block_len: int,
    n_boot: int = 1000,
    alpha: float = 0.05,
    seed: int = 42,
) -> dict[str, tuple[float, float]]:
    """Compute 95% Moving Block Bootstrap CIs for all deterministic & skill metrics jointly."""
    y_t = np.asarray(y_true, dtype=float)
    y_p = np.asarray(y_pred, dtype=float)
    y_c = np.asarray(y_clim, dtype=float)
    y_s = np.asarray(y_smart, dtype=float)
    n = len(y_t)
    rng = np.random.default_rng(seed)

    keys = ["RMSE", "MAE", "nRMSE_pct", "MBE", "R2", "SS_clim", "SS_smart"]
    samples: dict[str, list[float]] = {k: [] for k in keys}

    for _ in range(n_boot):
        idx = _draw_moving_block_indices(n, block_len, rng)
        yt_b = y_t[idx]
        yp_b = y_p[idx]
        yc_b = y_c[idx]
        ys_b = y_s[idx]
        rmse_c = float(np.sqrt(np.mean((yc_b - yt_b) ** 2)))
        rmse_s = float(np.sqrt(np.mean((ys_b - yt_b) ** 2)))
        m = compute_metrics(yt_b, yp_b, rmse_clim=rmse_c, rmse_smart=rmse_s)
        for k in keys:
            samples[k].append(m[k])

    lo_q = 100.0 * (alpha / 2.0)
    hi_q = 100.0 * (1.0 - alpha / 2.0)
    return {
        k: (float(np.percentile(samples[k], lo_q)), float(np.percentile(samples[k], hi_q)))
        for k in keys
    }


def seasonal_difference_bootstrap(
    y_true: np.ndarray,
    y_pred: np.ndarray,
    y_smart: np.ndarray,
    is_wet_season: np.ndarray,
    block_len: int,
    n_boot: int = 1000,
    seed: int = 42,
) -> dict[str, Any]:
    """Quantify monsoon (Sep-Dec) vs dry (Jan-Aug) nRMSE & Skill Score difference via Block Bootstrap."""
    wet_mask = np.asarray(is_wet_season, dtype=bool)
    dry_mask = ~wet_mask

    yt_w, yp_w, ys_w = y_true[wet_mask], y_pred[wet_mask], y_smart[wet_mask]
    yt_d, yp_d, ys_d = y_true[dry_mask], y_pred[dry_mask], y_smart[dry_mask]

    m_wet = compute_metrics(yt_w, yp_w, rmse_smart=float(np.sqrt(np.mean((ys_w - yt_w) ** 2))))
    m_dry = compute_metrics(yt_d, yp_d, rmse_smart=float(np.sqrt(np.mean((ys_d - yt_d) ** 2))))

    delta_nrmse_obs = m_wet["nRMSE_pct"] - m_dry["nRMSE_pct"]
    delta_ss_obs = m_wet["SS_smart"] - m_dry["SS_smart"]

    rng = np.random.default_rng(seed)
    diff_nrmse_boot = []
    diff_ss_boot = []
    wet_nrmse_boot = []
    dry_nrmse_boot = []

    for _ in range(n_boot):
        idx_w = _draw_moving_block_indices(len(yt_w), block_len, rng)
        idx_d = _draw_moving_block_indices(len(yt_d), block_len, rng)

        mw = compute_metrics(
            yt_w[idx_w],
            yp_w[idx_w],
            rmse_smart=float(np.sqrt(np.mean((ys_w[idx_w] - yt_w[idx_w]) ** 2))),
        )
        md = compute_metrics(
            yt_d[idx_d],
            yp_d[idx_d],
            rmse_smart=float(np.sqrt(np.mean((ys_d[idx_d] - yt_d[idx_d]) ** 2))),
        )
        wet_nrmse_boot.append(mw["nRMSE_pct"])
        dry_nrmse_boot.append(md["nRMSE_pct"])
        diff_nrmse_boot.append(mw["nRMSE_pct"] - md["nRMSE_pct"])
        diff_ss_boot.append(mw["SS_smart"] - md["SS_smart"])

    return {
        "wet_days": int(wet_mask.sum()),
        "dry_days": int(dry_mask.sum()),
        "wet_metrics": m_wet,
        "dry_metrics": m_dry,
        "wet_nRMSE_ci95": [float(np.percentile(wet_nrmse_boot, 2.5)), float(np.percentile(wet_nrmse_boot, 97.5))],
        "dry_nRMSE_ci95": [float(np.percentile(dry_nrmse_boot, 2.5)), float(np.percentile(dry_nrmse_boot, 97.5))],
        "delta_nRMSE_pct": float(delta_nrmse_obs),
        "delta_nRMSE_ci95": [float(np.percentile(diff_nrmse_boot, 2.5)), float(np.percentile(diff_nrmse_boot, 97.5))],
        "delta_SS_smart": float(delta_ss_obs),
        "delta_SS_smart_ci95": [float(np.percentile(diff_ss_boot, 2.5)), float(np.percentile(diff_ss_boot, 97.5))],
    }


def dm_hac_hln_test(
    y_true: np.ndarray,
    y_pred_1: np.ndarray,
    y_pred_2: np.ndarray,
    horizon: int = 1,
    hac_bandwidth: int | None = None,
) -> dict[str, float]:
    """Diebold-Mariano test on squared errors with Newey-West HAC (Bartlett) & HLN correction.

    d_tau = e_1^2 - e_2^2. Negative d_bar => Model 1 has lower MSE than Model 2.
    """
    e1 = np.asarray(y_true, dtype=float) - np.asarray(y_pred_1, dtype=float)
    e2 = np.asarray(y_true, dtype=float) - np.asarray(y_pred_2, dtype=float)
    d = e1**2 - e2**2
    n = len(d)
    d_bar = float(np.mean(d))
    d_centered = d - d_bar

    if hac_bandwidth is None:
        # Standard Newey-West automatic plug-in rule q = floor(4 * (N / 100)^(2/9))
        hac_bandwidth = int(np.floor(4.0 * ((n / 100.0) ** (2.0 / 9.0))))

    gamma_0 = float(np.sum(d_centered**2) / n)
    omega_sq = gamma_0
    for k in range(1, hac_bandwidth + 1):
        weight = 1.0 - k / (hac_bandwidth + 1.0)
        gamma_k = float(np.sum(d_centered[k:] * d_centered[:-k]) / n)
        omega_sq += 2.0 * weight * gamma_k

    if omega_sq <= 1e-18:
        omega_sq = max(gamma_0, 1e-18)

    dm_raw = d_bar / np.sqrt(omega_sq / n)
    # Harvey-Leybourne-Newbold (1997) finite-sample scaling factor
    hln_factor = np.sqrt((n + 1.0 - 2.0 * horizon + (horizon * (horizon - 1.0)) / n) / n)
    dm_hln = float(dm_raw * hln_factor)

    p_two_sided = float(2.0 * stats.t.sf(abs(dm_hln), df=n - 1))
    # One-sided H1: Model 1 has strictly smaller squared error than Model 2 (d_bar < 0)
    p_one_sided_less = float(stats.t.cdf(dm_hln, df=n - 1))

    # Secondary paired Wilcoxon signed-rank test on squared error differentials
    try:
        w_res_two = stats.wilcoxon(d, zero_method="wilcox", alternative="two-sided")
        w_res_less = stats.wilcoxon(d, zero_method="wilcox", alternative="less")
        wilcoxon_stat = float(w_res_two.statistic)
        wilcoxon_p_two = float(w_res_two.pvalue)
        wilcoxon_p_less = float(w_res_less.pvalue)
    except ValueError:
        wilcoxon_stat, wilcoxon_p_two, wilcoxon_p_less = np.nan, 1.0, 1.0

    return {
        "n": int(n),
        "hac_bandwidth": int(hac_bandwidth),
        "mean_sq_loss_diff": d_bar,
        "dm_raw_stat": float(dm_raw),
        "dm_hln_stat": dm_hln,
        "dm_hln_p_one_sided": p_one_sided_less,
        "dm_hln_p_two_sided": p_two_sided,
        "wilcoxon_stat": wilcoxon_stat,
        "wilcoxon_p_one_sided": wilcoxon_p_less,
        "wilcoxon_p_two_sided": wilcoxon_p_two,
    }


def apply_holm_adjustment(df_tests: pd.DataFrame, p_col: str, alpha: float = 0.05) -> pd.DataFrame:
    """Add Holm-Bonferroni adjusted p-values and rejection indicators."""
    out = df_tests.copy()
    reject, p_adj, _, _ = multipletests(out[p_col].to_numpy(dtype=float), alpha=alpha, method="holm")
    out[f"{p_col}_holm"] = p_adj
    out[f"reject_{p_col}_holm_005"] = reject
    return out
