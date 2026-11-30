"""Publication-grade 300 DPI Vietnamese scientific figures for DA10.

All axis ticks and value annotations use Vietnamese comma decimals for consistency
with the main thesis text and tables, while preserving full backward compatibility
with `src/run_experiment.py` and `notebooks/DA10_Solar_Forecasting_DaNang.ipynb`.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import numpy as np
import pandas as pd
import seaborn as sns

plt.rcParams.update(
    {
        "font.family": "sans-serif",
        "font.sans-serif": ["Arial", "Segoe UI", "DejaVu Sans"],
        "axes.unicode_minus": False,
        "figure.dpi": 300,
        "savefig.dpi": 300,
        "axes.titlesize": 11.8,
        "axes.labelsize": 10.8,
        "xtick.labelsize": 9.8,
        "ytick.labelsize": 9.8,
        "legend.fontsize": 9.2,
        "axes.spines.top": False,
        "axes.spines.right": False,
    }
)


def _vn(text: str) -> str:
    """Convert decimal dots between digits to Vietnamese commas."""
    out = []
    n = len(text)
    for i, ch in enumerate(text):
        if ch == "." and 0 < i < n - 1 and text[i - 1].isdigit() and text[i + 1].isdigit():
            out.append(",")
        else:
            out.append(ch)
    return "".join(out)


def _apply_vn_ticks(ax, x: bool = False, y: bool = False, decimals: int | None = None) -> None:
    def _fmt(val: float, _pos: int) -> str:
        if decimals is not None:
            return _vn(f"{val:.{decimals}f}")
        if abs(val - round(val)) < 1e-9:
            return f"{int(round(val))}"
        return _vn(f"{val:g}")

    if x:
        ax.xaxis.set_major_formatter(FuncFormatter(_fmt))
    if y:
        ax.yaxis.set_major_formatter(FuncFormatter(_fmt))


def plot_fig01_climatology_and_split(
    raw_df: pd.DataFrame,
    fig_dir: Path,
) -> Path:
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.6), gridspec_kw={"width_ratios": [1.5, 1.0]})

    # Panel A: Daily series + 30-day rolling mean + Train/Test cutoff
    ax = axes[0]
    ax.plot(
        raw_df["date"],
        raw_df["ALLSKY_SFC_SW_DWN"],
        color="#9ecae1",
        alpha=0.45,
        linewidth=0.55,
        label="Quan trắc ngày (CERES SYN1deg)",
    )
    roll30 = raw_df["ALLSKY_SFC_SW_DWN"].rolling(30, min_periods=10).mean()
    ax.plot(raw_df["date"], roll30, color="#08519c", linewidth=1.5, label="Trung bình trượt 30 ngày")
    split_dt = pd.Timestamp("2024-01-01")
    ax.axvline(split_dt, color="#d95f02", linestyle="--", linewidth=1.7, label="Ranh giới Test (01/01/2024)")
    ax.axvspan(split_dt, raw_df["date"].max(), color="#fee6ce", alpha=0.38, label="Tập Test độc lập (731 ngày)")
    ax.set_title("(a) Chuỗi bức xạ ngày Đà Nẵng (2015–2025) & tách tập", fontweight="bold")
    ax.set_xlabel("Thời gian (Năm)")
    ax.set_ylabel("Bức xạ mặt đất (kWh/m²/ngày)")
    ax.legend(loc="lower left", frameon=True, fontsize=8.8)
    ax.grid(alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax, y=True)

    # Panel B: Monthly seasonal boxplot highlighting Sep-Dec monsoon regime
    ax2 = axes[1]
    tmp = raw_df.copy()
    tmp["month"] = tmp["date"].dt.month
    palette = ["#2b8cbe" if m <= 8 else "#e34a33" for m in range(1, 13)]
    sns.boxplot(
        data=tmp,
        x="month",
        y="ALLSKY_SFC_SW_DWN",
        hue="month",
        palette=palette,
        legend=False,
        fliersize=1.8,
        linewidth=0.95,
        ax=ax2,
    )
    ax2.axvspan(7.5, 11.5, color="#fdbb84", alpha=0.22)
    ax2.text(
        9.5,
        ax2.get_ylim()[1] * 0.94,
        "Mùa mưa bão\n(Tháng 9–12)",
        ha="center",
        va="top",
        fontsize=9.4,
        color="#b30000",
        fontweight="bold",
    )
    ax2.set_title("(b) Phân phối theo tháng & gió mùa Đông Bắc", fontweight="bold")
    ax2.set_xlabel("Tháng trong năm")
    ax2.set_ylabel("Bức xạ mặt đất (kWh/m²/ngày)")
    ax2.grid(axis="y", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax2, y=True)

    fig.tight_layout()
    out = fig_dir / "fig01_climatology_and_split.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig02_model_benchmark_ci(
    metrics_df: pd.DataFrame,
    fig_dir: Path,
) -> Path:
    df = metrics_df.copy().reset_index(drop=True)
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.7))

    y_pos = np.arange(len(df))
    colors = ["#7f8c8d", "#95a5a6", "#2980b9", "#8e44ad", "#27ae60", "#d35400"][: len(df)]

    # Panel A: RMSE with 95% Block Bootstrap CI
    ax = axes[0]
    rmse = df["RMSE"].to_numpy()
    err_lo = rmse - df["RMSE_ci_low"].to_numpy()
    err_hi = df["RMSE_ci_high"].to_numpy() - rmse
    ax.barh(y_pos, rmse, xerr=[err_lo, err_hi], color=colors, alpha=0.88, capsize=4, height=0.62, edgecolor="black", linewidth=0.6)
    for i, v in enumerate(rmse):
        ax.text(df["RMSE_ci_high"].iloc[i] + 0.02, i, _vn(f"{v:.3f}"), va="center", fontsize=9.4, fontweight="bold")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(df["Model_Display"])
    ax.invert_yaxis()
    ax.set_xlabel("RMSE tập Test (kWh/m²/ngày) ± 95% CI")
    ax.set_title("(a) Sai số toàn phương trung bình (RMSE ↓)", fontweight="bold")
    ax.set_xlim(0, float(df["RMSE_ci_high"].max()) * 1.21)
    ax.grid(axis="x", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax, x=True)

    # Panel B: Skill Score vs Smart Persistence with 95% CI
    ax2 = axes[1]
    ss_s = df["SS_smart"].to_numpy() * 100.0
    ss_lo = (df["SS_smart"].to_numpy() - df["SS_smart_ci_low"].to_numpy()) * 100.0
    ss_hi = (df["SS_smart_ci_high"].to_numpy() - df["SS_smart"].to_numpy()) * 100.0
    ax2.axvline(0.0, color="#c0392b", linestyle="--", linewidth=1.3, label="Mốc Smart Persistence (0%)")
    ax2.barh(y_pos, ss_s, xerr=[ss_lo, ss_hi], color=colors, alpha=0.88, capsize=4, height=0.62, edgecolor="black", linewidth=0.6)
    for i, v in enumerate(ss_s):
        offset = (ss_hi[i] + 1.1) if v >= 0 else -(ss_lo[i] + 1.1)
        ha = "left" if v >= 0 else "right"
        ax2.text(v + offset, i, _vn(f"{v:+.1f}%"), va="center", ha=ha, fontsize=9.4, fontweight="bold")
    ax2.set_yticks(y_pos)
    ax2.set_yticklabels([""] * len(df))
    ax2.invert_yaxis()
    ax2.set_xlabel("Kỹ năng dự báo so với Smart Persistence (%) ± 95% CI")
    ax2.set_title("(b) Chỉ số kỹ năng dự báo chuẩn ngành (↑)", fontweight="bold")
    xmin = min(-5.0, float((df["SS_smart_ci_low"] * 100.0).min()) - 9.0)
    xmax = float((df["SS_smart_ci_high"] * 100.0).max()) + 10.5
    ax2.set_xlim(xmin, xmax)
    ax2.legend(loc="upper left", frameon=True, fontsize=9.0)
    ax2.grid(axis="x", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax2, x=True)

    fig.tight_layout()
    out = fig_dir / "fig02_model_benchmark_ci.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig03_acf_block_selection(
    acf_train_info: dict[str, Any],
    acf_test_info: dict[str, Any],
    fig_dir: Path,
) -> Path:
    fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.2))
    lags = np.arange(len(acf_train_info["acf_values"]))

    for ax, info, title_str in [
        (axes[0], acf_train_info, "(a) ACF phần dư ngoài mẫu trên Train (5-fold CV)"),
        (axes[1], acf_test_info, "(b) ACF phần dư dự báo trên Test (2024–2025)"),
    ]:
        vals = np.asarray(info["acf_values"])
        bound = info["ci_bound"]
        ax.bar(lags[1:], vals[1:], width=0.55, color="#2c7fb8", alpha=0.85, label="ACF phần dư")
        ax.axhline(bound, color="#d95f02", linestyle="--", linewidth=1.2, label=_vn(f"Ngưỡng ±1,96/√N (±{bound:.3f})"))
        ax.axhline(-bound, color="#d95f02", linestyle="--", linewidth=1.2)
        ax.axhline(0.0, color="black", linewidth=0.7)
        ax.axvline(
            info["selected_block_length"],
            color="#2ca25f",
            linestyle="-.",
            linewidth=1.6,
            label=f"Độ dài khối chọn L = {info['selected_block_length']} ngày",
        )
        ax.set_title(title_str, fontweight="bold")
        ax.set_xlabel("Độ trễ k (ngày)")
        ax.set_ylabel("Hệ số tự tương quan ACF(k)")
        ax.set_xlim(0, len(lags) - 0.5)
        ax.legend(loc="upper right", frameon=True, fontsize=8.8)
        ax.grid(alpha=0.25, linestyle=":")
        _apply_vn_ticks(ax, y=True)

    fig.tight_layout()
    out = fig_dir / "fig03_acf_block_selection.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig04_conformal_90pi_monsoon(
    conf_summary_df: pd.DataFrame,
    conf_pred_df: pd.DataFrame,
    fig_dir: Path,
) -> Path:
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.6), gridspec_kw={"width_ratios": [1.58, 1.0]})

    sub = conf_pred_df.loc[
        (conf_pred_df["target_date"] >= pd.Timestamp("2024-07-01"))
        & (conf_pred_df["target_date"] <= pd.Timestamp("2024-12-31"))
    ].copy()
    ax = axes[0]
    ax.fill_between(
        sub["target_date"],
        sub["pi90_lower"],
        sub["pi90_upper"],
        color="#a6bddb",
        alpha=0.45,
        label="Dải dự báo Split Conformal 90%",
    )
    ax.plot(sub["target_date"], sub["y_pred_conformal_center"], color="#045a8d", linewidth=1.4, label="Dự báo trung tâm (XGBoost)")
    in_mask = sub["covered_90"].to_numpy(dtype=bool)
    ax.scatter(sub.loc[in_mask, "target_date"], sub.loc[in_mask, "y_true"], s=14, color="#238b45", alpha=0.82, label="Quan trắc trong khoảng")
    ax.scatter(sub.loc[~in_mask, "target_date"], sub.loc[~in_mask, "y_true"], s=26, marker="x", color="#cb181d", linewidths=1.4, label="Quan trắc vượt khoảng")
    ax.axvspan(pd.Timestamp("2024-09-01"), pd.Timestamp("2024-12-31"), color="#fee0d2", alpha=0.25)
    ax.axvline(pd.Timestamp("2024-09-01"), color="#cb181d", linestyle=":", linewidth=1.3)
    ax.set_title("(a) Dải dự báo 90% qua chuyển tiếp mùa khô → mùa mưa bão 2024", fontweight="bold")
    ax.set_xlabel("Ngày mục tiêu (07/2024 – 12/2024)")
    ax.set_ylabel("Bức xạ mặt đất (kWh/m²/ngày)")
    ax.legend(loc="lower left", ncol=2, frameon=True, fontsize=8.5)
    ax.grid(alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax, y=True)

    ax2 = axes[1]
    regimes = ["Toàn tập\n(N=731)", "Mùa khô\nTh.1–8", "Mùa mưa bão\nTh.9–12"]
    covs = conf_summary_df["Empirical_Coverage_pct"].to_numpy()
    bars = ax2.bar(regimes, covs, color=["#2b8cbe", "#41ab5d", "#ef6548"], width=0.52, edgecolor="black", linewidth=0.7)
    ax2.axhline(90.0, color="#b30000", linestyle="--", linewidth=1.4, label="Mức danh định 90%")
    for b, v, w in zip(bars, covs, conf_summary_df["MPIW_kWh_m2_day"]):
        ax2.text(
            b.get_x() + b.get_width() / 2.0,
            v + 1.1,
            _vn(f"{v:.1f}%\n(Rộng {w:.2f})"),
            ha="center",
            va="bottom",
            fontsize=9.0,
            fontweight="bold",
        )
    ax2.set_ylim(65, 104)
    ax2.set_ylabel("Độ phủ thực nghiệm PICP (%)")
    ax2.set_title("(b) Độ phủ thực nghiệm theo mùa", fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, fontsize=8.8)
    ax2.grid(axis="y", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax2, y=True)

    fig.tight_layout()
    out = fig_dir / "fig04_conformal_90pi_monsoon.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig05_shap_beeswarm(
    shap_ens: np.ndarray,
    X_test: pd.DataFrame,
    feat_df: pd.DataFrame,
    fig_dir: Path,
    top_k: int = 15,
) -> Path:
    top_feats = feat_df["feature"].iloc[:top_k].tolist()[::-1]
    fig, ax = plt.subplots(figsize=(10.4, 5.8))
    rng = np.random.default_rng(42)
    cmap = plt.get_cmap("coolwarm")

    for row_idx, fname in enumerate(top_feats):
        col_idx = list(X_test.columns).index(fname)
        sv = shap_ens[:, col_idx]
        fv = X_test[fname].to_numpy(dtype=float)
        lo, hi = np.percentile(fv, 2), np.percentile(fv, 98)
        denom = (hi - lo) if (hi - lo) > 1e-9 else 1.0
        fv_norm = np.clip((fv - lo) / denom, 0.0, 1.0)
        jitter = rng.normal(0.0, 0.13, size=len(sv))
        jitter = np.clip(jitter, -0.32, 0.32)
        ax.scatter(
            sv,
            np.full_like(sv, row_idx, dtype=float) + jitter,
            c=cmap(fv_norm),
            s=12,
            alpha=0.78,
            edgecolors="none",
        )

    ax.axvline(0.0, color="black", linestyle="--", linewidth=0.95)
    ax.set_yticks(np.arange(top_k))
    ax.set_yticklabels(top_feats, fontsize=10.0)
    ax.set_xlabel("Đóng góp biên TreeSHAP lên dự báo bức xạ ngày t+1 (kWh/m²/ngày)")
    ax.set_title("Phân bố tác động biên SHAP của 15 đặc trưng hàng đầu (Tập Test N = 731)", fontweight="bold")
    ax.grid(axis="x", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax, x=True)

    sm = plt.cm.ScalarMappable(cmap=cmap, norm=plt.Normalize(vmin=0, vmax=1))
    sm.set_array([])
    cbar = fig.colorbar(sm, ax=ax, pad=0.02, aspect=28)
    cbar.set_ticks([0.0, 0.5, 1.0])
    cbar.set_ticklabels(["Thấp (P2)", "Trung bình", "Cao (P98)"])
    cbar.set_label("Giá trị đặc trưng chuẩn hóa")

    fig.tight_layout()
    out = fig_dir / "fig05_shap_beeswarm.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig06_shap_dependence_physics(
    shap_ens: np.ndarray,
    X_test: pd.DataFrame,
    phys_df: pd.DataFrame,
    fig_dir: Path,
) -> Path:
    fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.5))
    cols = list(X_test.columns)

    idx_toa = cols.index("TOA_SW_DWN_next")
    rho_toa = float(phys_df.loc[phys_df["feature"] == "TOA_SW_DWN_next", "xgb_spearman_rho"].iloc[0])
    sc1 = axes[0].scatter(
        X_test["TOA_SW_DWN_next"],
        shap_ens[:, idx_toa],
        c=X_test["KT_t"],
        cmap="viridis",
        s=19,
        alpha=0.82,
    )
    axes[0].axhline(0.0, color="gray", linestyle="--", linewidth=0.85)
    axes[0].set_title(_vn(f"(a) Phụ thuộc SHAP của TOA_SW_DWN_next (ρ_s = {rho_toa:+.3f})"), fontweight="bold")
    axes[0].set_xlabel("Bức xạ đỉnh khí quyển ngày t+1 (kWh/m²/ngày)")
    axes[0].set_ylabel("Giá trị SHAP (kWh/m²/ngày)")
    axes[0].grid(alpha=0.25, linestyle=":")
    _apply_vn_ticks(axes[0], x=True, y=True)
    cb1 = fig.colorbar(sc1, ax=axes[0], pad=0.02)
    cb1.set_label("Chỉ số quang đãng K_t")

    idx_cld = cols.index("CLOUD_AMT_t")
    rho_cld = float(phys_df.loc[phys_df["feature"] == "CLOUD_AMT_t", "xgb_spearman_rho"].iloc[0])
    sc2 = axes[1].scatter(
        X_test["CLOUD_AMT_t"],
        shap_ens[:, idx_cld],
        c=X_test["RH2M_t"],
        cmap="plasma",
        s=19,
        alpha=0.82,
    )
    axes[1].axhline(0.0, color="gray", linestyle="--", linewidth=0.85)
    axes[1].set_title(_vn(f"(b) Phụ thuộc SHAP của CLOUD_AMT_t (ρ_s = {rho_cld:+.3f})"), fontweight="bold")
    axes[1].set_xlabel("Độ che phủ mây ngày t (%)")
    axes[1].set_ylabel("Giá trị SHAP (kWh/m²/ngày)")
    axes[1].grid(alpha=0.25, linestyle=":")
    _apply_vn_ticks(axes[1], x=True, y=True)
    cb2 = fig.colorbar(sc2, ax=axes[1], pad=0.02)
    cb2.set_label("Độ ẩm tương đối ngày t (%)")

    fig.tight_layout()
    out = fig_dir / "fig06_shap_dependence_physics.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig07_shap_stability_and_groups(
    feat_df: pd.DataFrame,
    group_df: pd.DataFrame,
    stability_summary: dict[str, float],
    fig_dir: Path,
) -> Path:
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.9), gridspec_kw={"width_ratios": [1.35, 1.0]})

    top12 = feat_df.iloc[:12].copy().iloc[::-1]
    y = np.arange(len(top12))
    h = 0.36
    ax = axes[0]
    ax.barh(
        y + h / 2,
        top12["xgb_mean_abs_shap"],
        xerr=top12["xgb_sd_abs_shap"],
        height=h,
        color="#d95f02",
        alpha=0.88,
        capsize=2.5,
        label="XGBoost (Mean ± SD, 5 seeds)",
    )
    ax.barh(
        y - h / 2,
        top12["rf_mean_abs_shap"],
        xerr=top12["rf_sd_abs_shap"],
        height=h,
        color="#1b9e77",
        alpha=0.88,
        capsize=2.5,
        label="Random Forest (Mean ± SD, 5 seeds)",
    )
    ax.set_yticks(y)
    ax.set_yticklabels(top12["feature"])
    ax.set_xlabel("Trung bình |SHAP| trên tập Test (kWh/m²/ngày)")
    rho_xr = stability_summary["xgb_vs_rf_spearman_rho"]
    rho_xs = stability_summary["xgb_pairwise_seed_spearman_mean"]
    ax.set_title(
        _vn(f"(a) Độ ổn định 5 seeds (ρ={rho_xs:.3f}) & giữa 2 mô hình (ρ_s={rho_xr:.3f})"),
        fontweight="bold",
    )
    ax.legend(loc="lower right", frameon=True, fontsize=8.8)
    ax.grid(axis="x", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax, x=True)

    ax2 = axes[1]
    g = group_df.copy().iloc[::-1]
    yg = np.arange(len(g))
    ax2.barh(yg + h / 2, g["xgb_share_pct"], height=h, color="#d95f02", alpha=0.88, label="XGBoost (%)")
    ax2.barh(yg - h / 2, g["rf_share_pct"], height=h, color="#1b9e77", alpha=0.88, label="Random Forest (%)")
    for idx_i, (_, r) in enumerate(g.iterrows()):
        ax2.text(r["xgb_share_pct"] + 0.8, idx_i + h / 2, _vn(f"{r['xgb_share_pct']:.1f}%"), va="center", fontsize=8.8)
        ax2.text(r["rf_share_pct"] + 0.8, idx_i - h / 2, _vn(f"{r['rf_share_pct']:.1f}%"), va="center", fontsize=8.8)
    ax2.set_yticks(yg)
    ax2.set_yticklabels(g["group"])
    ax2.set_xlim(0, float(max(g["xgb_share_pct"].max(), g["rf_share_pct"].max())) * 1.24)
    ax2.set_xlabel("Tỷ trọng đóng góp |Φ| cộng gộp (%)")
    ax2.set_title("(b) Đóng góp theo 4 cụm biến vật lý", fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, fontsize=8.8)
    ax2.grid(axis="x", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax2, x=True)

    fig.tight_layout()
    out = fig_dir / "fig07_shap_stability_and_groups.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_fig08_stress_extreme_and_hue(
    extreme_df: pd.DataFrame,
    hue_df: pd.DataFrame,
    fig_dir: Path,
) -> Path:
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.6))

    ax = axes[0]
    pivot_ext = extreme_df.pivot(index="Model", columns="Regime", values="RMSE")
    models_order = [m for m in ["Smart Persistence", "Ridge", "Random Forest", "XGBoost"] if m in pivot_ext.index]
    pivot_ext = pivot_ext.loc[models_order]
    x = np.arange(len(models_order))
    w = 0.35
    col_norm = [c for c in pivot_ext.columns if "bình thường" in c][0]
    col_ext = [c for c in pivot_ext.columns if "cực đoan" in c][0]
    b1 = ax.bar(x - w / 2, pivot_ext[col_norm], width=w, color="#3182bd", label=col_norm, edgecolor="black", linewidth=0.6)
    b2 = ax.bar(x + w / 2, pivot_ext[col_ext], width=w, color="#de2d26", label=col_ext, edgecolor="black", linewidth=0.6)
    for bars in (b1, b2):
        for bar in bars:
            v = bar.get_height()
            ax.text(bar.get_x() + bar.get_width() / 2, v + 0.025, _vn(f"{v:.2f}"), ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(models_order, rotation=10)
    ax.set_ylabel("RMSE (kWh/m²/ngày)")
    ax.set_ylim(0, float(pivot_ext.to_numpy().max()) * 1.28)
    ax.set_title("(a) Nhóm 5% ngày mưa/mây cực đoan tại Đà Nẵng", fontweight="bold")
    ax.legend(loc="upper left", frameon=True, fontsize=8.6)
    ax.grid(axis="y", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax, y=True)

    ax2 = axes[1]
    xh = np.arange(len(hue_df))
    colors_h = ["#7f8c8d", "#95a5a6", "#2980b9", "#8e44ad", "#27ae60", "#d35400"][: len(hue_df)]
    bars_h = ax2.bar(xh, hue_df["RMSE"], width=0.55, color=colors_h, edgecolor="black", linewidth=0.6)
    for bar, ss in zip(bars_h, hue_df["SS_smart"]):
        v = bar.get_height()
        ax2.text(
            bar.get_x() + bar.get_width() / 2,
            v + 0.025,
            _vn(f"{v:.3f}\n({ss*100:+.1f}%)"),
            ha="center",
            va="bottom",
            fontsize=8.5,
            fontweight="bold",
        )
    ax2.set_xticks(xh)
    ax2.set_xticklabels(hue_df["Model_Display"], rotation=14, ha="right")
    ax2.set_ylabel("RMSE tại ô lưới Huế (kWh/m²/ngày)")
    ax2.set_ylim(0, float(hue_df["RMSE"].max()) * 1.26)
    ax2.set_title("(b) Chuyển giao Zero-shot sang ô lưới TP. Huế", fontweight="bold")
    ax2.grid(axis="y", alpha=0.25, linestyle=":")
    _apply_vn_ticks(ax2, y=True)

    fig.tight_layout()
    out = fig_dir / "fig08_stress_extreme_and_hue.png"
    fig.savefig(out, bbox_inches="tight")
    plt.close(fig)
    return out
