"""Generate structured, Vietnamese-annotated Jupyter Notebook `DA10_Solar_Forecasting_DaNang.ipynb`."""

from __future__ import annotations

from pathlib import Path
import nbformat as nbf


def create_notebook(out_path: Path) -> None:
    nb = nbf.v4.new_notebook()
    nb.metadata["kernelspec"] = {
        "display_name": "Python 3 (.venv_da10)",
        "language": "python",
        "name": "python3",
    }
    nb.metadata["language_info"] = {"name": "python", "version": "3.11.9"}

    cells = []

    # Title + Google Colab Guide
    cells.append(
        nbf.v4.new_markdown_cell(
            """# DỰ ÁN 10 (`DA10`): ĐÁNH GIÁ ĐỐI CHỨNG CÁC MÔ HÌNH HỌC MÁY CÓ GIẢI THÍCH (SHAP) TRONG DỰ BÁO TRƯỚC MỘT NGÀY BỨC XẠ MẶT TRỜI TOÀN PHẦN MẶT ĐẤT CHO Ô LƯỚI NASA POWER BAO THÀNH PHỐ ĐÀ NẴNG GIAI ĐOẠN 2015–2025

- **Học phần:** Phương pháp Nghiên cứu Khoa học trong Khoa học Tự nhiên
- **Sinh viên thực hiện:** Nguyễn Hữu Lộc — **MSSV:** `3120225083` — **Lớp:** `25CNTT3` (Ngành Công nghệ thông tin)
- **Trường:** Trường Đại học Sư phạm – Đại học Đà Nẵng | **Giảng viên hướng dẫn & chấm thi:** PGS.TS. Trần Văn Hưng

---

### Hướng dẫn chạy tái lập trên Máy cục bộ (`.venv_da10`) và trên Google Colab
1. **Chạy cục bộ chuẩn Python 3.11:**
   ```bash
   py -3.11 -m venv .venv_da10
   .venv_da10\\Scripts\\pip install -r requirements.txt
   .venv_da10\\Scripts\\pytest tests/test_no_leakage.py -v
   ```
   Sau đó mở Notebook này và chọn `Run All` (hoặc chạy tự động qua `jupyter nbconvert --to notebook --execute`).
2. **Chạy trực tiếp trên Google Colab:**
   - Tải thư mục dự án lên Google Drive hoặc clone từ GitHub cá nhân của sinh viên, mở file `notebooks/DA10_Solar_Forecasting_DaNang.ipynb` bằng **Google Colab**, sau đó bấm **`Runtime -> Run all`**.
   - Ô mã **Cell 1** bên dưới tự động nhận diện môi trường Google Colab, cài đặt các gói cần thiết (`xgboost`, `shap`, `statsmodels`) và tự động tải dữ liệu gốc từ NASA POWER API v2.10.5 nếu chưa có sẵn trong thư mục làm việc."""
        )
    )

    # Cell 1: Environment & Colab Bootstrap
    cells.append(
        nbf.v4.new_markdown_cell(
            "## Cell 1 — Thiết lập môi trường tái lập, cố định hạt giống và nhận diện Google Colab"
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 1: Khởi tạo môi trường, đường dẫn gốc dự án và kiểm tra tương thích Google Colab
import json
import subprocess
import sys
import warnings
from pathlib import Path

warnings.filterwarnings("ignore", category=UserWarning)

IN_COLAB = "google.colab" in sys.modules
if IN_COLAB:
    # Google Colab nâng lên Python 3.13 / NumPy 2.x nên cần shap>=0.47.0 (khởi động lại Runtime nếu vừa nâng gói C-extension)
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "xgboost==2.1.2", "shap>=0.47.0", "statsmodels>=0.14.4", "psutil"])

# Xác định thư mục gốc của kho mã nguồn DA10
cwd = Path.cwd().resolve()
PROJECT_ROOT = cwd.parent if cwd.name == "notebooks" else cwd
if (PROJECT_ROOT / "da10_solar_danang").exists():
    PROJECT_ROOT = PROJECT_ROOT / "da10_solar_danang"
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import numpy as np
import pandas as pd
from IPython.display import Image, Markdown, display

# Nếu chạy độc lập trên Colab mà chưa tải sẵn file thô thì gọi script tải trực tiếp từ NASA POWER API v2.10.5
raw_dn_csv = PROJECT_ROOT / "data" / "raw" / "nasa_power_danang_20150101_20251231.csv"
if not raw_dn_csv.exists():
    from src.download_nasa_power import main as download_nasa_main
    download_nasa_main()

print(f"Python version : {sys.version.split()[0]}")
print(f"Project root   : {PROJECT_ROOT}")
print(f"Raw data ready : {raw_dn_csv.exists()}")"""
        )
    )

    # Cell 2: Raw Metadata Header & Descriptive Stats
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 2 — Kiểm tra siêu dữ liệu gốc NASA POWER (`CERES SYN1deg` + `MERRA-2`) & Thống kê mô tả
Đọc trực tiếp khối `header` JSON nguyên bản từ API `v2.10.5` để xác minh nguồn vật lý (`SYN1DEG` $1^\\circ \\times 1^\\circ$ cho bức xạ/mây và `MERRA2` $0,5^\\circ \\times 0,625^\\circ$ cho khí tượng cận bề mặt), chuẩn giờ `LST` và kiểm tra giá trị khuyết (`-999.0`)."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 2: Đọc header JSON gốc và lập bảng thống kê mô tả 11 biến giai đoạn 2015–2025 (4.018 ngày)
from src.features import load_raw_daily_csv
from src.run_experiment import compute_descriptive_table

header_path = PROJECT_ROOT / "data" / "raw" / "nasa_power_danang_20150101_20251231_header.json"
header_info = json.loads(header_path.read_text(encoding="utf-8"))
print("=== NASA POWER HEADER METADATA (ĐÀ NẴNG) ===")
print(json.dumps(header_info["header"], indent=2, ensure_ascii=False))
print("Tọa độ ô lưới trả về [lon, lat, elev_m]:", header_info["geometry"]["coordinates"])

danang_raw = load_raw_daily_csv(PROJECT_ROOT / "data" / "raw" / "nasa_power_danang_20150101_20251231.csv")
hue_raw = load_raw_daily_csv(PROJECT_ROOT / "data" / "raw" / "nasa_power_hue_20240101_20251231.csv")

desc_df = compute_descriptive_table(danang_raw)
display(desc_df.round(3))"""
        )
    )

    # Cell 3: Feature Engineering & Leakage Audit
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 3 — Thiết kế 30 đặc trưng nhân quả thời gian & Kiểm chứng 0% rò rỉ dữ liệu
- Mỗi mẫu học máy được định danh bởi `(feature_date = t, target_date = t + 1)`.
- Chỉ cho phép 3 biến hình học thiên văn tất định tại `t + 1`: `TOA_SW_DWN_next`, `sin_DOY_next`, `cos_DOY_next`.
- Loại bỏ hoàn toàn dòng `feature_date = 2023-12-31` khỏi tập `Train` vì mục tiêu dự báo của nó thuộc năm `2024` (`2024-01-01`)."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 3: Tạo bảng học có giám sát, tách tập theo target_date và chạy pytest chống rò rỉ
from src.features import ALLOWED_NEXT_DAY_COLS, FEATURE_COLS, FEATURE_GROUPS, build_supervised_table, split_train_test

danang_sup = build_supervised_table(danang_raw)
train_df, test_df = split_train_test(danang_sup)
hue_sup = build_supervised_table(hue_raw)

print(f"Tổng số đặc trưng khóa cứng : {len(FEATURE_COLS)} biến (4 cụm vật lý)")
print(f"Biến ngày t+1 được phép     : {ALLOWED_NEXT_DAY_COLS}")
print(f"Tập Train (2015–2023)       : {len(train_df)} mẫu | target_date: {train_df['target_date'].min().date()} -> {train_df['target_date'].max().date()}")
print(f"Tập Test độc lập (2024–2025): {len(test_df)} mẫu  | target_date: {test_df['target_date'].min().date()} -> {test_df['target_date'].max().date()}")
print(f"Ô lưới Huế Zero-shot        : {len(hue_sup)} mẫu  | target_date: {hue_sup['target_date'].min().date()} -> {hue_sup['target_date'].max().date()}")

# Thực thi trực tiếp bộ unit test chống rò rỉ dữ liệu
import os as _os
_pytest_env = _os.environ.copy()
_pytest_env["PYTHONIOENCODING"] = "utf-8"
pytest_res = subprocess.run(
    [sys.executable, "-m", "pytest", str(PROJECT_ROOT / "tests" / "test_no_leakage.py"), "-v"],
    cwd=str(PROJECT_ROOT),
    env=_pytest_env,
    capture_output=True,
    text=True,
    encoding="utf-8",
    errors="replace",
)
print(pytest_res.stdout)
assert pytest_res.returncode == 0, "Kiểm thử chống rò rỉ thất bại!" """
        )
    )

    # Cell 4: Full Pre-Registered Experiment Execution
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 4 — Thực thi quy trình đối chứng 5 Seeds, Tinh chỉnh công bằng (`n_iter=20`) & Xuất kết quả
Thực thi hàm `run_full_pipeline()` đã khóa cứng theo `prereg/PreRegistration_DA10.md`:
1. Kiểm định chéo `TimeSeriesSplit(n_splits=5, gap=1)` cùng ngân sách `n_iter=20` cho `Ridge`, `Random Forest`, `XGBoost` và ghi toàn bộ lịch sử chạy (bao gồm cả 3 phép thử biên cấu hình lỗi `status='failed'`) vào `results/benchmark_all_runs.csv`.
2. Chọn độ dài khối Moving Block Bootstrap $L$ từ hàm tự tương quan phần dư ngoài mẫu (Train OOF ACF).
3. Huấn luyện lại trên toàn bộ Train `2015–2023` với `5 seeds = [42, 123, 456, 789, 2026]` và đánh giá tập `Test (N = 731)` **đúng 1 lần**."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 4: Thực thi toàn bộ thực nghiệm đối chứng và lưu trọn bộ bảng CSV + hình 300 DPI
from src.run_experiment import run_full_pipeline

pipeline_outputs = run_full_pipeline(PROJECT_ROOT)
bench_logs_df = pd.read_csv(PROJECT_ROOT / "results" / "benchmark_all_runs.csv")
print(f"Tổng số bản ghi trong benchmark_all_runs.csv: {len(bench_logs_df)} (Số lần lỗi biên được bắt giữ: {(bench_logs_df['status'] == 'failed').sum()})")
display(bench_logs_df.head(8))"""
        )
    )

    # Cell 5: Main Test Metrics & Seed Stability
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 5 — Kết quả chính trên tập Test độc lập 2024–2025 (`Skill Score`, `RMSE` & 95% Block Bootstrap CI)
Hiển thị bảng so sánh 6 mô hình kèm khoảng tin cậy 95% Moving Block Bootstrap (`B = 1.000`) và độ ổn định qua 5 hạt giống ngẫu nhiên."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 5: Bảng chỉ số dự báo trên tập Test (N = 731) và độ ổn định qua 5 seeds
main_metrics_df = pd.read_csv(PROJECT_ROOT / "results" / "test_main_metrics.csv")
seed_stab_df = pd.read_csv(PROJECT_ROOT / "results" / "seed_stability_metrics.csv")

cols_show = ["Model_Display", "RMSE", "RMSE_ci_low", "RMSE_ci_high", "MAE", "nRMSE_pct", "MBE", "R2", "SS_clim", "SS_smart", "SS_smart_ci_low", "SS_smart_ci_high"]
display(main_metrics_df[cols_show].round(4))
print("=== Độ ổn định qua 5 hạt giống ngẫu nhiên [42, 123, 456, 789, 2026] ===")
display(seed_stab_df.round(5))

display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig01_climatology_and_split.png"), width=900))
display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig02_model_benchmark_ci.png"), width=900))"""
        )
    )

    # Cell 6: ACF Block Length & DM-HAC-HLN + Wilcoxon + Holm
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 6 — Chọn độ dài khối từ ACF & Kiểm định thống kê `DM-HAC-HLN` + `Wilcoxon` hiệu chỉnh `Holm`
Đối chiếu trực tiếp kết quả thực nghiệm với hai giả thuyết đã đăng ký trước $H_{1a}$ (`XGBoost` vs `Smart Persistence`) và $H_{1b}$ (`XGBoost` vs `Ridge`, ngưỡng $X = 5,0\\%$)."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 6: Chẩn đoán ACF phần dư và bảng kiểm định Diebold-Mariano HAC-HLN + Holm-Bonferroni
acf_diag = json.loads((PROJECT_ROOT / "results" / "acf_diagnostics.json").read_text(encoding="utf-8"))
print("Chẩn đoán ACF phần dư Train OOF:", {k: acf_diag["train_oof_acf"][k] for k in ["n_obs", "ci_bound", "k_acf_first_insig", "selected_block_length"]})

stat_df = pd.read_csv(PROJECT_ROOT / "results" / "statistical_tests_dm_holm.csv")
stat_cols = [
    "Comparison", "RMSE_1", "RMSE_2", "RMSE_Reduction_pct",
    "dm_hln_stat", "dm_hln_p_one_sided", "dm_hln_p_one_sided_holm",
    "dm_hln_p_two_sided", "dm_hln_p_two_sided_holm",
    "wilcoxon_p_two_sided_holm",
]
display(stat_df[stat_cols].round(5))
display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig03_acf_block_selection.png"), width=880))"""
        )
    )

    # Cell 7: Split Conformal Prediction & Seasonal Monsoon Asymmetry
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 7 — Định lượng bất định bằng Split Conformal Prediction (90% PI) & Dị thường mùa mưa bão ($H_{2b}$)
Đánh giá độ phủ thực nghiệm (`PICP`) và độ rộng khoảng dự báo (`MPIW`) trên toàn tập Test và phân tách giữa mùa khô (tháng 1–8) với mùa mưa bão Đà Nẵng (tháng 9–12)."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 7: Kết quả Split Conformal 90% PI và phân tích chênh lệch mùa mưa bão (Tháng 9–12) vs mùa khô (Tháng 1–8)
conf_df = pd.read_csv(PROJECT_ROOT / "results" / "conformal_90pi_results.csv")
seas_df = pd.read_csv(PROJECT_ROOT / "results" / "seasonal_monsoon_analysis.csv")
seas_json = json.loads((PROJECT_ROOT / "results" / "seasonal_monsoon_analysis.json").read_text(encoding="utf-8"))

print("=== Bảng khoảng dự báo phi tham số Split Conformal 90% ===")
display(conf_df.round(3))

print("=== Bảng so sánh sai số Mùa khô vs. Mùa mưa bão Đà Nẵng ===")
display(seas_df.round(4))
print(f"Hiệu số ΔnRMSE (Mưa - Khô) = {seas_json['delta_nRMSE_pct']:+.2f}% | 95% Block Bootstrap CI = {seas_json['delta_nRMSE_ci95']}")

display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig04_conformal_90pi_monsoon.png"), width=900))"""
        )
    )

    # Cell 8: SHAP Explainability, Stability & Correlated Feature Clusters
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 8 — Giải thích mô hình bằng `TreeSHAP`, Độ ổn định thứ hạng & Cụm biến tương quan ($H_{2a}$)
> **Lưu ý phương pháp luận:** Giá trị SHAP giải thích hành vi toán học của mô hình dự báo dựa trên phân phối dữ liệu huấn luyện, **không tự nó chứng minh quan hệ nhân quả vật lý**."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 8: Phân tích TreeSHAP trên tập Test, độ ổn định qua 5 seeds và gom cụm biến đa cộng tuyến
shap_feat_df = pd.read_csv(PROJECT_ROOT / "results" / "shap_feature_importance.csv")
shap_grp_df = pd.read_csv(PROJECT_ROOT / "results" / "shap_group_importance.csv")
shap_phys_df = pd.read_csv(PROJECT_ROOT / "results" / "shap_physical_consistency.csv")
shap_stab = json.loads((PROJECT_ROOT / "results" / "shap_stability_summary.json").read_text(encoding="utf-8"))

print("Độ ổn định thứ hạng đặc trưng SHAP:", shap_stab)
print("\\n=== Top 12 đặc trưng theo Mean |SHAP| ===")
display(shap_feat_df.head(12).round(4))
print("\\n=== Đóng góp cộng gộp theo 4 cụm biến vật lý tương quan ===")
display(shap_grp_df.round(4))
print("\\n=== Kiểm chứng tính nhất quán dấu vật lý (Giả thuyết H2a) ===")
display(shap_phys_df.round(4))

display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig05_shap_beeswarm.png"), width=860))
display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig06_shap_dependence_physics.png"), width=880))
display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig07_shap_stability_and_groups.png"), width=900))"""
        )
    )

    # Cell 9: Out-of-Distribution Stress Tests & Computational Cost
    cells.append(
        nbf.v4.new_markdown_cell(
            """## Cell 9 — Chi phí tính toán, Phân tích 5% ngày mưa/mây cực đoan & Chuyển giao Zero-shot sang TP. Huế
Kiểm tra giới hạn khái quát hóa của mô hình ngoài điều kiện trung bình và lập bảng chi phí tính toán thực tế."""
        )
    )
    cells.append(
        nbf.v4.new_code_cell(
            """# Cell 9: Bảng chi phí tính toán, nhóm 5% ngày cực đoan tại Đà Nẵng và dự báo Zero-shot tại ô lưới Huế
cost_df = pd.read_csv(PROJECT_ROOT / "results" / "computational_cost.csv")
ext_df = pd.read_csv(PROJECT_ROOT / "results" / "extreme_5pct_analysis.csv")
hue_df = pd.read_csv(PROJECT_ROOT / "results" / "zeroshot_hue_transfer.csv")

print("=== Bảng chi phí tính toán thực tế ===")
display(cost_df.round(4))
print("\\n=== Phân tích sai số trên nhóm 5% ngày mưa/mây cực đoan tại Đà Nẵng ===")
display(ext_df[["Model", "Regime", "Mean_Obs_ALLSKY", "Mean_Precip_mm", "RMSE", "MAE", "nRMSE_pct", "MBE", "SS_smart"]].round(4))
print("\\n=== Kết quả chuyển giao không huấn luyện lại (Zero-shot) sang ô lưới TP. Huế (2024–2025) ===")
display(hue_df[["Model_Display", "N_days", "RMSE", "MAE", "nRMSE_pct", "MBE", "R2", "SS_clim", "SS_smart"]].round(4))

display(Image(filename=str(PROJECT_ROOT / "results" / "figures" / "fig08_stress_extreme_and_hue.png"), width=900))"""
        )
    )

    nb["cells"] = cells
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", encoding="utf-8") as f:
        nbf.write(nb, f)
    print(f"Wrote notebook to {out_path}")


if __name__ == "__main__":
    root = Path(__file__).resolve().parents[1]
    create_notebook(root / "notebooks" / "DA10_Solar_Forecasting_DaNang.ipynb")
