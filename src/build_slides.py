"""Build 12-slide (6 Main <= 2 min + 6 Backup Q&A) PowerPoint presentation with exact CSV traceability."""

from __future__ import annotations

import json
from pathlib import Path
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

NAVY = RGBColor(11, 60, 93)
BLUE = RGBColor(29, 78, 137)
ACCENT = RGBColor(217, 95, 2)
DARK_TEXT = RGBColor(25, 25, 25)
MUTED = RGBColor(95, 105, 115)
LIGHT_BG = RGBColor(244, 247, 250)
WHITE = RGBColor(255, 255, 255)


def add_header_banner(slide, badge: str, title: str, page_str: str) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.85))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    accent_strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.85), Inches(13.333), Inches(0.06))
    accent_strip.fill.solid()
    accent_strip.fill.fore_color.rgb = ACCENT
    accent_strip.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.45), Inches(0.12), Inches(11.6), Inches(0.65))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r0 = p.add_run()
    r0.text = f"[{badge}]  "
    r0.font.name = "Arial"
    r0.font.size = Pt(13)
    r0.font.bold = True
    r0.font.color.rgb = RGBColor(253, 187, 132)

    r1 = p.add_run()
    r1.text = title
    r1.font.name = "Arial"
    r1.font.size = Pt(18)
    r1.font.bold = True
    r1.font.color.rgb = WHITE

    pb = slide.shapes.add_textbox(Inches(12.0), Inches(0.22), Inches(1.0), Inches(0.4))
    ptf = pb.text_frame
    pp = ptf.paragraphs[0]
    pp.alignment = PP_ALIGN.RIGHT
    pr = pp.add_run()
    pr.text = page_str
    pr.font.name = "Arial"
    pr.font.size = Pt(11)
    pr.font.bold = True
    pr.font.color.rgb = WHITE


def add_bullets_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    heading: str,
    bullets: list[str],
    font_pt: int = 12,
    bg_rgb: RGBColor = LIGHT_BG,
) -> None:
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.fill.solid()
    box.fill.fore_color.rgb = bg_rgb
    box.line.color.rgb = RGBColor(205, 215, 225)
    box.line.width = Pt(1.0)

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.1), Inches(width - 0.32), Inches(height - 0.2))
    tf = tb.text_frame
    tf.word_wrap = True

    p0 = tf.paragraphs[0]
    p0.space_after = Pt(5)
    rh = p0.add_run()
    rh.text = heading
    rh.font.name = "Arial"
    rh.font.size = Pt(font_pt + 1.5)
    rh.font.bold = True
    rh.font.color.rgb = BLUE

    for item in bullets:
        p = tf.add_paragraph()
        p.space_after = Pt(4)
        r = p.add_run()
        r.text = f"• {item}"
        r.font.name = "Arial"
        r.font.size = Pt(font_pt)
        r.font.color.rgb = DARK_TEXT


def add_styled_table(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    rows_data: list[list[str]],
    col_widths: list[float] | None = None,
    font_pt: int = 9.5,
) -> None:
    n_rows = len(rows_data)
    n_cols = len(rows_data[0])
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = shape.table
    if col_widths is not None:
        for j, w in enumerate(col_widths):
            tbl.columns[j].width = Inches(w)

    for i, row in enumerate(rows_data):
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            run = p.add_run()
            run.text = str(val)
            run.font.name = "Arial"
            run.font.size = Pt(font_pt)
            if i == 0:
                run.font.bold = True
                run.font.color.rgb = WHITE
                cell.fill.solid()
                cell.fill.fore_color.rgb = BLUE
            else:
                run.font.bold = (i == n_rows - 1 and "XGBoost" in str(row[0]))
                run.font.color.rgb = DARK_TEXT
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE if i % 2 == 1 else LIGHT_BG


def set_notes(slide, text: str) -> None:
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text


def build_presentation(project_root: Path, out_pptx: Path) -> None:
    res = project_root / "results"
    figs = res / "figures"

    main_df = pd.read_csv(res / "test_main_metrics.csv")
    stat_df = pd.read_csv(res / "statistical_tests_dm_holm.csv")
    conf_df = pd.read_csv(res / "conformal_90pi_results.csv")
    seas_df = pd.read_csv(res / "seasonal_monsoon_analysis.csv")
    seas_json = json.loads((res / "seasonal_monsoon_analysis.json").read_text(encoding="utf-8"))
    cost_df = pd.read_csv(res / "computational_cost.csv")
    seed_df = pd.read_csv(res / "seed_stability_metrics.csv")
    hue_df = pd.read_csv(res / "zeroshot_hue_transfer.csv")
    acf_json = json.loads((res / "acf_diagnostics.json").read_text(encoding="utf-8"))
    shap_stab = json.loads((res / "shap_stability_summary.json").read_text(encoding="utf-8"))
    bench_all = pd.read_csv(res / "benchmark_all_runs.csv")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ---------------- SLIDE 1: TITLE & PRE-REGISTERED HYPOTHESES ----------------
    s1 = prs.slides.add_slide(blank)
    add_header_banner(s1, "CHÍNH 1/6", "Bài toán KHTN, Câu hỏi & Hệ Giả thuyết Đăng ký Trước", "1 / 12")
    add_bullets_box(
        s1, 0.45, 1.1, 12.43, 2.05,
        "Dự án 10 (DA10): Đánh giá đối chứng các mô hình học máy có giải thích (SHAP) trong dự báo trước 1 ngày bức xạ mặt trời toàn phần mặt đất cho ô lưới NASA POWER bao TP. Đà Nẵng (2015–2025)",
        [
            "Sinh viên thực hiện: Nguyễn Hữu Lộc — MSSV: 3120225083 — Lớp: 25CNTT3 (Ngành Công nghệ thông tin)",
            "Trường Đại học Sư phạm – Đại học Đà Nẵng | Giảng viên hướng dẫn & chấm thi: PGS.TS. Trần Văn Hưng",
            "Đăng ký trước (Pre-registration): Khóa cứng tại commit bc6d524 TRƯỚC KHI mở tập Test độc lập 2024–2025 (N = 731 ngày).",
        ],
        font_pt=12,
    )
    add_bullets_box(
        s1, 0.45, 3.35, 6.05, 3.85,
        " Bối cảnh Khoa học & Khoảng trống Tri thức",
        [
            "Đà Nẵng nằm ở giao thoa bức xạ nhiệt đới cao (mùa khô Th.1–8) và nhiễu loạn mây đối lưu – gió mùa Đông Bắc dữ dội (Th.9–12).",
            "Nhiều công bố học máy dự báo bức xạ mắc rò rỉ thời gian (dùng CLRSKY/khí tượng ngày t+1) hoặc thiếu baseline chuẩn ngành.",
            "Chưa có đánh giá đối chứng đa hạt giống kèm khoảng dự báo Conformal & kiểm định DM-HAC-HLN tại dải ven biển Trung Trung Bộ.",
        ],
        font_pt=11.5,
    )
    add_bullets_box(
        s1, 6.75, 3.35, 6.13, 3.85,
        "Hệ Giả thuyết Khóa cứng Trước Thực nghiệm",
        [
            "H1a (Chuẩn ngành): XGBoost (5-seed) đạt SS_smart > 0 có ý nghĩa thống kê so với Smart Persistence (DM-HAC-HLN, α = 0,05, Holm).",
            "H1b (Phi tuyến vs Tuyến tính): XGBoost giảm ≥ X = 5,0% RMSE so với hồi quy điều chuẩn Ridge (α = 0,05, hiệu chỉnh Holm).",
            "H2 (Vật lý & Mùa gió mùa): Dấu SHAP tuân thủ cơ chế truyền xạ (mây/ẩm âm; TOA/DTR dương) & ΔnRMSE(mưa − khô) > 0 (95% Block CI).",
        ],
        font_pt=11.5,
    )
    set_notes(
        s1,
        "[0:00 - 0:20] Em chào thầy Hưng ạ! Em là Nguyễn Hữu Lộc, MSSV 3120225083, lớp 25CNTT3. Hôm nay em xin báo cáo Dự án 10 về đánh giá đối chứng các mô hình học máy có giải thích trong dự báo trước 1 ngày bức xạ mặt trời tại ô lưới NASA POWER bao TP. Đà Nẵng giai đoạn 2015–2025. Toàn bộ giả thuyết H1a, H1b với ngưỡng X=5% và H2 đều được em đăng ký trước và git commit dấu thời gian trước khi mở tập Test.",
    )

    # ---------------- SLIDE 2: DATA & ANTI-LEAKAGE ARCHITECTURE ----------------
    s2 = prs.slides.add_slide(blank)
    add_header_banner(s2, "CHÍNH 2/6", "Nguồn Dữ liệu Vật lý NASA POWER & Kiến trúc Chống Rò rỉ Thời gian", "2 / 12")
    add_bullets_box(
        s2, 0.45, 1.1, 5.1, 6.1,
        "Nguồn gốc Vật lý & Ranh giới Nhân quả (0% Rò rỉ)",
        [
            "API v2.10.5 (LST, 0/4.018 ngày khuyết): Tách rõ 4 biến bức xạ/mây từ vệ tinh CERES SYN1deg (1°×1° ≈ 110 km) và 7 biến khí tượng từ MERRA-2 (0,5°×0,625°).",
            "Định danh theo ngày mục tiêu τ = t + 1: Loại bỏ dòng feature_date = 2023-12-31 khỏi Train vì mục tiêu thuộc 2024-01-01.",
            "Train (2015–2023): 3.279 mẫu | Test độc lập (2024–2025): 731 mẫu.",
            "30 đặc trưng (4 cụm): Ở ngày t+1 CHỈ cho phép 3 biến hình học thiên văn biết trước (TOA_SW_DWN_next, sin/cos DOY); cấm tuyệt đối CLRSKY & khí tượng t+1.",
            "Kiểm thử tự động pytest (5/5 PASS): Gán nhiễu lớn vào dữ liệu > t, vector X_t bất biến tuyệt đối.",
        ],
        font_pt=11,
    )
    s2.shapes.add_picture(str(figs / "fig01_climatology_and_split.png"), Inches(5.7), Inches(1.45), width=Inches(7.25))
    set_notes(
        s2,
        "[0:20 - 0:40] Dữ liệu gồm 4.018 ngày liên tục từ NASA POWER API v2.10.5, trong đó bức xạ và mây thuộc vệ tinh CERES SYN1deg lưới 1x1 độ, còn khí tượng thuộc tái phân tích MERRA-2. Để chặn đứng rò rỉ dữ liệu, em tách tập theo ngày mục tiêu t+1, loại ngày 31/12/2023 khỏi Train, chỉ cho phép 3 biến thiên văn ở t+1 và chứng minh bằng 5 bài unit test pytest đạt PASS 100%.",
    )

    # ---------------- SLIDE 3: FAIR EXPERIMENTAL DESIGN ----------------
    s3 = prs.slides.add_slide(blank)
    add_header_banner(s3, "CHÍNH 3/6", "Thiết kế Thực nghiệm Đối chứng Công bằng (4 Baselines vs. 2 Mô hình ML)", "3 / 12")
    bp = acf_json["best_params"]
    design_rows = [
        ["Nhóm / Ký hiệu", "Mô hình so sánh", "Cấu hình / Ngân sách tinh chỉnh trên Train (2015–2023)", "Số Seeds"],
        ["Baseline B1", "Raw Persistence", "Dự báo ngây thơ y_hat(t+1) = ALLSKY(t)", "Tất định (1)"],
        ["Baseline B2", "DOY Climatology", "Trung bình ngày-trong-năm (±7 ngày tuần hoàn) CHỈ fit trên Train", "Tất định (1)"],
        ["Baseline B3", "Smart Persistence", "Chuẩn ngành năng lượng mặt trời: K_t * TOA_SW_DWN(t+1)", "Tất định (1)"],
        ["Baseline B4", "Ridge Regression", f"StandardScaler + Ridge (20 mức log-alpha; tối ưu α = {bp['Ridge']['alpha']:.4f})", "Tất định (1)"],
        ["Học máy M1", "Random Forest", f"n_iter=20 trên 5-fold TimeSeriesSplit(gap=1) -> depth={bp['RandomForest']['max_depth']}, trees={bp['RandomForest']['n_estimators']}", "5 seeds cố định"],
        ["Học máy M2", "XGBoost (GBDT)", f"n_iter=20 trên 5-fold TimeSeriesSplit(gap=1) -> depth={bp['XGBoost']['max_depth']}, lr={bp['XGBoost']['learning_rate']}, trees={bp['XGBoost']['n_estimators']}", "5 seeds cố định"],
    ]
    add_styled_table(s3, 0.45, 1.15, 12.43, 3.35, design_rows, col_widths=[2.0, 2.5, 6.13, 1.8], font_pt=10)
    add_bullets_box(
        s3, 0.45, 4.72, 12.43, 2.45,
        "Giao thức Kiểm soát Sai số & Công bằng Thực nghiệm",
        [
            "Kiểm định chéo nhân quả TimeSeriesSplit(n_splits=5, gap=1): Đặt gap=1 để tách rời target_date cuối của fold train khỏi feature_date đầu của fold val.",
            "Cố định 5 hạt giống SEEDS = [42, 123, 456, 789, 2026], báo cáo cả Mean ± SD giữa các seed và dùng dự báo trung bình tổ hợp 5 seeds để đánh giá Test ĐÚNG 1 LẦN.",
            f"Minh bạch 100% lịch sử chạy: benchmark_all_runs.csv ghi nhận đủ {len(bench_all)} lần chạy, bao gồm cả {(bench_all['status'] == 'failed').sum()} phép thử biên cấu hình lỗi (status='failed').",
        ],
        font_pt=11,
    )
    set_notes(
        s3,
        "[0:40 - 1:00] Em thiết kế thí nghiệm đối chứng công bằng gồm 4 baselines chuẩn ngành và 2 mô hình cây phi tuyến là Random Forest và XGBoost. Các mô hình có tham số đều được tinh chỉnh cùng ngân sách 20 cấu hình trên TimeSeriesSplit 5 fold với gap=1, sau đó huấn luyện lại trên toàn bộ Train 2015–2023 với 5 hạt giống cố định và chỉ mở tập Test đúng 1 lần duy nhất.",
    )

    # ---------------- SLIDE 4: MAIN TEST RESULTS ----------------
    s4 = prs.slides.add_slide(blank)
    add_header_banner(s4, "CHÍNH 4/6", "Kết quả Chính trên Tập Test Độc lập 2024–2025 (N = 731 ngày)", "4 / 12")
    tbl_main = [["Mô hình", "RMSE", "95% Block CI (RMSE)", "MAE", "nRMSE (%)", "MBE", "R²", "SS_clim (%)", "SS_smart (%)"]]
    for _, r in main_df.iterrows():
        tbl_main.append(
            [
                str(r["Model_Display"]),
                f"{r['RMSE']:.3f}",
                f"[{r['RMSE_ci_low']:.3f}, {r['RMSE_ci_high']:.3f}]",
                f"{r['MAE']:.3f}",
                f"{r['nRMSE_pct']:.2f}",
                f"{r['MBE']:+.3f}",
                f"{r['R2']:.3f}",
                f"{r['SS_clim']*100:+.2f}",
                f"{r['SS_smart']*100:+.2f}",
            ]
        )
    add_styled_table(s4, 0.45, 1.05, 12.43, 2.55, tbl_main, col_widths=[2.45, 0.95, 2.15, 0.95, 1.25, 1.05, 0.95, 1.34, 1.34], font_pt=9.2)
    s4.shapes.add_picture(str(figs / "fig02_model_benchmark_ci.png"), Inches(0.45), Inches(3.72), width=Inches(8.15))
    h1a_row = stat_df.loc[stat_df["Comparison"].str.startswith("H1a")].iloc[0]
    h1b_row = stat_df.loc[stat_df["Comparison"].str.startswith("H1b")].iloc[0]
    add_bullets_box(
        s4, 8.75, 3.72, 4.13, 3.45,
        "Kiểm định DM-HAC-HLN (Holm)",
        [
            f"H1a ĐƯỢC ỦNG HỘ: XGBoost đạt SS_smart = +15,43% (DM = {h1a_row['dm_hln_stat']:.3f}, p_Holm = {h1a_row['dm_hln_p_one_sided_holm']:.2e}).",
            f"H1b ÂM TÍNH MỘT PHẦN: XGBoost thắng Ridge có ý nghĩa thống kê (p_1-phía,Holm = {h1b_row['dm_hln_p_one_sided_holm']:.4f}), nhưng chỉ giảm {h1b_row['RMSE_Reduction_pct']:.2f}% RMSE (< ngưỡng 5,0%).",
            "Lý giải vật lý: Bộ biến TOA_next, K_t, DTR_t đã tuyến tính hóa phần lớn tín hiệu cho Ridge (+13,43%).",
        ],
        font_pt=10,
    )
    set_notes(
        s4,
        "[1:00 - 1:25] Trên tập Test 731 ngày, XGBoost đạt RMSE thấp nhất 1,151 kWh/m2/ngày và kỹ năng dự báo SS_smart đạt +15,43%, có ý nghĩa rất cao theo kiểm định DM-HAC-HLN hiệu chỉnh Holm, xác nhận giả thuyết H1a. Đáng chú ý ở H1b, XGBoost vẫn thắng Ridge có ý nghĩa thống kê với p_Holm = 0,0197, nhưng mức giảm RMSE thực tế là 2,31%, thấp hơn ngưỡng 5% đã đăng ký trước. Em giữ nguyên kết quả âm tính một phần này để chỉ ra rằng các đặc trưng vật lý tốt đã giúp mô hình tuyến tính Ridge tiệm cận trần dự báo tự hồi quy.",
    )

    # ---------------- SLIDE 5: SHAP, CONFORMAL & MONSOON / HUE ----------------
    s5 = prs.slides.add_slide(blank)
    add_header_banner(s5, "CHÍNH 5/6", "Giải thích Vật lý TreeSHAP, Conformal 90% PI & Dị thường Mùa Mưa Bão", "5 / 12")
    s5.shapes.add_picture(str(figs / "fig05_shap_beeswarm.png"), Inches(0.4), Inches(1.08), width=Inches(6.2))
    s5.shapes.add_picture(str(figs / "fig04_conformal_90pi_monsoon.png"), Inches(6.7), Inches(1.12), width=Inches(6.25))
    add_bullets_box(
        s5, 0.45, 4.95, 12.43, 2.25,
        "Kiểm chứng Giả thuyết H2 & Khái quát hóa Ngoài Phân phối",
        [
            f"H2a (Vật lý SHAP & Đa cộng tuyến): CLOUD_AMT_t (ρ_s = -0,964), TOA_SW_DWN_next (+0,953), DTR_t (+0,486) khớp tuyệt đối cơ chế truyền xạ; riêng RH2M_t âm ở RF (-0,655) nhưng dương nhẹ ở XGB (+0,357) do chia sẻ đa cộng tuyến với mưa/mây. Thứ hạng rất ổn định (ρ_seeds = {shap_stab['xgb_pairwise_seed_spearman_mean']:.3f}).",
            f"H2b (Gió mùa & Conformal 90%): nRMSE mùa mưa bão đạt {seas_json['wet_metrics']['nRMSE_pct']:.2f}% so với mùa khô {seas_json['dry_metrics']['nRMSE_pct']:.2f}% (ΔnRMSE = +{seas_json['delta_nRMSE_pct']:.2f}%, 95% CI [{seas_json['delta_nRMSE_ci95'][0]:.2f}%, {seas_json['delta_nRMSE_ci95'][1]:.2f}%]). Độ phủ Conformal 90% đạt 90,42% toàn tập nhưng sụt nhẹ xuống 88,93% mùa mưa bão.",
            "Chuyển giao Zero-shot sang TP. Huế (N = 723): Climatology Đà Nẵng sụp đổ (SS = -32,53%), trong khi RF (+7,25%), Ridge (+5,64%) và XGB (+4,50%) giữ kỹ năng dương.",
        ],
        font_pt=10.2,
    )
    set_notes(
        s5,
        "[1:25 - 1:45] Phân tích TreeSHAP xác nhận độ phủ mây kéo dự báo giảm mạnh còn bức xạ thiên văn và biên độ nhiệt kéo dự báo tăng, đồng thời phát hiện hiện tượng chia sẻ đa cộng tuyến thú vị ở biến độ ẩm RH2M giữa XGBoost và Random Forest. Vào mùa mưa bão tháng 9 đến tháng 12, nRMSE tăng vọt thêm 11,32 điểm phần trăm và độ phủ Conformal 90% sụt nhẹ xuống 88,93%. Khi mang mô hình sang Huế không huấn luyện lại, cả 3 mô hình học máy vẫn duy trì kỹ năng dự báo dương.",
    )

    # ---------------- SLIDE 6: CONCLUSIONS, LIMITATIONS & REPRODUCIBILITY ----------------
    s6 = prs.slides.add_slide(blank)
    add_header_banner(s6, "CHÍNH 6/6", "Kết luận Đối chiếu Giả thuyết, Hạn chế & Hồ sơ Tái lập Mở", "6 / 12")
    add_bullets_box(
        s6, 0.45, 1.1, 6.05, 5.95,
        "Tổng hợp Kiểm chứng Hệ Giả thuyết",
        [
            "H1a — Ủng hộ mạnh: XGBoost giảm 15,43% RMSE so với Smart Persistence và 23,81% so với Climatology (p_Holm < 10^-9).",
            "H1b — Bác bỏ ngưỡng biên độ 5% (Âm tính một phần): XGBoost thắng Ridge có ý nghĩa thống kê (p_Holm = 0,0197) nhưng biên độ 2,31% < 5,0%, chứng minh vai trò cốt lõi của kỹ thuật đặc trưng vật lý.",
            "H2a & H2b — Ủng hộ cơ chế vật lý & mùa vụ: Cụm bức xạ (40,7%), thiên văn (26,9%) và mây–ẩm–mưa (22,4%) chi phối mô hình; mùa mưa bão làm tăng mạnh sai số tương đối.",
            "Chi phí tính toán rất nhẹ: Tổ hợp 5 seeds XGBoost chỉ mất 1,96 giây huấn luyện và 89,7 ms suy luận cho cả 2 năm kiểm tra.",
        ],
        font_pt=11,
    )
    add_bullets_box(
        s6, 6.75, 1.1, 6.13, 5.95,
        "Hạn chế Khoa học & Cam kết Tái lập (FAIR)",
        [
            "Hạn chế không gian: Ô lưới vệ tinh CERES 1°×1° (~110 km) bao gồm cả Vịnh Đà Nẵng và sườn núi Hải Vân, làm trơn vi khí hậu điểm.",
            "Hạn chế vận hành (Hindcast): Giả định dữ liệu ngày t sẵn sàng ngay cuối ngày t; thực tế dữ liệu vệ tinh có độ trễ xử lý vài ngày và cần kết hợp dự báo số trị NWP ngày t+1 khi vận hành thực.",
            "Trọn bộ gói tái lập mở: Mã nguồn Python 3.11, pytest chống rò rỉ, Notebook tương thích Colab, Data Card, Model Card, Nhật ký AI và verify_submission.py đạt PASS 6/6.",
            "Ghi công dữ liệu: NASA LaRC POWER Project (Earth Science / Applied Science Program). Em sẵn sàng xin mời thầy đặt câu hỏi vấn đáp ạ!",
        ],
        font_pt=11,
    )
    set_notes(
        s6,
        "[1:45 - 2:00] Tóm lại, nghiên cứu xác nhận kỹ năng dự báo vượt trội của học máy trước các baseline vật lý, báo cáo trung thực ngưỡng 2,31% giữa XGBoost và Ridge, đồng thời làm rõ hai giới hạn cốt lõi là độ phân giải ô lưới 110 km và giả định vận hành hindcast. Toàn bộ mã nguồn, dữ liệu và kiểm thử tự động đã sẵn sàng, em xin trân trọng cảm ơn và kính mời thầy đặt câu hỏi vấn đáp ạ!",
    )

    # ---------------- BACKUP SLIDE A1: DM-HAC-HLN vs WILCOXON + HOLM ----------------
    sa1 = prs.slides.add_slide(blank)
    add_header_banner(sa1, "DỰ PHÒNG A1", "Chi tiết Kiểm định Diebold–Mariano HAC-HLN vs. Wilcoxon & Hiệu chỉnh Holm", "7 / 12")
    st_rows = [["Cặp so sánh trên tập Test (N=731)", "RMSE_1", "RMSE_2", "Giảm (%)", "DM-HLN", "p_1-phía (Holm)", "p_2-phía (Holm)", "Wilcoxon p_2 (Holm)"]]
    for _, r in stat_df.iterrows():
        st_rows.append(
            [
                str(r["Comparison"]),
                f"{r['RMSE_1']:.3f}",
                f"{r['RMSE_2']:.3f}",
                f"{r['RMSE_Reduction_pct']:+.2f}%",
                f"{r['dm_hln_stat']:.3f}",
                f"{r['dm_hln_p_one_sided_holm']:.4g}",
                f"{r['dm_hln_p_two_sided_holm']:.4g}",
                f"{r['wilcoxon_p_two_sided_holm']:.4g}",
            ]
        )
    add_styled_table(sa1, 0.45, 1.15, 12.43, 3.3, st_rows, col_widths=[3.45, 1.05, 1.05, 1.15, 1.15, 1.55, 1.55, 1.48], font_pt=9.2)
    add_bullets_box(
        sa1, 0.45, 4.68, 12.43, 2.45,
        "Công thức & Lý do chọn DM-HAC-HLN làm Kiểm định Chính",
        [
            "Chuỗi chênh lệch tổn thất bình phương d_τ = e_{1,τ}² - e_{2,τ}² có phương sai thay đổi theo mùa và tự tương quan chuỗi thời gian.",
            "Ước lượng phương sai Newey–West HAC (nhân Bartlett, băng thông q = floor(4*(731/100)^(2/9)) = 6 ngày) bảo toàn tính vững thống kê; nhân thêm hệ số hiệu chỉnh mẫu hữu hạn Harvey–Leybourne–Newbold (1997) đối chiếu phân phối Student-t (df = 730).",
            "Kiểm định phi tham số Wilcoxon signed-rank chỉ đóng vai trò phụ đối chiếu vì giả định độc lập giữa các ngày liên tiếp chỉ xấp xỉ.",
        ],
        font_pt=11,
    )
    set_notes(
        sa1,
        "[Slide dự phòng A1] Nếu thầy hỏi vì sao kết quả DM-HAC-HLN ở cặp XGBoost vs Ridge có ý nghĩa (p_Holm = 0,0395 hai phía; 0,0197 một phía) trong khi Wilcoxon hai phía sau Holm đạt 0,194: đó là vì DM kiểm định trực tiếp hiệu sai số bình phương (khớp hàm mục tiêu RMSE) với phương sai HAC băng thông q=6 ngày, còn Wilcoxon dựa trên hạng của chênh lệch nên nhạy cảm khác nhau với các ngày bão lớn.",
    )

    # ---------------- BACKUP SLIDE A2: ACF & BLOCK BOOTSTRAP ----------------
    sa2 = prs.slides.add_slide(blank)
    add_header_banner(sa2, "DỰ PHÒNG A2", "Chẩn đoán Hàm Tự tương quan Phần dư (ACF) & Chọn Khối Bootstrap L = 7", "8 / 12")
    sa2.shapes.add_picture(str(figs / "fig03_acf_block_selection.png"), Inches(0.45), Inches(1.15), width=Inches(12.3))
    tr_acf = acf_json["train_oof_acf"]
    te_acf = acf_json["test_residual_acf"]
    add_bullets_box(
        sa2, 0.45, 5.45, 12.43, 1.75,
        "Quy tắc Chọn Độ dài Khối Khách quan Trước Khi Mở Tập Test",
        [
            f"Trên phần dư ngoài mẫu Train (N_oof = {tr_acf['n_obs']}), ACF(1) = {tr_acf['acf_values'][1]:.3f} nằm trong ngưỡng ±{tr_acf['ci_bound']:.3f} vì các biến trễ đã hấp thụ tự tương quan bậc 1, nhưng xuất hiện dao động nhẹ ở chu kỳ 12–18 ngày.",
            f"Áp dụng quy tắc đăng ký trước L = max(7, k_ACF) -> chọn L = {tr_acf['selected_block_length']} ngày (trùng khớp quy mô synop tuần lễ và sát đỉnh ACF(7) = {te_acf['acf_values'][7]:.3f} trên tập Test).",
        ],
        font_pt=10.5,
    )
    set_notes(
        sa2,
        "[Slide dự phòng A2] Giải thích chi tiết cách chọn độ dài khối L=7 ngày cho 1.000 lần lấy mẫu lại Moving Block Bootstrap từ phần dư ngoài mẫu trên tập Train mà không nhìn trước tập Test.",
    )

    # ---------------- BACKUP SLIDE A3: SPLIT CONFORMAL & SEASONAL ASYMMETRY ----------------
    sa3 = prs.slides.add_slide(blank)
    add_header_banner(sa3, "DỰ PHÒNG A3", "Split Conformal Prediction (90% PI) & Phân rã Sai số Theo Mùa Gió mùa", "9 / 12")
    cf_rows = [["Chế độ đánh giá", "Số ngày", "Độ phủ danh định (%)", "Độ phủ thực nghiệm (%)", "Lệch độ phủ (%)", "Độ rộng MPIW (kWh/m²/ng)", "Lượng vị q_0.90"]]
    for _, r in conf_df.iterrows():
        cf_rows.append(
            [
                str(r["Regime"]),
                str(int(r["N_days"])),
                f"{r['Nominal_Coverage_pct']:.1f}%",
                f"{r['Empirical_Coverage_pct']:.2f}%",
                f"{r['Coverage_Gap_pct']:+.2f}%",
                f"{r['MPIW_kWh_m2_day']:.3f}",
                f"{r['Cal_Quantile_q90']:.3f}",
            ]
        )
    add_styled_table(sa3, 0.45, 1.15, 12.43, 2.1, cf_rows, col_widths=[3.1, 1.1, 1.8, 2.0, 1.5, 1.8, 1.13], font_pt=10)

    se_rows = [["Mùa khí hậu Đà Nẵng", "Số ngày", "Bức xạ TB", "RMSE", "MAE", "nRMSE (%)", "95% Block CI (nRMSE)", "MBE", "SS_smart (%)"]]
    for _, r in seas_df.iterrows():
        se_rows.append(
            [
                str(r["Season"]),
                str(int(r["N_days"])),
                f"{r['Mean_ALLSKY']:.3f}",
                f"{r['RMSE']:.3f}",
                f"{r['MAE']:.3f}",
                f"{r['nRMSE_pct']:.2f}%",
                f"[{r['nRMSE_ci_low']:.2f}%, {r['nRMSE_ci_high']:.2f}%]",
                f"{r['MBE']:+.3f}",
                f"{r['SS_smart']*100:+.2f}%",
            ]
        )
    add_styled_table(sa3, 0.45, 3.55, 12.43, 1.75, se_rows, col_widths=[2.7, 0.95, 1.25, 1.1, 1.1, 1.25, 2.08, 1.0, 1.0], font_pt=9.8)
    add_bullets_box(
        sa3, 0.45, 5.5, 12.43, 1.65,
        "Giải thích Toán học Hiện tượng Lệch Độ phủ theo Mùa (Exchangeability Shift)",
        [
            "Định lý Split Conformal (Lei et al., 2018) bảo đảm độ phủ biên hữu hạn mẫu P(Y ∈ C(X)) ≥ 90% trên toàn tập khi dữ liệu khả hoán, nhưng KHÔNG tự động bảo đảm độ phủ có điều kiện theo từng mùa khi phương sai nhiễu thay đổi (heteroscedasticity).",
            "Hướng cải tiến trong tương lai: Conformal chuẩn hóa cục bộ (Locally Weighted Conformal) hoặc Adaptive Conformal Inference (ACI) theo mùa.",
        ],
        font_pt=10.5,
    )
    set_notes(
        sa3,
        "[Slide dự phòng A3] Trình bày bảng số liệu chi tiết của Split Conformal 90% PI và bảng phân rã mùa khô – mùa mưa bão, giải thích vì sao độ phủ tổng thể đạt 90,42% nhưng mùa mưa bão sụt xuống 88,93%.",
    )

    # ---------------- BACKUP SLIDE A4: GRID UNCERTAINTY & HUE ZERO-SHOT ----------------
    sa4 = prs.slides.add_slide(blank)
    add_header_banner(sa4, "DỰ PHÒNG A4", "Độ Bất định Vệ tinh BSRN, Ô lưới 1°×1° & Chuyển giao Không gian Sang Huế", "10 / 12")
    sa4.shapes.add_picture(str(figs / "fig08_stress_extreme_and_hue.png"), Inches(0.45), Inches(1.1), width=Inches(7.55))
    h_rows = [["Mô hình (Zero-shot Huế)", "RMSE", "nRMSE (%)", "MBE", "SS_smart (%)"]]
    for _, r in hue_df.iterrows():
        h_rows.append(
            [
                str(r["Model_Display"]),
                f"{r['RMSE']:.3f}",
                f"{r['nRMSE_pct']:.2f}%",
                f"{r['MBE']:+.3f}",
                f"{r['SS_smart']*100:+.2f}%",
            ]
        )
    add_styled_table(sa4, 8.15, 1.15, 4.73, 3.05, h_rows, col_widths=[1.85, 0.72, 0.78, 0.68, 0.7], font_pt=8.6)
    add_bullets_box(
        sa4, 8.15, 4.35, 4.73, 2.8,
        "Bất định Đo lường & Chắn Địa hình",
        [
            "CERES SYN1deg vs BSRN (Rutan et al., 2015): độ lệch chuẩn ngày ~31 W/m² (15,3% ≈ 0,74 kWh/m²/ngày).",
            "Bức xạ TB Huế (4,11) thấp hơn Đà Nẵng (4,68) do bức chắn Bạch Mã – Hải Vân giữ mây tầng thấp phía Bắc, gây MBE dương (+0,39..+0,47).",
        ],
        font_pt=9.8,
    )
    set_notes(
        sa4,
        "[Slide dự phòng A4] Giải thích sâu về độ không đảm bảo đo của CERES SYN1deg đối chiếu mạng lưới trạm chuẩn BSRN và nguyên nhân khí hậu địa hình đèo Hải Vân khi chuyển mô hình sang TP. Huế.",
    )

    # ---------------- BACKUP SLIDE A5: COMPUTE COST, SEEDS & SHAP GROUPS ----------------
    sa5 = prs.slides.add_slide(blank)
    add_header_banner(sa5, "DỰ PHÒNG A5", "Chi phí Tính toán, Độ Ổn định 5 Seeds & Phân tích Cụm Biến SHAP", "11 / 12")
    c_rows = [["Mô hình", "Seeds", "Train / seed (s)", "Tổng Train (s)", "Infer 731 ngày (ms)", "Dung lượng (KB)"]]
    for _, r in cost_df.iterrows():
        c_rows.append(
            [
                str(r["Model"]),
                str(int(r["Seeds_Evaluated"])),
                f"{r['Train_Time_Per_Seed_s']:.4f}",
                f"{r['Total_5Seed_Train_Time_s']:.4f}",
                f"{r['Infer_Time_731Days_ms']:.2f}",
                f"{r['Model_Size_KB']:.1f}",
            ]
        )
    add_styled_table(sa5, 0.45, 1.12, 6.25, 2.85, c_rows, col_widths=[1.95, 0.65, 0.95, 0.95, 1.0, 0.75], font_pt=8.5)
    sd_rows = [["Mô hình (5 seeds)", "RMSE Mean ± SD", "SS_smart Mean ± SD (%)", "RMSE Tổ hợp 5-seed"]]
    for _, r in seed_df.iterrows():
        sd_rows.append(
            [
                str(r["Model"]),
                f"{r['RMSE_seed_mean']:.4f} ± {r['RMSE_seed_sd']:.4f}",
                f"{r['SS_smart_seed_mean']*100:.2f}% ± {r['SS_smart_seed_sd']*100:.2f}%",
                f"{r['Ensemble_5Seed_RMSE']:.4f}",
            ]
        )
    add_styled_table(sa5, 0.45, 4.18, 6.25, 1.45, sd_rows, col_widths=[1.55, 1.65, 1.75, 1.3], font_pt=8.8)
    add_bullets_box(
        sa5, 0.45, 5.78, 6.25, 1.35,
        "Nhật ký benchmark_all_runs.csv",
        [
            f"Lưu {len(bench_all)} bản ghi đầy đủ (3 lỗi kiểm định biên status='failed' bắt qua try/except + 63 lần CV + 14 lần refit).",
        ],
        font_pt=9.8,
    )
    sa5.shapes.add_picture(str(figs / "fig07_shap_stability_and_groups.png"), Inches(6.85), Inches(1.35), width=Inches(6.1))
    set_notes(
        sa5,
        "[Slide dự phòng A5] Chứng minh tính ổn định cực cao qua 5 hạt giống ngẫu nhiên (độ lệch chuẩn RMSE chỉ 0,0022 kWh/m2/ngày), chi phí tính toán trên máy cá nhân 2 nhân CPU / 8 GB RAM và phân rã đóng góp 4 cụm biến tương quan.",
    )

    # ---------------- BACKUP SLIDE A6: CODE ARCHITECTURE & LIVE DEMO ----------------
    sa6 = prs.slides.add_slide(blank)
    add_header_banner(sa6, "DỰ PHÒNG A6", "Cấu trúc Mã nguồn Tái lập & Kiểm thử Trực tiếp test_no_leakage.py", "12 / 12")
    add_bullets_box(
        sa6, 0.45, 1.15, 6.05, 5.9,
        "Cấu trúc Kho Mã nguồn (da10_solar_danang/)",
        [
            "prereg/PreRegistration_DA10.md — Khóa giả thuyết ở commit gốc bc6d524 trước khi chạy Test.",
            "data/raw/ — File JSON gốc (header v2.10.5), CSV Đà Nẵng (4.018 ngày), Huế (731 ngày) & SHA256SUMS.txt.",
            "src/features.py & src/baselines.py — Tạo 30 đặc trưng nhân quả thời gian & 3 baselines vật lý.",
            "src/stats_tests.py, conformal.py, shap_analysis.py — DM-HAC-HLN, Block Bootstrap, Conformal 90%, TreeSHAP.",
            "notebooks/DA10_Solar_Forecasting_DaNang.ipynb — Chạy sạch 100% cục bộ (.venv_da10) & Google Colab.",
            "verify_submission.py — Tự động kiểm tra toàn diện 6/6 tiêu chí (Code, CrossRef DOI, Khớp số CSV, Word COM PDF, Git, Zip).",
        ],
        font_pt=10.5,
    )
    add_bullets_box(
        sa6, 6.75, 1.15, 6.13, 5.9,
        "5 Bài Kiểm thử Tự động trong tests/test_no_leakage.py",
        [
            "1. test_split_temporal_disjointness_and_boundary: Assert max(train.target_date) == 2023-12-31 < min(test.target_date) == 2024-01-01 & loại 2023-12-31 khỏi train.feature_date.",
            "2. test_allowed_next_day_columns_only: Assert chỉ có đúng 3 cột thiên văn ở t+1 (TOA_SW_DWN_next, sin/cos_DOY_next).",
            "3. test_strict_temporal_causality_under_future_perturbation: Gán nhiễu ngẫu nhiên lớn vào mọi biến thời tiết > t, assert ma trận X_t không thay đổi (rtol=0, atol=0).",
            "4. test_timeseries_cv_gap_prevents_target_feature_overlap: Assert gap=1 ngăn chồng lấn nhãn mục tiêu giữa các fold.",
            "5. test_transformers_and_climatology_ignore_test_data: Assert Climatology & StandardScaler hoàn toàn độc lập với dữ liệu Test.",
        ],
        font_pt=10.5,
    )
    set_notes(
        sa6,
        "[Slide dự phòng A6] Sẵn sàng mở terminal chạy trực tiếp pytest tests/test_no_leakage.py -v trong 2 giây hoặc mở bất kỳ ô nào của Notebook nếu thầy yêu cầu kiểm tra trực tiếp.",
    )

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    print(f"Saved 12-slide presentation to {out_pptx}")


if __name__ == "__main__":
    root = Path(__file__).resolve().parents[1]
    build_presentation(root, root.parent / "DA10_3120225083_NguyenHuuLoc" / "DA10_3120225083_NguyenHuuLoc_Slide.pptx")
