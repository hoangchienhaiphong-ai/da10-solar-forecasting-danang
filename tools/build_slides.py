"""Build 13-slide (1 Cover + 6 Concise Main <= 2 min + 6 Technical Backup Q&A) PowerPoint presentation.

Design standards from Phase A audit:
1. Dedicated Cover slide + 6 Main slides (concise ~40–65 words of bullet text per slide, plain Vietnamese phrasing,
   no cluttered code variable names on main slide text) + 6 Backup technical slides with full CSV tables.
2. Strict single font family (`Arial`) at clean standardized sizes (Title 19pt, Section Header 14pt, Bullet 13pt, Table 9.5–10.5pt).
3. Consistent Vietnamese comma decimals across all slide text and tables, 100% traceable to `results/*.csv`.
4. Speaker notes written as structured talking-point outlines (not AI verbatim scripts) for natural 5-minute viva delivery.
"""

from __future__ import annotations

import json
import shutil
import tempfile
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
MUTED = RGBColor(90, 100, 110)
LIGHT_BG = RGBColor(244, 247, 250)
WHITE = RGBColor(255, 255, 255)
FONT_NAME = "Arial"


def vn(val_str: str) -> str:
    chars = list(val_str)
    for i in range(1, len(chars) - 1):
        if chars[i] == "." and chars[i - 1].isdigit() and chars[i + 1].isdigit():
            chars[i] = ","
    return "".join(chars)


def add_header_banner(slide, badge: str, title: str, page_str: str) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.84))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    accent_strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.84), Inches(13.333), Inches(0.06))
    accent_strip.fill.solid()
    accent_strip.fill.fore_color.rgb = ACCENT
    accent_strip.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.45), Inches(0.12), Inches(11.5), Inches(0.62))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r0 = p.add_run()
    r0.text = f"[{badge}]  "
    r0.font.name = FONT_NAME
    r0.font.size = Pt(13)
    r0.font.bold = True
    r0.font.color.rgb = RGBColor(253, 187, 132)

    r1 = p.add_run()
    r1.text = title
    r1.font.name = FONT_NAME
    r1.font.size = Pt(19)
    r1.font.bold = True
    r1.font.color.rgb = WHITE

    pb = slide.shapes.add_textbox(Inches(12.0), Inches(0.22), Inches(0.95), Inches(0.4))
    ptf = pb.text_frame
    pp = ptf.paragraphs[0]
    pp.alignment = PP_ALIGN.RIGHT
    pr = pp.add_run()
    pr.text = page_str
    pr.font.name = FONT_NAME
    pr.font.size = Pt(12)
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
    font_pt: int = 13,
    bg_rgb: RGBColor = LIGHT_BG,
) -> None:
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.fill.solid()
    box.fill.fore_color.rgb = bg_rgb
    box.line.color.rgb = RGBColor(205, 215, 225)
    box.line.width = Pt(1.0)

    tb = slide.shapes.add_textbox(Inches(left + 0.18), Inches(top + 0.12), Inches(width - 0.36), Inches(height - 0.24))
    tf = tb.text_frame
    tf.word_wrap = True

    p0 = tf.paragraphs[0]
    p0.space_after = Pt(6)
    rh = p0.add_run()
    rh.text = heading
    rh.font.name = FONT_NAME
    rh.font.size = Pt(14)
    rh.font.bold = True
    rh.font.color.rgb = BLUE

    for item in bullets:
        p = tf.add_paragraph()
        p.space_after = Pt(5)
        r = p.add_run()
        r.text = f"• {item}"
        r.font.name = FONT_NAME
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
    font_pt: int = 10,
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
            run.font.name = FONT_NAME
            run.font.size = Pt(font_pt)
            if i == 0:
                run.font.bold = True
                run.font.color.rgb = WHITE
                cell.fill.solid()
                cell.fill.fore_color.rgb = BLUE
            else:
                run.font.bold = "XGBoost" in str(row[0])
                run.font.color.rgb = DARK_TEXT
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE if i % 2 == 1 else LIGHT_BG


def set_notes(slide, lines: list[str]) -> None:
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = "\n".join(f"- {ln}" for ln in lines)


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

    # ---------------- SLIDE 1: DEDICATED COVER SLIDE ----------------
    sc = prs.slides.add_slide(blank)
    bg = sc.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = NAVY
    bg.line.fill.background()

    stripe = sc.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.88), Inches(2.6), Inches(0.07))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = ACCENT
    stripe.line.fill.background()

    tb_cov = sc.shapes.add_textbox(Inches(0.8), Inches(0.72), Inches(11.7), Inches(6.1))
    tfc = tb_cov.text_frame
    tfc.word_wrap = True

    p_uni = tfc.paragraphs[0]
    p_uni.space_after = Pt(6)
    ru = p_uni.add_run()
    ru.text = "TRƯỜNG ĐẠI HỌC SƯ PHẠM – ĐẠI HỌC ĐÀ NẴNG  |  KHOA TIN HỌC"
    ru.font.name = FONT_NAME
    ru.font.size = Pt(14)
    ru.font.bold = True
    ru.font.color.rgb = RGBColor(253, 187, 132)

    p_sub = tfc.add_paragraph()
    p_sub.space_after = Pt(38)
    rs = p_sub.add_run()
    rs.text = "TIỂU LUẬN & SẢN PHẨM KẾT THÚC HỌC PHẦN: PPNCKH TRONG KHTN (DỰ ÁN 10)"
    rs.font.name = FONT_NAME
    rs.font.size = Pt(13)
    rs.font.color.rgb = RGBColor(215, 228, 240)

    p_tit = tfc.add_paragraph()
    p_tit.line_spacing = 1.28
    p_tit.space_after = Pt(28)
    rt = p_tit.add_run()
    rt.text = (
        "Đánh giá đối chứng các mô hình học máy có giải thích (SHAP) "
        "trong dự báo trước một ngày bức xạ mặt trời toàn phần mặt đất "
        "cho ô lưới NASA POWER bao thành phố Đà Nẵng (2015–2025)"
    )
    rt.font.name = FONT_NAME
    rt.font.size = Pt(23)
    rt.font.bold = True
    rt.font.color.rgb = WHITE

    for meta_ln in [
        "Sinh viên thực hiện: Nguyễn Hữu Lộc  —  MSSV: 3120225083  —  Lớp: 25CNTT3",
        "Giảng viên giảng dạy & chấm thi: PGS.TS. Trần Văn Hưng",
        "Đà Nẵng, tháng 11 năm 2026",
    ]:
        pm = tfc.add_paragraph()
        pm.space_after = Pt(6)
        rm = pm.add_run()
        rm.text = meta_ln
        rm.font.name = FONT_NAME
        rm.font.size = Pt(14)
        rm.font.color.rgb = RGBColor(235, 242, 248)

    set_notes(
        sc,
        [
            "[0:00 – 0:10] Chào thầy, giới thiệu họ tên, MSSV, lớp và tên đề tài Dự án 10.",
            "Nhấn mạnh mục tiêu: thí nghiệm học máy có đối chứng, chống rò rỉ dữ liệu thời gian và định lượng khoảng bất định tại Đà Nẵng.",
        ],
    )

    # ---------------- SLIDE 2 (MAIN 1/6): PROBLEM & HYPOTHESES ----------------
    s1 = prs.slides.add_slide(blank)
    add_header_banner(s1, "CHÍNH 1/6", "Bài toán Khoa học & Giả thuyết Đăng ký Trước", "2 / 13")
    add_bullets_box(
        s1, 0.45, 1.15, 6.05, 5.8,
        "Bối cảnh & Lý do thực hiện",
        [
            "Đà Nẵng nắng cao tháng 1–8 nhưng mây mưa gió mùa biến động mạnh tháng 9–12.",
            "Nhiều bài báo học máy bị ảo điểm do rò rỉ biến ngày hôm sau hoặc thiếu mô hình chuẩn ngành.",
            "Đăng ký trước kế hoạch phân tích (commit bc6d524) trước khi mở tập kiểm tra 2024–2025.",
        ],
        font_pt=13,
    )
    add_bullets_box(
        s1, 6.75, 1.15, 6.13, 5.8,
        "Hệ giả thuyết khóa trước thực nghiệm",
        [
            "H1a (Chuẩn ngành): Tổ hợp XGBoost vượt mô hình quán tính thông minh có ý nghĩa thống kê.",
            "H1b (Phi tuyến vs Tuyến tính): XGBoost giảm từ 5,0% sai số RMSE trở lên so với hồi quy Ridge.",
            "H2 (Vật lý & Mùa vụ): Mây kéo giảm, thiên văn & biên độ nhiệt kéo tăng; mùa mưa bão tăng mạnh sai số tương đối.",
        ],
        font_pt=13,
    )
    set_notes(
        s1,
        [
            "[0:10 – 0:30] Trình bày ngắn gọn vì sao dự báo bức xạ trước 1 ngày ở Đà Nẵng khó vào mùa mưa bão (tháng 9–12).",
            "Nêu rõ 3 giả thuyết H1a, H1b (ngưỡng 5,0%) và H2 đã được khóa dấu thời gian Git trước khi chạy tập Test.",
        ],
    )

    # ---------------- SLIDE 3 (MAIN 2/6): DATA & ANTI-LEAKAGE ----------------
    s2 = prs.slides.add_slide(blank)
    add_header_banner(s2, "CHÍNH 2/6", "Dữ liệu NASA POWER & Kiểm soát Rò rỉ Thời gian", "3 / 13")
    add_bullets_box(
        s2, 0.45, 1.15, 4.95, 5.8,
        "Tách nguồn vật lý & Ranh giới t + 1",
        [
            "4.018 ngày (2015–2025, 0 ngày khuyết): bức xạ/mây từ vệ tinh CERES (1°×1°), khí tượng từ MERRA-2.",
            "Tách theo ngày mục tiêu: Train 3.279 mẫu (≤ 2023), Test độc lập 731 mẫu (2024–2025).",
            "Ngày t + 1 chỉ dùng 3 biến thiên văn biết trước; cấm biến thời tiết tương lai.",
            "5 bài kiểm thử pytest tự động kiểm tra tính nhân quả.",
        ],
        font_pt=13,
    )
    s2.shapes.add_picture(str(figs / "fig01_climatology_and_split.png"), Inches(5.55), Inches(1.4), width=Inches(7.35))
    set_notes(
        s2,
        [
            "[0:30 – 0:50] Phân biệt rõ 2 nguồn trong NASA POWER: vệ tinh CERES lưới 110 km và tái phân tích MERRA-2.",
            "Giải thích cách chặn rò rỉ: loại dòng ngày đặc trưng 31/12/2023 khỏi Train và kiểm tra bằng 5 unit test pytest.",
        ],
    )

    # ---------------- SLIDE 4 (MAIN 3/6): FAIR DESIGN ----------------
    s3 = prs.slides.add_slide(blank)
    add_header_banner(s3, "CHÍNH 3/6", "Thiết kế Đối chứng Công bằng (6 Mô hình & 5 Hạt giống)", "4 / 13")
    bp = acf_json["best_params"]
    design_rows = [
        ["Nhóm", "Mô hình", "Thiết lập trên tập Train (2015–2023)", "Hạt giống"],
        ["Tham chiếu B1", "Raw Persistence", "Giữ nguyên bức xạ ngày hôm trước", "Tất định (1)"],
        ["Tham chiếu B2", "DOY Climatology", "Trung bình ±7 ngày theo ngày-trong-năm trên Train", "Tất định (1)"],
        ["Tham chiếu B3", "Smart Persistence", "Nhân chỉ số quang đãng ngày t với bức xạ thiên văn ngày t+1", "Tất định (1)"],
        ["Tham chiếu B4", "Ridge Regression", vn(f"Chuẩn hóa nội bộ từng lát cắt + quét 20 mức α (tối ưu α = {bp['Ridge']['alpha']:.4f})"), "Tất định (1)"],
        ["Học máy M1", "Random Forest", f"20 cấu hình trên 5 lát cắt thời gian (gap=1) -> 150 cây, độ sâu {bp['RandomForest']['max_depth']}", "5 hạt giống"],
        ["Học máy M2", "XGBoost", vn(f"20 cấu hình trên 5 lát cắt thời gian (gap=1) -> 400 cây, độ sâu {bp['XGBoost']['max_depth']}, lr {bp['XGBoost']['learning_rate']}"), "5 hạt giống"],
    ]
    add_styled_table(s3, 0.45, 1.15, 12.43, 3.85, design_rows, col_widths=[2.1, 2.4, 6.23, 1.7], font_pt=10.5)
    add_bullets_box(
        s3, 0.45, 5.2, 12.43, 1.85,
        "Nguyên tắc công bằng thực nghiệm",
        [
            "Dùng TimeSeriesSplit (5 lát cắt, khoảng đệm 1 ngày) thay cho k-fold ngẫu nhiên để giữ trật tự thời gian.",
            f"Lưu toàn bộ {len(bench_all)} lượt chạy (gồm 3 phép thử biên cấu hình lỗi) và chỉ mở tập Test đúng 1 lần.",
        ],
        font_pt=13,
    )
    set_notes(
        s3,
        [
            "[0:50 – 1:10] Nhấn mạnh sự công bằng: cùng 30 đặc trưng, cùng ngân sách 20 cấu hình tinh chỉnh, cùng 5 hạt giống [42, 123, 456, 789, 2026].",
            "Giải thích nhanh lý do dùng khoảng đệm gap = 1 ngày giữa lát huấn luyện và lát thẩm định.",
        ],
    )

    # ---------------- SLIDE 5 (MAIN 4/6): MAIN RESULTS ----------------
    s4 = prs.slides.add_slide(blank)
    add_header_banner(s4, "CHÍNH 4/6", "Kết quả Đối chứng trên Tập Kiểm tra 2024–2025", "5 / 13")
    tbl_main = [["Mô hình", "RMSE", "95% CI (RMSE)", "MAE", "nRMSE (%)", "MBE", "R²", "Kỹ năng Clim (%)", "Kỹ năng Smart (%)"]]
    for _, r in main_df.iterrows():
        tbl_main.append(
            [
                str(r["Model_Display"]),
                vn(f"{r['RMSE']:.3f}"),
                vn(f"[{r['RMSE_ci_low']:.3f}; {r['RMSE_ci_high']:.3f}]"),
                vn(f"{r['MAE']:.3f}"),
                vn(f"{r['nRMSE_pct']:.2f}"),
                vn(f"{r['MBE']:+.3f}"),
                vn(f"{r['R2']:.3f}"),
                vn(f"{r['SS_clim']*100:+.2f}"),
                vn(f"{r['SS_smart']*100:+.2f}"),
            ]
        )
    add_styled_table(s4, 0.45, 1.05, 12.43, 2.55, tbl_main, col_widths=[2.45, 0.95, 2.15, 0.95, 1.25, 1.05, 0.95, 1.34, 1.34], font_pt=9.5)
    s4.shapes.add_picture(str(figs / "fig02_model_benchmark_ci.png"), Inches(0.45), Inches(3.72), width=Inches(8.05))
    h1b_row = stat_df.loc[stat_df["Comparison"].str.startswith("H1b")].iloc[0]
    add_bullets_box(
        s4, 8.65, 3.72, 4.23, 3.4,
        "Đối chiếu giả thuyết H1",
        [
            "H1a đạt: XGBoost giảm 15,43% sai số so với quán tính thông minh (p < 10⁻⁹).",
            vn(f"H1b âm tính một phần: thắng Ridge có ý nghĩa (p = {h1b_row['dm_hln_p_one_sided_holm']:.4f}) nhưng chỉ giảm {h1b_row['RMSE_Reduction_pct']:.2f}% (< 5,0%)."),
            "Đặc trưng vật lý đã giúp Ridge đạt +13,43% kỹ năng.",
        ],
        font_pt=12,
    )
    set_notes(
        s4,
        [
            "[1:10 – 1:35] Chỉ vào hình: 3 mô hình đa biến tách hẳn khỏi 3 mốc đơn biến; XGBoost dẫn đầu với RMSE = 1,151 kWh/m²/ngày.",
            "Nói thẳng kết quả âm tính một phần ở H1b (2,31% < 5,0%) và bài học khoa học về vai trò thiết kế đặc trưng vật lý.",
        ],
    )

    # ---------------- SLIDE 6 (MAIN 5/6): SHAP, CONFORMAL & HUE ----------------
    s5 = prs.slides.add_slide(blank)
    add_header_banner(s5, "CHÍNH 5/6", "Giải thích Vật lý SHAP, Khoảng Dự báo 90% & Thử nghiệm Huế", "6 / 13")
    s5.shapes.add_picture(str(figs / "fig05_shap_beeswarm.png"), Inches(0.4), Inches(1.05), width=Inches(6.15))
    s5.shapes.add_picture(str(figs / "fig04_conformal_90pi_monsoon.png"), Inches(6.68), Inches(1.1), width=Inches(6.25))
    add_bullets_box(
        s5, 0.45, 5.05, 12.43, 2.1,
        "Kiểm tra cơ chế vật lý & độ bền ngoài phân phối",
        [
            vn(f"SHAP ổn định qua 5 hạt giống (ρ = {shap_stab['xgb_pairwise_seed_spearman_mean']:.3f}); mây kéo giảm, bức xạ thiên văn & biên độ nhiệt kéo tăng."),
            vn(f"Khoảng dự báo 90% phủ đúng 90,42% toàn tập, nhưng mùa mưa bão giảm còn 88,93% (sai số nRMSE tăng +{seas_json['delta_nRMSE_pct']:.2f}%)."),
            "Dự báo thử tại Huế không huấn luyện lại: cả 3 mô hình học máy vẫn giữ kỹ năng dương (+4,50% đến +7,25%).",
        ],
        font_pt=12,
    )
    set_notes(
        s5,
        [
            "[1:35 – 1:50] Giải thích nhanh biểu đồ SHAP bên trái và hiện tượng sụt nhẹ độ phủ vào mùa mưa bão bên phải.",
            "Nếu thầy hỏi sâu về biến độ ẩm RH2M_t hoặc chi tiết Huế, chuyển ngay sang Slide dự phòng A3/A4/A5.",
        ],
    )

    # ---------------- SLIDE 7 (MAIN 6/6): CONCLUSIONS & LIMITATIONS ----------------
    s6 = prs.slides.add_slide(blank)
    add_header_banner(s6, "CHÍNH 6/6", "Kết luận, Giới hạn Thực tế & Gói Sản phẩm Tái lập", "7 / 13")
    add_bullets_box(
        s6, 0.45, 1.15, 6.05, 5.8,
        "Kết luận chính",
        [
            "Học máy cây quyết định nâng kỹ năng dự báo +14,03% đến +15,43% khi không rò rỉ thời gian.",
            "Giữ nguyên kết quả H1b (2,31% < 5,0%): đặc trưng vật lý quyết định phần lớn hiệu năng quy mô ngày.",
            "Huấn luyện nhẹ (2,15 giây cho 5 hạt giống XGBoost) và khái quát hóa dương sang ô lưới Huế.",
        ],
        font_pt=13,
    )
    add_bullets_box(
        s6, 6.75, 1.15, 6.13, 5.8,
        "Giới hạn & Hướng phát triển liên ngành",
        [
            "Ô lưới vệ tinh 110 km làm trơn vi khí hậu điểm ven biển – đèo Hải Vân.",
            "Giả định dữ liệu ngày t có ngay cuối ngày và thiếu dự báo bão số trị ngày t + 1.",
            "Gói sản phẩm đủ Notebook, pytest, Data/Model Card 1 trang, Nhật ký AI sẵn sàng kiểm tra.",
        ],
        font_pt=13,
    )
    set_notes(
        s6,
        [
            "[1:50 – 2:00] Chốt lại 3 kết luận và 2 giới hạn thực tế (ô lưới 110 km + giả định hindcast), mời thầy đặt câu hỏi vấn đáp.",
        ],
    )

    # ---------------- BACKUP SLIDE A1: DM-HAC-HLN vs WILCOXON + HOLM ----------------
    sa1 = prs.slides.add_slide(blank)
    add_header_banner(sa1, "DỰ PHÒNG A1", "Chi tiết Kiểm định Diebold–Mariano HAC-HLN, Wilcoxon & Hiệu chỉnh Holm", "8 / 13")
    st_rows = [["Cặp đối chứng trên tập Test (N=731)", "RMSE 1", "RMSE 2", "Giảm (%)", "DM-HLN", "p một phía (Holm)", "p hai phía (Holm)", "Wilcoxon p (Holm)"]]
    for _, r in stat_df.iterrows():
        p1_s = vn(f"{r['dm_hln_p_one_sided_holm']:.3e}" if r["dm_hln_p_one_sided_holm"] < 0.001 else f"{r['dm_hln_p_one_sided_holm']:.4f}")
        p2_s = vn(f"{r['dm_hln_p_two_sided_holm']:.3e}" if r["dm_hln_p_two_sided_holm"] < 0.001 else f"{r['dm_hln_p_two_sided_holm']:.4f}")
        pw_s = vn(f"{r['wilcoxon_p_two_sided_holm']:.3e}" if r["wilcoxon_p_two_sided_holm"] < 0.001 else f"{r['wilcoxon_p_two_sided_holm']:.4f}")
        st_rows.append(
            [
                str(r["Comparison"]),
                vn(f"{r['RMSE_1']:.3f}"),
                vn(f"{r['RMSE_2']:.3f}"),
                vn(f"{r['RMSE_Reduction_pct']:+.2f}%"),
                vn(f"{r['dm_hln_stat']:.3f}"),
                p1_s,
                p2_s,
                pw_s,
            ]
        )
    add_styled_table(sa1, 0.45, 1.15, 12.43, 3.35, st_rows, col_widths=[3.45, 1.05, 1.05, 1.15, 1.15, 1.55, 1.55, 1.48], font_pt=9.5)
    add_bullets_box(
        sa1, 0.45, 4.72, 12.43, 2.35,
        "Lý do chọn DM-HAC-HLN làm kiểm định chính",
        [
            "Hiệu sai số bình phương có tự tương quan chuỗi và phương sai thay đổi theo mùa.",
            "Phương sai Newey–West HAC (nhân Bartlett, băng thông q = 6 ngày) kèm hiệu chỉnh mẫu hữu hạn HLN (df = 730).",
            "Hiệu chỉnh bậc thang Holm–Bonferroni kiểm soát sai lầm loại I trên họ 6 cặp so sánh.",
        ],
        font_pt=12,
    )
    set_notes(
        sa1,
        [
            "Dùng khi thầy hỏi vì sao không dùng t-test thông thường hoặc vì sao p của DM-HLN khác p của Wilcoxon ở cặp XGBoost vs Ridge.",
            "Giải thích: DM kiểm định trực tiếp hiệu sai số bình phương (khớp hàm mục tiêu RMSE), còn Wilcoxon xét theo hạng chênh lệch.",
        ],
    )

    # ---------------- BACKUP SLIDE A2: ACF & BLOCK BOOTSTRAP ----------------
    sa2 = prs.slides.add_slide(blank)
    add_header_banner(sa2, "DỰ PHÒNG A2", "Chẩn đoán Tự tương quan Phần dư (ACF) & Chọn Khối Bootstrap L = 7", "9 / 13")
    sa2.shapes.add_picture(str(figs / "fig03_acf_block_selection.png"), Inches(0.45), Inches(1.15), width=Inches(12.3))
    tr_acf = acf_json["train_oof_acf"]
    te_acf = acf_json["test_residual_acf"]
    add_bullets_box(
        sa2, 0.45, 5.45, 12.43, 1.75,
        "Quy tắc chọn khối trước khi mở tập Test",
        [
            vn(f"Phần dư ngoài mẫu Train (N = {tr_acf['n_obs']}): ACF(1) = {tr_acf['acf_values'][1]:.3f} nằm trong dải ±{tr_acf['ci_bound']:.3f} nhờ các biến trễ."),
            vn(f"Quy tắc đăng ký trước L = max(7, k_ACF) chọn L = {tr_acf['selected_block_length']} ngày để giữ chu kỳ thời tiết tuần lễ (ACF(7) trên Test = {te_acf['acf_values'][7]:.3f})."),
        ],
        font_pt=12,
    )
    set_notes(
        sa2,
        [
            "Dùng khi thầy hỏi cơ sở chọn độ dài khối L = 7 ngày trong 1.000 mẫu lặp Moving Block Bootstrap.",
        ],
    )

    # ---------------- BACKUP SLIDE A3: SPLIT CONFORMAL & SEASONAL ASYMMETRY ----------------
    sa3 = prs.slides.add_slide(blank)
    add_header_banner(sa3, "DỰ PHÒNG A3", "Split Conformal 90% & Phân rã Sai số Giữa Hai Mùa", "10 / 13")
    cf_rows = [["Chế độ đánh giá", "Số ngày", "Mức danh định", "Độ phủ thực nghiệm", "Độ lệch", "Độ rộng MPIW", "Ngưỡng q_0,90"]]
    for _, r in conf_df.iterrows():
        cf_rows.append(
            [
                str(r["Regime"]),
                str(int(r["N_days"])),
                vn(f"{r['Nominal_Coverage_pct']:.1f}%"),
                vn(f"{r['Empirical_Coverage_pct']:.2f}%"),
                vn(f"{r['Coverage_Gap_pct']:+.2f}%"),
                vn(f"{r['MPIW_kWh_m2_day']:.3f}"),
                vn(f"{r['Cal_Quantile_q90']:.3f}"),
            ]
        )
    add_styled_table(sa3, 0.45, 1.15, 12.43, 2.1, cf_rows, col_widths=[3.1, 1.1, 1.8, 2.0, 1.5, 1.8, 1.13], font_pt=10)

    se_rows = [["Mùa khí hậu Đà Nẵng", "Số ngày", "Bức xạ TB", "RMSE", "MAE", "nRMSE (%)", "95% Block CI (nRMSE)", "MBE", "Kỹ năng Smart"]]
    for _, r in seas_df.iterrows():
        se_rows.append(
            [
                str(r["Season"]),
                str(int(r["N_days"])),
                vn(f"{r['Mean_ALLSKY']:.3f}"),
                vn(f"{r['RMSE']:.3f}"),
                vn(f"{r['MAE']:.3f}"),
                vn(f"{r['nRMSE_pct']:.2f}%"),
                vn(f"[{r['nRMSE_ci_low']:.2f}%; {r['nRMSE_ci_high']:.2f}%]"),
                vn(f"{r['MBE']:+.3f}"),
                vn(f"{r['SS_smart']*100:+.2f}%"),
            ]
        )
    add_styled_table(sa3, 0.45, 3.55, 12.43, 1.75, se_rows, col_widths=[2.7, 0.95, 1.25, 1.1, 1.1, 1.25, 2.08, 1.0, 1.0], font_pt=9.8)
    add_bullets_box(
        sa3, 0.45, 5.5, 12.43, 1.65,
        "Nguyên nhân lệch độ phủ theo mùa",
        [
            "Split Conformal bảo đảm độ phủ biên trên toàn tập nhưng không tự động cố định độ phủ riêng từng mùa khi phương sai phần dư phình to.",
            "Hướng khắc phục: chuẩn hóa cục bộ theo độ biến động hoặc Conformal thích nghi theo thời gian (ACI).",
        ],
        font_pt=12,
    )
    set_notes(
        sa3,
        [
            "Giải thích cách tách năm 2023 (365 ngày) làm tập hiệu chuẩn độc lập trước tập Test 2024–2025.",
        ],
    )

    # ---------------- BACKUP SLIDE A4: GRID UNCERTAINTY & HUE ZERO-SHOT ----------------
    sa4 = prs.slides.add_slide(blank)
    add_header_banner(sa4, "DỰ PHÒNG A4", "Độ Không Đảm Bảo Đo BSRN, Cực đoan 5% & Chuyển giao Sang Huế", "11 / 13")
    sa4.shapes.add_picture(str(figs / "fig08_stress_extreme_and_hue.png"), Inches(0.45), Inches(1.1), width=Inches(7.45))
    h_rows = [["Mô hình (Zero-shot Huế)", "RMSE", "nRMSE (%)", "MBE", "Kỹ năng (%)"]]
    for _, r in hue_df.iterrows():
        h_rows.append(
            [
                str(r["Model_Display"]),
                vn(f"{r['RMSE']:.3f}"),
                vn(f"{r['nRMSE_pct']:.2f}%"),
                vn(f"{r['MBE']:+.3f}"),
                vn(f"{r['SS_smart']*100:+.2f}%"),
            ]
        )
    add_styled_table(sa4, 8.05, 1.15, 4.83, 3.1, h_rows, col_widths=[1.9, 0.72, 0.8, 0.7, 0.71], font_pt=9.2)
    add_bullets_box(
        sa4, 8.05, 4.4, 4.83, 2.75,
        "Bất định vệ tinh & hiệu ứng Hải Vân",
        [
            "CERES SYN1deg vs BSRN (Rutan et al., 2015): độ lệch tháng +3,0 W/m² (ĐLC tháng 5,7%), ĐLC ngày 31,0 W/m² (15,3% ≈ 0,74 kWh/m²/ngày).",
            "Huế nhiều mây tầng thấp phía Bắc đèo Hải Vân (TB 4,11 so với 4,68), gây dự báo thừa MBE +0,39 đến +0,47.",
        ],
        font_pt=11,
    )
    set_notes(
        sa4,
        [
            "Dùng khi thầy hỏi sai số nội tại của dữ liệu vệ tinh hoặc lý do Random Forest khái quát sang Huế tốt hơn XGBoost.",
        ],
    )

    # ---------------- BACKUP SLIDE A5: COMPUTE COST, SEEDS & SHAP GROUPS ----------------
    sa5 = prs.slides.add_slide(blank)
    add_header_banner(sa5, "DỰ PHÒNG A5", "Chi phí Tính toán, Độ Ổn định 5 Seeds & Cụm Biến Đa cộng tuyến", "12 / 13")
    c_rows = [["Mô hình", "Seeds", "Train/seed (s)", "Tổng Train (s)", "Suy luận (ms)", "Dung lượng (KB)"]]
    for _, r in cost_df.iterrows():
        c_rows.append(
            [
                str(r["Model"]),
                str(int(r["Seeds_Evaluated"])),
                vn(f"{r['Train_Time_Per_Seed_s']:.4f}"),
                vn(f"{r['Total_5Seed_Train_Time_s']:.3f}"),
                vn(f"{r['Infer_Time_731Days_ms']:.2f}"),
                vn(f"{r['Model_Size_KB']:.1f}"),
            ]
        )
    add_styled_table(sa5, 0.45, 1.12, 6.25, 2.85, c_rows, col_widths=[1.95, 0.65, 0.95, 0.95, 1.0, 0.75], font_pt=9.0)
    sd_rows = [["Mô hình (5 seeds)", "RMSE TB ± ĐLC", "Kỹ năng TB ± ĐLC", "RMSE Tổ hợp"]]
    for _, r in seed_df.iterrows():
        sd_rows.append(
            [
                str(r["Model"]),
                vn(f"{r['RMSE_seed_mean']:.4f} ± {r['RMSE_seed_sd']:.4f}"),
                vn(f"{r['SS_smart_seed_mean']*100:.2f}% ± {r['SS_smart_seed_sd']*100:.2f}%"),
                vn(f"{r['Ensemble_5Seed_RMSE']:.4f}"),
            ]
        )
    add_styled_table(sa5, 0.45, 4.18, 6.25, 1.45, sd_rows, col_widths=[1.55, 1.65, 1.75, 1.3], font_pt=9.2)
    add_bullets_box(
        sa5, 0.45, 5.78, 6.25, 1.35,
        "Đa cộng tuyến RH2M_t & Nhật ký chạy",
        [
            f"Mưa và mây hấp thụ trước tín hiệu giảm bức xạ trong boosting tuần tự; lưu đủ {len(bench_all)} lượt chạy (gồm 3 lỗi biên).",
        ],
        font_pt=11,
    )
    sa5.shapes.add_picture(str(figs / "fig07_shap_stability_and_groups.png"), Inches(6.85), Inches(1.35), width=Inches(6.1))
    set_notes(
        sa5,
        [
            "Dùng khi thầy hỏi về độ nhạy hạt giống ngẫu nhiên, thời gian chạy hoặc vì sao RH2M_t mang dấu dương nhỏ trên XGBoost.",
        ],
    )

    # ---------------- BACKUP SLIDE A6: CODE ARCHITECTURE & LIVE DEMO ----------------
    sa6 = prs.slides.add_slide(blank)
    add_header_banner(sa6, "DỰ PHÒNG A6", "Cấu trúc Mã nguồn Tái lập & 5 Phép kiểm thử Chống Rò rỉ", "13 / 13")
    add_bullets_box(
        sa6, 0.45, 1.15, 6.05, 5.8,
        "Tổ chức gói sản phẩm (_FileNguon.zip)",
        [
            "prereg/PreRegistration_DA10.md — Khóa giả thuyết tại commit bc6d524.",
            "data/raw/ — JSON gốc (header v2.10.5), CSV Đà Nẵng, Huế & SHA256SUMS.txt.",
            "src/ — Toàn bộ pipeline tải dữ liệu, đặc trưng, kiểm định, Conformal, TreeSHAP.",
            "notebooks/DA10_Solar_Forecasting_DaNang.ipynb — Chạy lại từ dữ liệu gốc.",
            "cards/ & ai_log/ — Data Card, Model Card 1 trang & Nhật ký AI minh bạch.",
        ],
        font_pt=12,
    )
    add_bullets_box(
        sa6, 6.75, 1.15, 6.13, 5.8,
        "5 bài kiểm thử trong tests/test_no_leakage.py",
        [
            "1. Ranh giới tách tập: max(Train.target_date) < min(Test.target_date) & bỏ 31/12/2023.",
            "2. Ràng buộc cột ngày t+1: chỉ có đúng 3 biến hình học thiên văn.",
            "3. Bất biến nhân quả: gây nhiễu dữ liệu > t nhưng ma trận X_t không đổi.",
            "4. Khoảng đệm gap = 1 ngăn chồng lấn nhãn mục tiêu giữa các lát cắt.",
            "5. Bộ chuẩn hóa và Climatology hoàn toàn độc lập với tập Test.",
        ],
        font_pt=12,
    )
    set_notes(
        sa6,
        [
            "Sẵn sàng mở Terminal chạy trực tiếp `pytest tests/test_no_leakage.py -v` trong 2 giây nếu thầy yêu cầu kiểm tra.",
        ],
    )

    with tempfile.TemporaryDirectory() as tmp_d:
        stage_pptx = Path(tmp_d) / out_pptx.name
        prs.save(str(stage_pptx))
        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        try:
            shutil.copy2(stage_pptx, out_pptx)
            print(f"Saved 13-slide presentation (1 Cover + 6 Main + 6 Backup) to {out_pptx}")
        except PermissionError:
            alt = project_root.parent / "DA10_3120225083_NguyenHuuLoc_Slide_v2.pptx"
            shutil.copy2(stage_pptx, alt)
            print(f"[NOTE] {out_pptx} is open; saved to {alt}")


if __name__ == "__main__":
    root = Path(__file__).resolve().parents[1]
    build_presentation(root, root.parent / "DA10_3120225083_NguyenHuuLoc" / "DA10_3120225083_NguyenHuuLoc_Slide.pptx")
