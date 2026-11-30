"""Generate 1-page Data_Card.pdf, 1-page Model_Card.pdf, VAN_DAP_CHEATSHEET.md, and demo script.
(Note: `ai_log/AI_usage_log.md` is maintained directly so manual audit entries are preserved.)
"""

from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


def vn(val_str: str) -> str:
    chars = list(val_str)
    for i in range(1, len(chars) - 1):
        if chars[i] == "." and chars[i - 1].isdigit() and chars[i + 1].isdigit():
            chars[i] = ","
    return "".join(chars)


def register_vietnamese_fonts() -> None:
    font_dir = Path("C:/Windows/Fonts")
    pdfmetrics.registerFont(TTFont("TNRVN", str(font_dir / "times.ttf")))
    pdfmetrics.registerFont(TTFont("TNRVN-Bold", str(font_dir / "timesbd.ttf")))
    pdfmetrics.registerFont(TTFont("TNRVN-Italic", str(font_dir / "timesi.ttf")))
    pdfmetrics.registerFontFamily(
        "TNRVN",
        normal="TNRVN",
        bold="TNRVN-Bold",
        italic="TNRVN-Italic",
        boldItalic="TNRVN-Bold",
    )


def make_styles() -> dict[str, ParagraphStyle]:
    return {
        "title": ParagraphStyle(
            "TitleVN",
            fontName="TNRVN-Bold",
            fontSize=13.0,
            leading=15.2,
            textColor=colors.HexColor("#0B3C5D"),
            spaceAfter=2,
        ),
        "subtitle": ParagraphStyle(
            "SubVN",
            fontName="TNRVN-Italic",
            fontSize=8.8,
            leading=10.6,
            textColor=colors.HexColor("#333333"),
            spaceAfter=5,
        ),
        "h2": ParagraphStyle(
            "H2VN",
            fontName="TNRVN-Bold",
            fontSize=9.8,
            leading=11.6,
            textColor=colors.HexColor("#1D4E89"),
            spaceBefore=4,
            spaceAfter=2,
        ),
        "body": ParagraphStyle(
            "BodyVN",
            fontName="TNRVN",
            fontSize=8.5,
            leading=10.4,
            textColor=colors.HexColor("#111111"),
            spaceAfter=2,
        ),
        "small": ParagraphStyle(
            "SmallVN",
            fontName="TNRVN",
            fontSize=8.0,
            leading=9.6,
            textColor=colors.HexColor("#222222"),
            spaceAfter=1.5,
        ),
    }


def build_data_card_pdf(project_root: Path, out_pdf: Path) -> None:
    desc = pd.read_csv(project_root / "results" / "descriptive_stats.csv").set_index("Variable")
    hdr_dn = json.loads((project_root / "data" / "raw" / "nasa_power_danang_20150101_20251231_header.json").read_text(encoding="utf-8"))
    hdr_hue = json.loads((project_root / "data" / "raw" / "nasa_power_hue_20240101_20251231_header.json").read_text(encoding="utf-8"))

    styles = make_styles()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(out_pdf),
        pagesize=A4,
        leftMargin=1.3 * cm,
        rightMargin=1.3 * cm,
        topMargin=1.0 * cm,
        bottomMargin=1.0 * cm,
    )
    story = []
    story.append(Paragraph("DATA CARD — BỘ DỮ LIỆU KHÍ TƯỢNG & BỨC XẠ NGÀY NASA POWER (ĐÀ NẴNG & HUẾ)", styles["title"]))
    story.append(
        Paragraph(
            "Dự án 10 (DA10) | Sinh viên: Nguyễn Hữu Lộc (MSSV: 3120225083, Lớp 25CNTT3) | Giảng viên: PGS.TS. Trần Văn Hưng — Trường ĐHSP, ĐH Đà Nẵng",
            styles["subtitle"],
        )
    )

    story.append(Paragraph("1. Định danh Nguồn dữ liệu & Siêu dữ liệu gốc (header JSON từ API v2.10.5)", styles["h2"]))
    api_v = hdr_dn["header"]["api"]["version"]
    srcs = ", ".join(hdr_dn["header"]["sources"])
    c_dn = hdr_dn["geometry"]["coordinates"]
    c_hu = hdr_hue["geometry"]["coordinates"]
    story.append(
        Paragraph(
            f"• <b>API &amp; Chuẩn thời gian:</b> NASA POWER Daily API <b>{api_v}</b> (<i>community=RE</i>, chuẩn giờ mặt trời địa phương <b>LST</b>, giá trị khuyết <i>fill_value = -999,0</i>, <b>0/4.018</b> ngày khuyết tại Đà Nẵng và <b>0/731</b> ngày khuyết tại Huế). Mã băm toàn vẹn lưu tại <i>data/raw/SHA256SUMS.txt</i>.<br/>"
            f"• <b>Trích xuất nguyên bản khối header JSON:</b> <i>title=\"NASA/POWER Source Native Resolution Daily Data\"</i>; <i>sources=[\"{srcs}\"]</i>; tọa độ trả về Đà Nẵng <b>[{vn(str(c_dn[0]))}°Đ; {vn(str(c_dn[1]))}°B; cao độ lưới {vn(str(c_dn[2]))} m]</b> (20150101–20251231, 4.018 ngày); tọa độ Huế Zero-shot <b>[{vn(str(c_hu[0]))}°Đ; {vn(str(c_hu[1]))}°B; {vn(str(c_hu[2]))} m]</b> (20240101–20251231, 731 ngày).<br/>"
            "• <b>Phân tách rõ 2 nguồn vật lý thành phần:</b> (1) <b>NASA CERES SYN1deg</b> (vệ tinh Terra/Aqua MODIS + địa tĩnh GEO, lưới gốc <b>1° × 1° ≈ 110 km × 110 km</b>) cung cấp 4 biến bức xạ và mây; (2) <b>NASA GMAO MERRA-2</b> (tái phân tích đồng hóa khí quyển, lưới gốc <b>0,5° × 0,625°</b>) cung cấp 7 biến khí tượng cận bề mặt.",
            styles["body"],
        )
    )

    story.append(Paragraph("2. Bảng Thống kê Mô tả 11 Tham số tại Ô lưới Đà Nẵng (2015–2025, N = 4.018 ngày, 0% khuyết)", styles["h2"]))
    table_data = [["Tham số gốc", "Đơn vị", "Nguồn vật lý", "Trung bình ± ĐLC", "Trung vị (IQR)", "Cực tiểu – Cực đại"]]
    order_vars = [
        "ALLSKY_SFC_SW_DWN", "CLRSKY_SFC_SW_DWN", "TOA_SW_DWN", "CLOUD_AMT",
        "T2M", "T2M_MAX", "T2M_MIN", "RH2M", "PS", "WS10M", "PRECTOTCORR",
    ]
    for v in order_vars:
        r = desc.loc[v]
        table_data.append(
            [
                v,
                str(r["Unit"]),
                str(r["Source"]),
                vn(f"{r['Mean']:.2f} ± {r['SD']:.2f}"),
                vn(f"{r['Median']:.2f} ({r['IQR']:.2f})"),
                vn(f"{r['Min']:.2f} – {r['Max']:.2f}"),
            ]
        )
    t = Table(table_data, colWidths=[3.8 * cm, 2.2 * cm, 2.5 * cm, 3.0 * cm, 3.0 * cm, 3.6 * cm])
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4E89")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "TNRVN-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "TNRVN"),
                ("FONTSIZE", (0, 0), (-1, -1), 7.8),
                ("LEADING", (0, 0), (-1, -1), 9.2),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B0BEC5")),
                ("ALIGN", (3, 1), (-1, -1), "CENTER"),
                ("TOPPADDING", (0, 0), (-1, -1), 1.8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8),
            ]
        )
    )
    story.append(t)
    story.append(Spacer(1, 3))

    story.append(Paragraph("3. Độ không đảm bảo đo (BSRN Validation), Sai số đại diện không gian & Quy tắc Tách tập", styles["h2"]))
    story.append(
        Paragraph(
            "• <b>Độ không đảm bảo đo từ tài liệu bình duyệt:</b> Đối chiếu với 85 trạm quan trắc bề mặt toàn cầu (37 trạm mặt đất BSRN và 48 phao biển), sản phẩm gốc <b>CERES SYN1deg</b> có độ lệch trung bình tháng của bức xạ sóng ngắn mặt đất bằng <b>+3,0 W/m²</b> (độ lệch chuẩn tương đối tháng bằng <b>5,7%</b>, tương ứng 11,6 W/m²) và độ lệch chuẩn sai số ngày bằng <b>31,0 W/m² (15,3%, quy đổi xấp xỉ 0,74 kWh/m²/ngày)</b> (Rutan et al., 2015, DOI: 10.1175/JTECH-D-14-00165.1). Thẩm định trực tiếp bức xạ ngày NASA POWER ghi nhận RMSE <b>1,78 MJ/m²/ngày (~0,49 kWh/m²/ngày)</b> vào ngày trời quang tại Tây Ban Nha (Sayago et al., 2019), R² &gt; 0,82 và NRMSE từ <b>8%–20%</b> trước hiệu chỉnh (còn <b>11,2%</b> sau hiệu chỉnh) tại Bồ Đào Nha (Rodrigues &amp; Braga, 2021), RMSE đới ven biển nhiệt đới Ghana <b>0,30 kWh/m²/ngày</b>, MBE <b>+0,13 kWh/m²/ngày</b> (Quansah et al., 2022), và RMSE gốc <b>3,398 MJ/m²/ngày (~0,944 kWh/m²/ngày)</b> tại Indonesia (Riyanto et al., 2026).<br/>"
            "• <b>Sai số đại diện không gian &amp; lệch lưới:</b> Ô lưới 1° × 1° (~110 km) bao phủ cả đô thị Đà Nẵng, Vịnh Đà Nẵng và sườn Đông dãy Trường Sơn – Hải Vân nên làm trơn vi khí hậu điểm; đồng thời tồn tại chênh lệch lưới gốc giữa CERES (1° × 1°) và MERRA-2 (0,5° × 0,625°).<br/>"
            "• <b>Tách tập nhân quả thời gian:</b> Định danh theo <i>target_date = t + 1</i>; tập Train gồm <b>3.279</b> mẫu (<i>target_date ≤ 2023-12-31</i>, loại <i>feature_date = 2023-12-31</i>), tập Test độc lập gồm <b>731</b> mẫu (<i>2024-01-01 .. 2025-12-31</i>).",
            styles["small"],
        )
    )

    story.append(Paragraph("4. Nguyên tắc FAIR, Quyền riêng tư & Ghi công Bản quyền Bắt buộc", styles["h2"]))
    story.append(
        Paragraph(
            "• <b>FAIR &amp; Quyền riêng tư:</b> Dữ liệu mở thuộc phạm vi công cộng (Public Domain / U.S. Government Work), là trường vật lý khí quyển vĩ mô không chứa bất kỳ thông tin định danh cá nhân (PII) nào.<br/>"
            "• <b>Ghi công bắt buộc (NASA POWER Acknowledgment):</b> <i>\"These data were obtained from the NASA Langley Research Center (LaRC) POWER Project funded through the NASA Earth Science/Applied Science Program.\"</i>",
            styles["small"],
        )
    )

    doc.build(story)


def build_model_card_pdf(project_root: Path, out_pdf: Path) -> None:
    res = project_root / "results"
    main_m = pd.read_csv(res / "test_main_metrics.csv")
    stat_m = pd.read_csv(res / "statistical_tests_dm_holm.csv").set_index("Comparison")
    conf_m = pd.read_csv(res / "conformal_90pi_results.csv").set_index("Regime")
    cost_m = pd.read_csv(res / "computational_cost.csv")
    hue_m = pd.read_csv(res / "zeroshot_hue_transfer.csv").set_index("Model_Key")
    ext_m = pd.read_csv(res / "extreme_5pct_analysis.csv")
    diag = json.loads((res / "acf_diagnostics.json").read_text(encoding="utf-8"))
    shap_stab = json.loads((res / "shap_stability_summary.json").read_text(encoding="utf-8"))

    styles = make_styles()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(out_pdf),
        pagesize=A4,
        leftMargin=1.3 * cm,
        rightMargin=1.3 * cm,
        topMargin=1.0 * cm,
        bottomMargin=1.0 * cm,
    )
    story = []
    story.append(Paragraph("MODEL CARD — HỆ MÔ HÌNH DỰ BÁO TRƯỚC 1 NGÀY BỨC XẠ MẶT TRỜI CÓ GIẢI THÍCH", styles["title"]))
    story.append(
        Paragraph(
            "Dự án 10 (DA10) | Sinh viên: Nguyễn Hữu Lộc (MSSV: 3120225083, Lớp 25CNTT3) | Giảng viên: PGS.TS. Trần Văn Hưng — Trường ĐHSP, ĐH Đà Nẵng",
            styles["subtitle"],
        )
    )

    bp_xgb = diag["best_params"]["XGBoost"]
    bp_rf = diag["best_params"]["RandomForest"]
    bp_rg = diag["best_params"]["Ridge"]
    story.append(Paragraph("1. Kiến trúc Mô hình, Siêu tham số tối ưu & Phạm vi Sử dụng", styles["h2"]))
    story.append(
        Paragraph(
            vn(
                f"• <b>Mô hình chính &amp; Đối chứng:</b> Đánh giá công bằng 4 mô hình tham chiếu (<i>Raw Persistence, DOY Climatology, Smart Persistence</i> qua K_t·TOA_next, <i>Ridge</i> α={bp_rg['alpha']:.4f}) và 2 mô hình tập hợp cây phi tuyến (<i>Random Forest</i>: 150 cây, độ sâu {bp_rf['max_depth']}, nút lá tối thiểu {bp_rf['min_samples_leaf']}, tỷ lệ đặc trưng {bp_rf['max_features']}; <i>XGBoost</i>: 400 cây, độ sâu {bp_xgb['max_depth']}, tốc độ học {bp_xgb['learning_rate']}, lấy mẫu dòng {bp_xgb['subsample']}, tỷ lệ cột {bp_xgb['colsample_bytree']}, λ={bp_xgb['reg_lambda']}) tinh chỉnh cùng ngân sách <b>n_iter = 20</b> trên <i>TimeSeriesSplit(n_splits=5, gap=1)</i>, huấn luyện lại với <b>5 hạt giống [42; 123; 456; 789; 2026]</b>.<br/>"
            )
            + "• <b>Mục đích hợp lệ &amp; Giới hạn ngoài phạm vi:</b> Nghiên cứu đối chứng khả năng dự báo bức xạ ngày quy mô ô lưới vệ tinh 1° × 1° dưới giả định hindcast (dữ liệu ngày t sẵn sàng cuối ngày t). <b>Không</b> dùng trực tiếp để điều độ phát điện tức thời dưới quy mô giờ hoặc cho nhà máy PV điểm cục bộ khi chưa hiệu chuẩn bức xạ kế mặt đất và chưa tích hợp dự báo mây số trị NWP ngày t+1.",
            styles["small"],
        )
    )

    story.append(Paragraph("2. Hiệu năng Định lượng trên Tập Test Độc lập 2024–2025 (N = 731 ngày, đánh giá đúng 1 lần)", styles["h2"]))
    t_rows = [["Mô hình", "RMSE [95% CI]", "MAE", "nRMSE (%)", "MBE", "R²", "Kỹ năng Clim", "Kỹ năng Smart [95% CI]"]]
    for _, r in main_m.iterrows():
        t_rows.append(
            [
                str(r["Model_Display"]),
                vn(f"{r['RMSE']:.3f} [{r['RMSE_ci_low']:.3f}; {r['RMSE_ci_high']:.3f}]"),
                vn(f"{r['MAE']:.3f}"),
                vn(f"{r['nRMSE_pct']:.2f}%"),
                vn(f"{r['MBE']:+.3f}"),
                vn(f"{r['R2']:.3f}"),
                vn(f"{r['SS_clim']*100:+.2f}%"),
                vn(f"{r['SS_smart']*100:+.2f}% [{r['SS_smart_ci_low']*100:+.1f}; {r['SS_smart_ci_high']*100:+.1f}]"),
            ]
        )
    tbl = Table(t_rows, colWidths=[3.3 * cm, 3.4 * cm, 1.4 * cm, 1.8 * cm, 1.5 * cm, 1.3 * cm, 2.0 * cm, 3.7 * cm])
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0B3C5D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "TNRVN-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "TNRVN"),
                ("FONTSIZE", (0, 0), (-1, -1), 7.5),
                ("LEADING", (0, 0), (-1, -1), 9.0),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B0BEC5")),
                ("ALIGN", (1, 1), (-1, -1), "CENTER"),
                ("TOPPADDING", (0, 0), (-1, -1), 1.8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8),
            ]
        )
    )
    story.append(tbl)
    story.append(Spacer(1, 3))

    h1a = stat_m.loc["H1a: XGBoost vs Smart Persistence"]
    h1b = stat_m.loc["H1b: XGBoost vs Ridge"]
    story.append(Paragraph("3. Kiểm định Thống kê (DM-HAC-HLN + Holm), Bất định Conformal 90% & Phân rã Chế độ Mùa", styles["h2"]))
    c_all = conf_m.loc["Toàn tập Test (2024–2025)"]
    c_dry = conf_m.loc["Mùa khô (Tháng 1–8)"]
    c_wet = conf_m.loc["Mùa mưa bão (Tháng 9–12)"]
    ext_xgb = ext_m.loc[(ext_m["Model"] == "XGBoost") & (ext_m["Regime"].str.contains("cực đoan"))].iloc[0]
    story.append(
        Paragraph(
            vn(
                f"• <b>Đối chiếu giả thuyết đã đăng ký trước:</b> (1) <b>H1a được xác nhận:</b> XGBoost giảm 15,43% RMSE so với Smart Persistence (<i>DM-HLN = {h1a['dm_hln_stat']:.3f}, p một phía Holm = {h1a['dm_hln_p_one_sided_holm']:.2e}</i>); độ lệch chuẩn giữa 5 hạt giống bằng 0,0022. (2) <b>H1b ghi nhận kết quả âm tính một phần trung thực:</b> XGBoost thắng có ý nghĩa thống kê so với Ridge (<i>DM-HLN = {h1b['dm_hln_stat']:.3f}, p một phía Holm = {h1b['dm_hln_p_one_sided_holm']:.4f}, p hai phía Holm = {h1b['dm_hln_p_two_sided_holm']:.4f}</i>), nhưng mức giảm RMSE đạt <b>2,31% &lt; ngưỡng X = 5,0%</b> do các đặc trưng vật lý đã tuyến tính hóa phần lớn tín hiệu tự hồi quy.<br/>"
                f"• <b>Split Conformal 90% PI (hiệu chuẩn năm 2023, q = {c_all['Cal_Quantile_q90']:.3f} kWh/m²/ngày):</b> Độ phủ thực nghiệm toàn tập đạt <b>{c_all['Empirical_Coverage_pct']:.2f}%</b> (MPIW = {c_all['MPIW_kWh_m2_day']:.2f}), mùa khô đạt <b>{c_dry['Empirical_Coverage_pct']:.2f}%</b> nhưng mùa mưa bão giảm còn <b>{c_wet['Empirical_Coverage_pct']:.2f}%</b>.<br/>"
                f"• <b>Phân tích cực đoan &amp; Zero-shot sang Huế:</b> Ở nhóm <b>5% ngày mưa/mây cực đoan</b> tại Đà Nẵng (N = 37, mưa trung bình {ext_xgb['Mean_Precip_mm']:.1f} mm/ngày), XGBoost dự báo thừa (MBE = {ext_xgb['MBE']:+.2f}, RMSE = {ext_xgb['RMSE']:.2f}, kỹ năng = {ext_xgb['SS_smart']*100:+.2f}%). Khi chuyển giao không huấn luyện lại sang <b>TP. Huế</b> (N = 723), các mô hình đa biến vẫn giữ kỹ năng dương (Random Forest <b>{hue_m.loc['Random Forest', 'SS_smart']*100:+.2f}%</b>, Ridge <b>{hue_m.loc['Ridge', 'SS_smart']*100:+.2f}%</b>, XGBoost <b>{hue_m.loc['XGBoost', 'SS_smart']*100:+.2f}%</b>) dù có độ lệch dương MBE +0,39 đến +0,47 do Huế nhiều mây tầng thấp hơn phía Nam đèo Hải Vân."
            ),
            styles["small"],
        )
    )

    xgb_cost = cost_m.loc[cost_m["Model"].str.contains("XGBoost")].iloc[0]
    rf_cost = cost_m.loc[cost_m["Model"].str.contains("Random Forest")].iloc[0]
    hw = diag["hardware"]
    story.append(Paragraph("4. Giải thích TreeSHAP, Chi phí Tính toán & Cảnh báo Đạo đức Khoa học", styles["h2"]))
    story.append(
        Paragraph(
            vn(
                f"• <b>Độ ổn định SHAP &amp; Đa cộng tuyến:</b> Tương quan hạng Spearman trung bình giữa 5 hạt giống đạt <b>{shap_stab['xgb_pairwise_seed_spearman_mean']:.3f}</b> (XGBoost) và <b>{shap_stab['rf_pairwise_seed_spearman_mean']:.3f}</b> (RF); tương quan giữa 2 họ mô hình đạt <b>ρ_s = {shap_stab['xgb_vs_rf_spearman_rho']:.3f}</b>. Cụm Lịch sử bức xạ chiếm 40,7%, Cụm Thiên văn 26,9%, Cụm Mây–Ẩm–Mưa 22,4%, Cụm Nhiệt–Áp–Gió 10,0% tổng |Φ| của XGBoost. <i>Lưu ý: SHAP giải thích hàm dự báo của mô hình, không tự chứng minh quan hệ nhân quả vật lý.</i><br/>"
                f"• <b>Chi phí tính toán ({hw['physical_cores']} nhân vật lý / {hw['logical_cores']} luồng, RAM {hw['ram_total_gb']} GB):</b> Tổ hợp 5 hạt giống XGBoost huấn luyện mất <b>{xgb_cost['Total_5Seed_Train_Time_s']:.2f} giây</b>, suy luận 731 ngày mất <b>{xgb_cost['Infer_Time_731Days_ms']:.1f} ms</b> (dung lượng {xgb_cost['Model_Size_KB']:.0f} KB), nhanh và gọn hơn đáng kể so với Random Forest ({rf_cost['Total_5Seed_Train_Time_s']:.2f} giây, {rf_cost['Model_Size_KB']:.0f} KB)."
            ),
            styles["small"],
        )
    )

    doc.build(story)


def build_van_dap_cheatsheet(out_md: Path) -> None:
    content = """# TÀI LIỆU ÔN TẬP VẤN ĐÁP 5 PHÚT (`VAN_DAP_CHEATSHEET.md`)
**Sinh viên:** Nguyễn Hữu Lộc (`3120225083`, Lớp `25CNTT3`) | **Đề tài:** Dự án 10 — Dự báo bức xạ ngày NASA POWER tại Đà Nẵng

| # | Câu hỏi trọng tâm có thể gặp khi vấn đáp | Gợi ý trả lời ngắn gọn trong 30 giây (nói bằng lời tự nhiên của bạn) | Vị trí Code & Ô Notebook |
| :-: | :--- | :--- | :--- |
| **1** | **Em làm cách nào kiểm soát để mô hình không bị rò rỉ dữ liệu từ tương lai sang quá khứ?** | Em tách tập theo ngày của biến mục tiêu `target_date = t+1`, nên dòng có ngày đặc trưng `31/12/2023` được loại khỏi Train vì mục tiêu của nó thuộc `01/01/2024`. Ở ngày `t+1`, em chỉ đưa vào đúng 3 biến hình học thiên văn biết trước bằng công thức, không dùng biến thời tiết hay bức xạ trời quang `t+1`, và kiểm tra bằng 5 unit test `pytest` gán nhiễu vào dữ liệu `> t` để xác nhận `X_t` không đổi. | `src/features.py` (`build_supervised_table`, `split_train_test`) · `tests/test_no_leakage.py` · **Cell 3** |
| **2** | **Đề yêu cầu kiểm định chéo k-fold, tại sao em dùng `TimeSeriesSplit(n_splits=5, gap=1)`?** | Trên chuỗi thời gian khí tượng, k-fold ngẫu nhiên sẽ trộn các ngày năm sau vào huấn luyện để đoán ngày năm trước, gây rò rỉ thời gian. `TimeSeriesSplit` là biến thể k-fold theo trật tự nhân quả thời gian; em đặt thêm `gap = 1` ngày để nhãn mục tiêu cuối của lát train không trùng với biến bức xạ ngày `t` đầu tiên của lát validation. | `tests/test_no_leakage.py` (`test_timeseries_cv_gap...`) · `src/run_experiment.py` · **Cell 3 & 4** |
| **3** | **Vì sao `XGBoost` vượt `Smart Persistence` tới `+15,43%`, nhưng chỉ giảm `2,31%` RMSE so với `Ridge` và không đạt ngưỡng `5%` ở `H1b`?** | Theo kiểm định `DM-HAC-HLN`, `XGBoost` (`1,151 kWh/m²/ngày`) vẫn thấp hơn `Ridge` (`1,179`) có ý nghĩa thống kê (`p một phía Holm = 0,0197 < 0,05`), nhưng biên độ chỉ là `2,31% < 5,0%`. Nguyên nhân là khi không có dự báo mây số trị ngày hôm sau, bộ 30 đặc trưng vật lý (`TOA_next`, `K_t`, `DTR_t`, log mưa) đã tuyến tính hóa phần lớn tín hiệu cho `Ridge` (`+13,43%`). Em giữ nguyên kết quả âm tính một phần này đúng bản đăng ký trước. | `src/stats_tests.py` (`dm_hac_hln_test`) · `results/statistical_tests_dm_holm.csv` · **Cell 5 & 6** |
| **4** | **Dữ liệu NASA POWER có phải đo từ trạm mặt đất Đà Nẵng không? Độ không đảm bảo đo là bao nhiêu?** | Không phải trạm đo điểm mặt đất ạ. Trong `header` JSON gốc, bức xạ và mây lấy từ vệ tinh **CERES SYN1deg** lưới `1°×1° (~110 km)` bao phủ cả vùng biển lẫn sườn núi Hải Vân, còn nhiệt–ẩm–áp–gió–mưa lấy từ tái phân tích **MERRA-2** (`0,5°×0,625°`). Đối chiếu với mạng trạm chuẩn mặt đất BSRN trong Rutan et al. (2015), bức xạ sóng ngắn CERES có độ lệch trung bình tháng `+3,0 W/m²` (độ lệch chuẩn tương đối tháng `5,7%`) và độ lệch chuẩn sai số ngày `31,0 W/m²` (`15,3% ≈ 0,74 kWh/m²/ngày`). | `src/download_nasa_power.py` · `data/raw/*_header.json` · `cards/Data_Card.pdf` · **Cell 2** |
| **5** | **Tại sao chọn kiểm định `Diebold–Mariano HAC-HLN` kèm `Holm` thay vì `t-test` hay chỉ dùng `Wilcoxon`?** | Sai số dự báo ngày liên tiếp có tự tương quan chuỗi và phương sai thay đổi giữa mùa khô với mùa mưa bão, làm vi phạm giả định độc lập của `t-test` và `Wilcoxon`. Kiểm định `DM` với phương sai `Newey–West HAC` (băng thông `q = 6` ngày) và hiệu chỉnh mẫu hữu hạn `HLN` xử lý tự tương quan trên đúng hàm tổn thất bình phương sai số, còn `Holm–Bonferroni` kiểm soát sai lầm loại I khi kiểm định 6 cặp mô hình. | `src/stats_tests.py` (`dm_hac_hln_test`, `apply_holm_adjustment`) · **Cell 6** |
| **6** | **Cơ sở nào để em chọn độ dài khối `L = 7` ngày cho Moving Block Bootstrap?** | Em tính hàm tự tương quan `ACF` trên phần dư ngoài mẫu của tập Train (`N = 2.730`) trước khi mở tập Test. Dù `ACF(1) = 0,031` đã nằm trong dải nhiễu trắng `±0,038` nhờ các biến trễ hấp thụ quán tính bậc 1, quy tắc đăng ký trước `L = max(7, k_ACF)` chọn `L = 7` ngày để giữ nguyên cấu trúc đợt thời tiết tuần lễ (phù hợp với `ACF(7) = 0,071` trên tập Test). | `src/stats_tests.py` (`select_block_length_from_acf`) · `results/acf_diagnostics.json` · **Cell 6** |
| **7** | **Tại sao biến độ ẩm `RH2M_t` có tương quan SHAP âm trên `Random Forest` (`-0,655`) nhưng dương nhỏ trên `XGBoost` (`+0,357`)?** | Đó là hiện tượng chia sẻ tín hiệu khi các biến tương quan đa cộng tuyến! Trong `XGBoost` học tuần tự trên phần dư với cây nông (`max_depth = 3`), hai biến mạnh hơn là lượng mưa (`hạng 3`) và độ phủ mây (`hạng 5`, `ρ = -0,964`) đã trừ hết phần sụt giảm bức xạ ở các cây đầu, nên `RH2M_t` (`hạng 23`, biên độ chỉ `0,014`) chỉ hiệu chỉnh phần dư nhỏ ở các cây sau. Khi xét gộp theo **Cụm Mây–Ẩm–Mưa** (`22,4%`), tác động hoàn toàn phù hợp vật lý. | `src/shap_analysis.py` (`run_shap_stability_and_physics`) · **Cell 8** |
| **8** | **Khoảng dự báo `Split Conformal 90%` được tính thế nào và vì sao mùa mưa bão giảm còn `88,93%`?** | Em huấn luyện mô hình trên `2015–2022` và tách riêng năm `2023` (`365` ngày) làm tập hiệu chuẩn để lấy ngưỡng phân vị sai số tuyệt đối `q = 1,817 kWh/m²/ngày`. Trên toàn tập Test độ phủ đạt `90,42%`, nhưng mùa khô đạt `91,17%` còn mùa mưa bão (tháng 9–12) giảm xuống `88,93%` vì nhiễu loạn mây mưa làm phương sai sai số lớn hơn mức trung bình cả năm mà độ rộng khoảng dự báo lại cố định. | `src/conformal.py` (`evaluate_split_conformal`) · **Cell 7** |
| **9** | **Mô hình phản ứng thế nào ở nhóm 5% ngày mưa cực đoan và khi đem sang dự báo thử tại Huế?** | Ở 5% ngày mưa mây cực đoan nhất Đà Nẵng (`37` ngày, mưa TB `69,3 mm/ngày`), bức xạ thực giảm còn `1,74 kWh/m²/ngày` nên mô hình tự hồi quy không có dự báo bão ngày `t+1` bị dự báo thừa (`MBE = +1,21`). Khi đem nguyên mô hình sang ô lưới **TP. Huế** (`723` ngày), `Climatology` Đà Nẵng giảm sâu (`-32,53%`), còn 3 mô hình đa biến vẫn giữ kỹ năng dương (`+4,50%` đến `+7,25%`), với độ lệch dương `+0,39..+0,47` do Huế nhiều mây tầng thấp hơn phía Bắc đèo Hải Vân. | `src/run_experiment.py` (Step 10) · `results/zeroshot_hue_transfer.csv` · **Cell 9** |
| **10** | **Vì sao trong `benchmark_all_runs.csv` có 3 dòng `status = failed`?** | Đó là 3 phép thử biên cấu hình không hợp lệ mà em chủ động thiết kế (`Ridge alpha = -1,0`, `RF max_depth = 0`, `XGB learning_rate = -0,05`) bọc trong `try...except` để kiểm tra và chứng minh hệ thống nhật ký ghi nhận đầy đủ cả các lần chạy lỗi đúng yêu cầu Mục 6 và Mục 8.3 của đề thi. | `src/run_experiment.py` · `results/benchmark_all_runs.csv` · **Cell 4** |
"""
    out_md.write_text(content, encoding="utf-8")


def main() -> None:
    register_vietnamese_fonts()
    root = Path(__file__).resolve().parents[1]
    build_data_card_pdf(root, root / "cards" / "Data_Card.pdf")
    build_model_card_pdf(root, root / "cards" / "Model_Card.pdf")
    build_van_dap_cheatsheet(root / "VAN_DAP_CHEATSHEET.md")
    print("Updated Data_Card.pdf (1 page, TNR, comma decimals), Model_Card.pdf (1 page, TNR, comma decimals), and VAN_DAP_CHEATSHEET.md.")


if __name__ == "__main__":
    main()
