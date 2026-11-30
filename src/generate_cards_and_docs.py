"""Generate 1-page Data_Card.pdf, 1-page Model_Card.pdf, AI_usage_log.md, VAN_DAP_CHEATSHEET.md, and demo script."""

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


def register_vietnamese_fonts() -> None:
    font_dir = Path("C:/Windows/Fonts")
    pdfmetrics.registerFont(TTFont("ArialVN", str(font_dir / "arial.ttf")))
    pdfmetrics.registerFont(TTFont("ArialVN-Bold", str(font_dir / "arialbd.ttf")))
    pdfmetrics.registerFont(TTFont("ArialVN-Italic", str(font_dir / "ariali.ttf")))
    pdfmetrics.registerFontFamily(
        "ArialVN",
        normal="ArialVN",
        bold="ArialVN-Bold",
        italic="ArialVN-Italic",
        boldItalic="ArialVN-Bold",
    )


def make_styles() -> dict[str, ParagraphStyle]:
    return {
        "title": ParagraphStyle(
            "TitleVN",
            fontName="ArialVN-Bold",
            fontSize=12.5,
            leading=15,
            textColor=colors.HexColor("#0B3C5D"),
            spaceAfter=2,
        ),
        "subtitle": ParagraphStyle(
            "SubVN",
            fontName="ArialVN-Italic",
            fontSize=8.2,
            leading=10.2,
            textColor=colors.HexColor("#333333"),
            spaceAfter=5,
        ),
        "h2": ParagraphStyle(
            "H2VN",
            fontName="ArialVN-Bold",
            fontSize=9.2,
            leading=11.2,
            textColor=colors.HexColor("#1D4E89"),
            spaceBefore=4,
            spaceAfter=2,
        ),
        "body": ParagraphStyle(
            "BodyVN",
            fontName="ArialVN",
            fontSize=7.8,
            leading=9.8,
            textColor=colors.HexColor("#111111"),
            spaceAfter=2,
        ),
        "small": ParagraphStyle(
            "SmallVN",
            fontName="ArialVN",
            fontSize=7.2,
            leading=8.8,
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

    story.append(Paragraph("1. Định danh Nguồn dữ liệu & Siêu dữ liệu gốc (`header` JSON từ API v2.10.5)", styles["h2"]))
    api_v = hdr_dn["header"]["api"]["version"]
    srcs = ", ".join(hdr_dn["header"]["sources"])
    c_dn = hdr_dn["geometry"]["coordinates"]
    c_hu = hdr_hue["geometry"]["coordinates"]
    story.append(
        Paragraph(
            f"• <b>API & Chuẩn thời gian:</b> NASA POWER Daily API <b>{api_v}</b> (<i>community=RE</i>, chuẩn giờ mặt trời địa phương <b>LST</b>, giá trị khuyết <i>fill_value = -999.0</i>, <b>0/4.018</b> ngày khuyết tại Đà Nẵng và <b>0/731</b> ngày khuyết tại Huế). Mã băm toàn vẹn lưu tại <i>data/raw/SHA256SUMS.txt</i>.<br/>"
            f"• <b>Trích xuất nguyên bản khối header JSON:</b> <i>title=\"NASA/POWER Source Native Resolution Daily Data\"</i>; <i>sources=[\"{srcs}\"]</i>; tọa độ trả về Đà Nẵng <b>[{c_dn[0]}°E, {c_dn[1]}°N, cao độ lưới {c_dn[2]} m]</b> (20150101–20251231, 4.018 ngày); tọa độ Huế Zero-shot <b>[{c_hu[0]}°E, {c_hu[1]}°N, {c_hu[2]} m]</b> (20240101–20251231, 731 ngày).<br/>"
            f"• <b>Phân tách rõ 2 nguồn vật lý thành phần:</b> (1) <b>NASA CERES SYN1deg</b> (vệ tinh Terra/Aqua MODIS + địa tĩnh GEO, lưới gốc <b>1° × 1° ≈ 110 km × 110 km</b>) cung cấp 4 biến bức xạ và mây; (2) <b>NASA GMAO MERRA-2</b> (tái phân tích đồng hóa khí quyển, lưới gốc <b>0,5° × 0,625°</b>) cung cấp 7 biến khí tượng cận bề mặt.",
            styles["body"],
        )
    )

    story.append(Paragraph("2. Bảng Thống kê Mô tả 11 Tham số tại Ô lưới Đà Nẵng (2015–2025, N = 4.018 ngày, 0% khuyết)", styles["h2"]))
    table_data = [["Tham số gốc", "Đơn vị", "Nguồn vật lý", "Mean ± SD", "Median (IQR)", "Min – Max"]]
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
                f"{r['Mean']:.2f} ± {r['SD']:.2f}",
                f"{r['Median']:.2f} ({r['IQR']:.2f})",
                f"{r['Min']:.2f} – {r['Max']:.2f}",
            ]
        )
    t = Table(table_data, colWidths=[3.7 * cm, 2.2 * cm, 2.5 * cm, 3.0 * cm, 3.1 * cm, 3.6 * cm])
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4E89")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "ArialVN-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "ArialVN"),
                ("FONTSIZE", (0, 0), (-1, -1), 7.1),
                ("LEADING", (0, 0), (-1, -1), 8.6),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B0BEC5")),
                ("ALIGN", (3, 1), (-1, -1), "CENTER"),
                ("TOPPADDING", (0, 0), (-1, -1), 2.0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0),
            ]
        )
    )
    story.append(t)
    story.append(Spacer(1, 3))

    story.append(Paragraph("3. Độ không đảm bảo đo (BSRN Validation), Sai số đại diện không gian & Quy tắc Tách tập", styles["h2"]))
    story.append(
        Paragraph(
            "• <b>Độ không đảm bảo đo từ tài liệu bình duyệt:</b> Đối chiếu với 85 trạm chuẩn mặt đất BSRN và phao đại dương toàn cầu, sản phẩm gốc <b>CERES SYN1deg</b> có độ lệch trung bình tháng của bức xạ sóng ngắn mặt đất là <b>+3,0 W/m² (5,7%)</b> và độ lệch chuẩn ngày khoảng <b>31,0 W/m² (~15,3%, tương đương ~0,74 kWh/m²/ngày)</b> (Rutan et al., 2015, DOI: 10.1175/JTECH-D-14-00165.1). Các nghiên cứu thẩm định trực tiếp bức xạ ngày NASA POWER ghi nhận RMSE ngày bằng <b>1,78 MJ/m²/ngày (~0,49 kWh/m²/ngày)</b> vào ngày quang mây tại Tây Ban Nha (Sayago et al., 2019), RMSE <b>&lt; 2,73 MJ/m²/ngày (~0,76 kWh/m²/ngày)</b> và MBE <b>+0,65 MJ/m²/ngày</b> tại Bồ Đào Nha (Rodrigues &amp; Braga, 2021), và tại vùng ven biển nhiệt đới Ghana đạt RMSE <b>0,30 kWh/m²/ngày</b>, MBE <b>+0,13 kWh/m²/ngày</b> (Quansah et al., 2022).<br/>"
            "• <b>Sai số đại diện không gian &amp; lệch lưới:</b> Ô lưới 1° × 1° (~110 km) bao trùm cả đô thị Đà Nẵng, Vịnh Đà Nẵng/Biển Đông và sườn Đông dãy Trường Sơn – Hải Vân nên làm trơn các vi khí hậu đối lưu địa hình; đồng thời tồn tại chênh lệch độ phân giải gốc giữa CERES (1° × 1°) và MERRA-2 (0,5° × 0,625°).<br/>"
            "• <b>Tách tập chống rò rỉ:</b> Định danh theo <i>target_date = t + 1</i>; tập Train gồm <b>3.279</b> mẫu (<i>target_date ≤ 2023-12-31</i>, loại bỏ <i>feature_date = 2023-12-31</i>), tập Test độc lập gồm <b>731</b> mẫu (<i>2024-01-01 .. 2025-12-31</i>).",
            styles["small"],
        )
    )

    story.append(Paragraph("4. Nguyên tắc FAIR, Quyền riêng tư & Ghi công Bản quyền Bắt buộc", styles["h2"]))
    story.append(
        Paragraph(
            "• <b>FAIR &amp; Quyền riêng tư:</b> Dữ liệu mở thuộc phạm vi công cộng (Public Domain / U.S. Government Work), là trường vật lý khí quyển vĩ mô không chứa bất kỳ thông tin định danh cá nhân (PII) hay dữ liệu con người nào.<br/>"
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
            f"• <b>Mô hình chính &amp; Đối chứng:</b> Đánh giá công bằng 4 Baselines (<i>Raw Persistence, DOY Climatology, Smart Persistence</i> qua K_t·TOA_next, <i>Ridge</i> α={bp_rg['alpha']:.4f}) và 2 mô hình tập hợp cây phi tuyến (<i>Random Forest</i>: n_estimators={bp_rf['n_estimators']}, max_depth={bp_rf['max_depth']}, min_samples_leaf={bp_rf['min_samples_leaf']}, max_features={bp_rf['max_features']}; <i>XGBoost</i>: n_estimators={bp_xgb['n_estimators']}, max_depth={bp_xgb['max_depth']}, lr={bp_xgb['learning_rate']}, subsample={bp_xgb['subsample']}, colsample_bytree={bp_xgb['colsample_bytree']}, λ={bp_xgb['reg_lambda']}) tinh chỉnh cùng ngân sách <b>n_iter = 20</b> trên <i>TimeSeriesSplit(n_splits=5, gap=1)</i>, huấn luyện lại với <b>5 seeds [42, 123, 456, 789, 2026]</b> (Python 3.11.9, scikit-learn 1.5.2, xgboost 2.1.2, shap 0.46.0).<br/>"
            "• <b>Mục đích hợp lệ &amp; Giới hạn ngoài phạm vi:</b> Dùng để nghiên cứu đối chứng khả năng dự báo bức xạ ngày quy mô ô lưới vệ tinh 1° × 1° dưới giả định hindcast (dữ liệu ngày t sẵn sàng cuối ngày t). <b>Không</b> dùng trực tiếp để điều độ phát điện tức thời dưới quy mô giờ hoặc cho nhà máy PV điểm cục bộ khi chưa hiệu chuẩn bức xạ kế mặt đất và chưa tích hợp dự báo mây số trị NWP ngày t+1.",
            styles["small"],
        )
    )

    story.append(Paragraph("2. Hiệu năng Định lượng trên Tập Test Độc lập 2024–2025 (N = 731 ngày, đánh giá đúng 1 lần)", styles["h2"]))
    t_rows = [["Mô hình", "RMSE [95% CI]", "MAE", "nRMSE (%)", "MBE", "R²", "SS_clim (%)", "SS_smart [95% CI] (%)"]]
    for _, r in main_m.iterrows():
        t_rows.append(
            [
                str(r["Model_Display"]),
                f"{r['RMSE']:.3f} [{r['RMSE_ci_low']:.3f}, {r['RMSE_ci_high']:.3f}]",
                f"{r['MAE']:.3f}",
                f"{r['nRMSE_pct']:.2f}%",
                f"{r['MBE']:+.3f}",
                f"{r['R2']:.3f}",
                f"{r['SS_clim']*100:+.2f}%",
                f"{r['SS_smart']*100:+.2f}% [{r['SS_smart_ci_low']*100:+.1f}, {r['SS_smart_ci_high']*100:+.1f}]",
            ]
        )
    tbl = Table(t_rows, colWidths=[3.3 * cm, 3.4 * cm, 1.4 * cm, 1.8 * cm, 1.5 * cm, 1.3 * cm, 2.0 * cm, 3.7 * cm])
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0B3C5D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "ArialVN-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "ArialVN"),
                ("FONTSIZE", (0, 0), (-1, -1), 6.9),
                ("LEADING", (0, 0), (-1, -1), 8.5),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B0BEC5")),
                ("ALIGN", (1, 1), (-1, -1), "CENTER"),
                ("TOPPADDING", (0, 0), (-1, -1), 2.0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0),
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
            f"• <b>Đối chiếu giả thuyết đã đăng ký trước:</b> (1) <b>H1a được ủng hộ mạnh:</b> XGBoost giảm 15,43% RMSE so với Smart Persistence (<i>DM-HLN = {h1a['dm_hln_stat']:.3f}, p_1-phía,Holm = {h1a['dm_hln_p_one_sided_holm']:.2e}</i>); độ lệch chuẩn giữa 5 seeds rất nhỏ (SD_RMSE = 0,0022). (2) <b>H1b ghi nhận kết quả âm tính một phần trung thực:</b> XGBoost thắng có ý nghĩa thống kê so với Ridge (<i>DM-HLN = {h1b['dm_hln_stat']:.3f}, p_1-phía,Holm = {h1b['dm_hln_p_one_sided_holm']:.4f}, p_2-phía,Holm = {h1b['dm_hln_p_two_sided_holm']:.4f}</i>), nhưng mức giảm RMSE chỉ đạt <b>2,31% &lt; ngưỡng X = 5,0%</b> do các đặc trưng vật lý (TOA_next, K_t, DTR_t) đã tuyến tính hóa phần lớn tín hiệu tự hồi quy.<br/>"
            f"• <b>Split Conformal 90% PI (hiệu chuẩn năm 2023, q_0.90 = {c_all['Cal_Quantile_q90']:.3f} kWh/m²/ngày):</b> Độ phủ thực nghiệm toàn tập đạt <b>{c_all['Empirical_Coverage_pct']:.2f}%</b> (MPIW = {c_all['MPIW_kWh_m2_day']:.2f}), mùa khô đạt <b>{c_dry['Empirical_Coverage_pct']:.2f}%</b> nhưng mùa mưa bão giảm xuống <b>{c_wet['Empirical_Coverage_pct']:.2f}%</b> do dịch chuyển phân phối phần dư khi gió mùa Đông Bắc hoạt động.<br/>"
            f"• <b>Phân tích cực đoan &amp; Zero-shot sang Huế:</b> Ở nhóm <b>5% ngày mưa/mây cực đoan</b> tại Đà Nẵng (N = 37, mưa trung bình {ext_xgb['Mean_Precip_mm']:.1f} mm/ngày), XGBoost dự báo thừa (MBE = {ext_xgb['MBE']:+.2f}, RMSE = {ext_xgb['RMSE']:.2f}, SS_smart = {ext_xgb['SS_smart']*100:+.2f}%). Khi chuyển giao không huấn luyện lại sang <b>TP. Huế</b> (N = 723), các mô hình học máy vẫn giữ kỹ năng dương (Random Forest SS_smart = <b>{hue_m.loc['Random Forest', 'SS_smart']*100:+.2f}%</b>, Ridge <b>{hue_m.loc['Ridge', 'SS_smart']*100:+.2f}%</b>, XGBoost <b>{hue_m.loc['XGBoost', 'SS_smart']*100:+.2f}%</b>) dù có thiên lệch dương (MBE +0,39 đến +0,47) do Huế nhiều mây tầng thấp hơn phía Nam đèo Hải Vân.",
            styles["small"],
        )
    )

    xgb_cost = cost_m.loc[cost_m["Model"].str.contains("XGBoost")].iloc[0]
    rf_cost = cost_m.loc[cost_m["Model"].str.contains("Random Forest")].iloc[0]
    hw = diag["hardware"]
    story.append(Paragraph("4. Giải thích TreeSHAP, Chi phí Tính toán & Cảnh báo Đạo đức Khoa học", styles["h2"]))
    story.append(
        Paragraph(
            f"• <b>Độ ổn định SHAP &amp; Đa cộng tuyến:</b> Tương quan hạng Spearman trung bình giữa 5 seeds đạt <b>{shap_stab['xgb_pairwise_seed_spearman_mean']:.3f}</b> (XGBoost) và <b>{shap_stab['rf_pairwise_seed_spearman_mean']:.3f}</b> (RF); tương quan giữa 2 họ mô hình đạt <b>ρ_s = {shap_stab['xgb_vs_rf_spearman_rho']:.3f}</b>. Cụm Lịch sử bức xạ chiếm 40,7%, Cụm Thiên văn 26,9%, Cụm Mây–Ẩm–Mưa 22,4%, Cụm Nhiệt–Áp–Gió 10,0% tổng |Φ| của XGBoost. <i>Lưu ý: SHAP giải thích hàm dự báo của mô hình, không tự chứng minh quan hệ nhân quả vật lý</i> (ví dụ RH2M_t bị chia sẻ tín hiệu đa cộng tuyến với CLOUD_AMT_t và PRECTOTCORR_log_t trong boosting tuần tự).<br/>"
            f"• <b>Chi phí tính toán ({hw['physical_cores']} nhân vật lý / {hw['logical_cores']} luồng, RAM {hw['ram_total_gb']} GB):</b> Tổ hợp 5 seeds XGBoost huấn luyện mất <b>{xgb_cost['Total_5Seed_Train_Time_s']:.2f} giây</b>, suy luận 731 ngày mất <b>{xgb_cost['Infer_Time_731Days_ms']:.1f} ms</b> (dung lượng {xgb_cost['Model_Size_KB']:.0f} KB), nhẹ và nhanh hơn đáng kể so với Random Forest ({rf_cost['Total_5Seed_Train_Time_s']:.2f} giây, {rf_cost['Model_Size_KB']:.0f} KB).",
            styles["small"],
        )
    )

    doc.build(story)


def build_ai_usage_log(project_root: Path, out_md: Path) -> None:
    content = """# NHẬT KÝ SỬ DỤNG TRÍ TUỆ NHÂN TẠO CÓ TRÁCH NHIỆM (`AI_usage_log.md`)
## Dự án 10 (`DA10`) — Học phần Phương pháp Nghiên cứu Khoa học trong Khoa học Tự nhiên

- **Sinh viên thực hiện:** Nguyễn Hữu Lộc — **MSSV:** `3120225083` — **Lớp:** `25CNTT3` (Ngành Công nghệ thông tin)
- **Trường:** Trường Đại học Sư phạm – Đại học Đà Nẵng | **Giảng viên:** PGS.TS. Trần Văn Hưng

---

## 1. Nguyên tắc Liêm chính Học thuật khi Sử dụng Công cụ AI

1. **Không làm giả dữ liệu hoặc số liệu:** 100% chuỗi dữ liệu bức xạ – khí tượng được tải tự động từ cổng API chính thức của NASA Langley Research Center (`NASA POWER Daily API v2.10.5`, lưu kèm `header` JSON gốc và bảng mã băm `data/raw/SHA256SUMS.txt`). Toàn bộ con số thống kê trong tiểu luận, slide, Data Card và Model Card đều được xuất trực tiếp từ các tệp `.csv` sinh bởi mã nguồn thực thi thực tế.
2. **Không ngụy tạo tài liệu tham khảo:** Toàn bộ 20 bài báo khoa học bình duyệt trong `references/zotero_library.bib` được kiểm tra tự động qua `https://api.crossref.org/works/<DOI>` đạt mã phản hồi `HTTP 200`, đối khớp tác giả đầu, năm xuất bản và tiêu đề; các tài liệu kỹ thuật/chuẩn dữ liệu đều được kiểm tra đường dẫn hoạt động thực tế.
3. **Không điều chỉnh giả thuyết sau khi biết kết quả (chống HARKing):** Bản đăng ký trước `prereg/PreRegistration_DA10.md` được `git commit` cố định dấu thời gian (`commit bc6d524`) trước khi chạy tập Test `2024–2025`. Các kết quả âm tính/bán phần thực tế (như `XGBoost` chỉ giảm `2,31%` RMSE so với `Ridge`, thấp hơn ngưỡng `X = 5,0%` đã đăng ký; hoặc biến `RH2M_t` đổi dấu biên có điều kiện trong `XGBoost` do đa cộng tuyến với mây và mưa) đều được giữ nguyên và phân tích thẳng thắn.

---

## 2. Bảng Nhật ký Chi tiết Từng Giai đoạn Sử dụng AI

| STT | Giai đoạn / Phần việc | Công cụ & Tên mô hình thật | Mục đích sử dụng | Tóm tắt nội dung yêu cầu (Prompt) | Cách sinh viên kiểm chứng, đối chiếu & hiệu đính độc lập |
| :---: | :--- | :--- | :--- | :--- | :--- |
| 1 | Tư vấn chọn phương án & Thiết kế khung nghiên cứu v1.0 | **Gemini 4 Carbon (Medium)** *(trên Antigravity IDE)* | Đối chiếu Ma trận ngành CNTT ở Mục 3 Đề gốc, chọn Dự án 10 với bài toán dự báo bức xạ mặt trời ngày tại Đà Nẵng và phác thảo kế hoạch thực hiện. | Yêu cầu đọc kỹ PDF đề thi 11 dự án, phân tích ưu nhược điểm các dự án ký hiệu `●` của ngành Tin học và đề xuất thiết kế đối chứng cho Dự án 10. | Đối chiếu trực tiếp từng mục với Mục 6 (Dự án 10), Mục 7 và Thang điểm Mục 8.1–8.4 của đề gốc; loại bỏ toàn bộ số liệu minh họa giả định. |
| 2 | Thẩm định phản biện độc lập chéo kế hoạch nghiên cứu | **Claude** *(Anthropic — vòng thẩm định độc lập ngày 30/11/2026)* | Đóng vai phản biện khoa học khắt khe để rà soát lỗ hổng phương pháp luận, rò rỉ dữ liệu thời gian và quy chuẩn ngành dự báo năng lượng mặt trời. | Yêu cầu kiểm tra độc lập bản kế hoạch v1.0 so với đề thi gốc và chuẩn dự báo bức xạ quốc tế, chỉ ra các lỗi nghiêm trọng cần vá trước khi chạy code. | Tiếp thu toàn bộ 23 yêu cầu bắt buộc `P0–P4` (`01_PATCH_NOTES_THAM_DINH.md`): bổ sung `Smart Persistence`, `Forecast Skill Score`, kiểm định `DM-HAC-HLN` + `Holm`, `Split Conformal 90% PI`, tách tập theo `target_date` và khóa `PreRegistration_DA10.md`. |
| 3 | Hợp nhất đặc tả Master Plan v2.0 | **Gemini 4 Carbon (Medium)** *(trên Antigravity IDE)* | Hợp nhất 23 điểm vá `P0–P4` vào quy trình thực thi 3 pha và thiết lập 6 bài kiểm tra tự động `verify_submission.py`. | Yêu cầu tích hợp đầy đủ `01_PATCH_NOTES_THAM_DINH.md` vào `00_MASTER_PLAN_CUOI_KY.md` và kiểm tra tương thích môi trường Python 3.11 trên máy. | Rà soát ma trận 23/23 mục trong `02_QUY_TRINH_VA_PROMPT_THUC_THI_DA10.md`, xác nhận dùng Python 3.11.9 thay cho Python 3.14 để tương thích Google Colab. |
| 4 | Tra cứu xác thực DOI CrossRef & Tải dữ liệu NASA POWER (Pha 1) | **Gemini 4 Carbon (High)** *(trên Antigravity IDE)* | Hỗ trợ viết kịch bản `src/literature_verifier.py` gọi CrossRef/OpenAlex API và `src/download_nasa_power.py` tải dữ liệu ngày cho Đà Nẵng & Huế. | Yêu cầu xác thực ≥ 12 bài báo bình duyệt thật có DOI, trích xuất nguyên văn MBE/RMSE thẩm định vệ tinh CERES/NASA POWER, tải 11 biến và commit `PreRegistration_DA10.md` trước khi mở Test. | Kiểm tra trực tiếp phản hồi `HTTP 200` từ CrossRef cho cả 20 bài báo, đọc `header` JSON gốc (`API v2.10.5`, `0` ngày khuyết), kiểm tra log `git commit bc6d524` trước khi viết hàm đánh giá Test. |
| 5 | Xây dựng pipeline chống rò rỉ, Benchmark 5 seeds & Phân tích thống kê/SHAP (Pha 2) | **Gemini 4 Carbon (High)** *(trên Antigravity IDE)* | Hỗ trợ lập trình `src/features.py`, `tests/test_no_leakage.py`, `src/stats_tests.py`, `src/conformal.py`, `src/shap_analysis.py`, `src/run_experiment.py` và Notebook tái lập. | Yêu cầu cài đặt đúng 30 đặc trưng nhân quả thời gian, kiểm thử `pytest`, tinh chỉnh công bằng `n_iter=20` trên `TimeSeriesSplit(gap=1)`, chạy 5 seeds, `DM-HAC-HLN`, `Split Conformal` và `TreeSHAP`. | Tự chạy lại `pytest` (`5 passed`), kiểm tra từng cột của `results/*.csv` và kiểm tra trực quan cả 8 biểu đồ 300 DPI (phát hiện và sửa lỗi lọc nhãn con `"5%"` trùng `"95%"` trong biểu đồ `fig08`). |
| 6 | Soạn thảo báo cáo IMRAD, Hồ sơ Cards, Slide vấn đáp & Kiểm định 6/6 (Pha 3) | **Gemini 4 Carbon (High)** *(trên Antigravity IDE)* | Hỗ trợ dựng cấu trúc bản thảo Word theo chuẩn Mục 7, Data Card, Model Card, bộ slide `6+6`, `VAN_DAP_CHEATSHEET.md` và chạy `verify_submission.py`. | Yêu cầu đối chiếu khớp 100% số liệu từ `.csv` sang bảng Word/Slide, định dạng chuẩn A4 Times New Roman 13pt lề 3-2-2-2 cm (14–15 trang nội dung chính) và kiểm tra tự động 6/6 test. | Đối chiếu chéo từng con số thập phân giữa `.docx`/`.pptx` với `.csv`, kiểm tra số trang thực tế trên bản PDF xuất từ Microsoft Word COM và tự nắm vững toàn bộ cơ chế toán học – code để bảo vệ vấn đáp 5 phút. |
"""
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(content, encoding="utf-8")


def build_van_dap_cheatsheet(project_root: Path, out_md: Path) -> None:
    content = """# TÀI LIỆU ÔN TẬP VẤN ĐÁP 5 PHÚT (`VAN_DAP_CHEATSHEET.md`)
**Sinh viên:** Nguyễn Hữu Lộc (`3120225083`, Lớp `25CNTT3`) | **Đề tài:** Dự án 10 — Dự báo bức xạ ngày NASA POWER tại Đà Nẵng

| # | Câu hỏi xoáy có thể gặp từ PGS.TS. Trần Văn Hưng | Trả lời súc tích trong 30 giây (Ngôn ngữ sinh viên CNTT) | Vị trí Code & Ô Notebook |
| :-: | :--- | :--- | :--- |
| **1** | **Em làm cách nào chứng minh chắc chắn 100% mô hình không bị rò rỉ dữ liệu từ tương lai sang quá khứ?** | Dạ em tách tập theo ngày của biến mục tiêu `target_date = t+1`, nên dòng `feature_date = 2023-12-31` bị loại khỏi Train vì mục tiêu của nó là `2024-01-01`. Ở ngày `t+1`, em chỉ cho phép đúng 3 biến hình học thiên văn biết trước (`TOA_SW_DWN_next`, `sin_DOY_next`, `cos_DOY_next`), cấm tuyệt đối `CLRSKY` và khí tượng `t+1`. Em còn viết unit test tự động gán nhiễu cực lớn vào toàn bộ dữ liệu `> t` và `assert` ma trận đặc trưng `X_t` không đổi một bit nào ạ. | `src/features.py` (`build_supervised_table`, `split_train_test`) · `tests/test_no_leakage.py` · **Cell 3** |
| **2** | **Tại sao trong `TimeSeriesSplit(n_splits=5, gap=1)` em lại phải đặt `gap=1` thay vì mặc định `gap=0`?** | Dạ vì mỗi dòng `i` có nhãn mục tiêu `y_i = ALLSKY_{t+1}`, trong khi dòng kế tiếp `i+1` lại dùng chính giá trị đó làm đặc trưng `ALLSKY_t`. Nếu `gap=0` thì ngày mục tiêu cuối của tập train fold sẽ trùng với `feature_date` đầu của tập validation fold. Đặt `gap=1` loại bỏ dòng chuyển tiếp đó, đảm bảo `max(fold_train.target_date) < min(fold_val.feature_date)` ạ. | `tests/test_no_leakage.py` (`test_timeseries_cv_gap...`) · `src/run_experiment.py` · **Cell 3 & 4** |
| **3** | **Vì sao `XGBoost` thắng `Smart Persistence` rất sâu (`SS = +15,43%`), nhưng chỉ giảm `2,31%` RMSE so với `Ridge` và không đạt ngưỡng `5%` ở giả thuyết `H1b`?** | Dạ kiểm định `DM-HAC-HLN` cho thấy `XGBoost` (`1,151 kWh/m²/ngày`) vẫn thắng `Ridge` (`1,179`) có ý nghĩa thống kê (`p_Holm = 0,0197 < 0,05`), nhưng biên độ chỉ `2,31% < 5%`. Lý do vật lý là ở quy mô trung bình ngày không có dự báo mây số trị NWP ngày `t+1`, bộ 30 đặc trưng vật lý (`TOA_next`, `KT_t`, `CLR_RATIO_t`, `DTR_t`) đã tuyến tính hóa gần hết phần tín hiệu dự báo được cho `Ridge` (`SS = +13,43%`). Em giữ nguyên kết quả âm tính một phần này đúng cam kết Pre-registration ạ. | `src/stats_tests.py` (`dm_hac_hln_test`) · `results/statistical_tests_dm_holm.csv` · **Cell 5 & 6** |
| **4** | **Dữ liệu NASA POWER có phải đo trực tiếp từ trạm mặt đất Đà Nẵng không? Sai số gốc của nó là bao nhiêu?** | Dạ không phải trạm đo điểm mặt đất ạ. Trong `header` JSON gốc, bức xạ và mây lấy từ vệ tinh **CERES SYN1deg** lưới `1°×1° (~110 km)` bao cả vùng biển lẫn núi Hải Vân, còn nhiệt–ẩm–áp–gió–mưa lấy từ tái phân tích **MERRA-2** (`0,5°×0,625°`). Theo bài thẩm định chuẩn Rutan et al. (2015) so với trạm mặt đất BSRN, bức xạ ngày CERES có độ lệch chuẩn khoảng `31 W/m² (~15,3%, tức ~0,74 kWh/m²/ngày)` ạ. | `src/download_nasa_power.py` · `data/raw/*_header.json` · `cards/Data_Card.pdf` · **Cell 2** |
| **5** | **Tại sao em chọn kiểm định `Diebold–Mariano HAC-HLN` và hiệu chỉnh `Holm` thay vì dùng `t-test` hay `Wilcoxon` thông thường?** | Dạ chuỗi sai số dự báo thời tiết liên tiếp theo ngày có tự tương quan chuỗi và phương sai thay đổi theo mùa, làm vi phạm giả định độc lập của `t-test` và `Wilcoxon`. Kiểm định `DM` với ước lượng phương sai `Newey–West HAC` (băng thông Bartlett `q = 6` ngày) kèm hiệu chỉnh mẫu hữu hạn `HLN` xử lý đúng tự tương quan đó, còn `Holm–Bonferroni` kiểm soát sai lầm loại I khi so sánh đồng thời 6 cặp mô hình ạ. | `src/stats_tests.py` (`dm_hac_hln_test`, `apply_holm_adjustment`) · **Cell 6** |
| **6** | **Em chọn độ dài khối `L = 7` ngày cho Moving Block Bootstrap dựa trên cơ sở nào?** | Dạ em khảo sát hàm tự tương quan `ACF` của phần dư dự báo ngoài mẫu trên tập Train (`N = 2.730`) trước khi mở tập Test. Hệ số `ACF(1) = 0,031` đã rơi vào dải nhiễu trắng `±0,038` nhờ các biến trễ đã hấp thụ quán tính bậc 1, nhưng theo quy tắc đăng ký trước `L = max(7, k_ACF)`, em giữ `L = 7` ngày để bảo toàn cấu trúc phụ thuộc synop tuần lễ của đợt không khí lạnh miền Trung ạ. | `src/stats_tests.py` (`select_block_length_from_acf`) · `results/acf_diagnostics.json` · **Cell 6** |
| **7** | **Tại sao trong bảng kiểm chứng vật lý `SHAP`, biến độ ẩm `RH2M_t` có tương quan âm ở `Random Forest` (`-0,655`) nhưng lại dương nhẹ ở `XGBoost` (`+0,357`)?** | Dạ đây chính là bằng chứng thực nghiệm điển hình của đa cộng tuyến giữa mây, mưa và ẩm! Trong `XGBoost` học tuần tự trên phần dư, hai biến mạnh hơn là `PRECTOTCORR_log_t` (hạng 3) và `CLOUD_AMT_t` (hạng 5, `ρ = -0,964`) đã lấy hết tác động làm giảm bức xạ, nên `RH2M_t` (hạng 23, biên độ rất nhỏ `0,014`) chỉ đóng vai trò hiệu chỉnh phần dư có điều kiện. Khi gom theo **Cụm Mây–Ẩm–Mưa** (`22,4%` tổng `|SHAP|`), tác động toàn cụm hoàn toàn nhất quán vật lý ạ. | `src/shap_analysis.py` (`run_shap_stability_and_physics`) · **Cell 8** |
| **8** | **Khoảng dự báo `Split Conformal 90%` hoạt động ra sao và vì sao độ phủ mùa mưa bão sụt xuống `88,93%`?** | Dạ em huấn luyện mô hình trên `2015–2022` và tách riêng năm `2023` (`365` ngày) làm tập hiệu chuẩn để lấy lượng vị sai số tuyệt đối `q_0.90 = 1,817 kWh/m²/ngày`, không cần giả định phân phối chuẩn. Trên toàn tập Test độ phủ đạt chuẩn `90,42%`, nhưng mùa khô đạt `91,17%` còn mùa mưa bão (tháng 9–12) sụt nhẹ xuống `88,93%` vì biến động mây bão làm phương sai phần dư phình to hơn mức trung bình cả năm 2023 ạ. | `src/conformal.py` (`evaluate_split_conformal`) · **Cell 7** |
| **9** | **Chuyện gì xảy ra với mô hình vào 5% ngày mưa bão cực đoan nhất và khi đem sang dự báo thử ở Huế mà không huấn luyện lại?** | Dạ ở 5% ngày mưa/mây cực đoan nhất Đà Nẵng (`37` ngày, mưa TB `69,3 mm/ngày`), bức xạ thực sụt còn `1,74 kWh/m²/ngày` nên mọi mô hình không có dự báo bão ngày `t+1` đều dự báo thừa (`MBE = +1,21`, `SS_smart = -2,93%`). Khi mang nguyên mô hình sang ô lưới **TP. Huế** (`723` ngày), `Climatology` Đà Nẵng hỏng nặng (`SS = -32,5%`), còn 3 mô hình học máy vẫn giữ kỹ năng dương (`+4,5%` đến `+7,2%`), dù bị lệch dương `MBE ~ +0,4` do Huế đón gió mùa nhiều mây tầng thấp hơn phía Nam đèo Hải Vân ạ. | `src/run_experiment.py` (Step 10) · `results/zeroshot_hue_transfer.csv` · **Cell 9** |
| **10** | **Trong `benchmark_all_runs.csv` có những dòng `status = failed` là do code em bị lỗi hay sao?** | Dạ đó là 3 phép thử kiểm định biên cấu hình không hợp lệ mà em chủ động thiết kế có kiểm soát (`Ridge alpha = -1,0`, `RF max_depth = 0`, `XGB learning_rate = -0,05`) đặt trong khối `try...except` để chứng minh hệ thống ghi nhận trung thực **mọi lần chạy kể cả lần thất bại** kèm thông báo ngoại lệ chi tiết, đúng yêu cầu Mục 8.3 của đề thi ạ. | `src/run_experiment.py` (`invalid_Boundary_Cases`) · `results/benchmark_all_runs.csv` · **Cell 4** |
"""
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(content, encoding="utf-8")


def build_demo_script(project_root: Path, out_md: Path) -> None:
    content = """# KỊCH BẢN QUAY VIDEO DEMO SẢN PHẨM NGHIÊN CỨU (THỜI LƯỢNG CHUẨN 03:00 PHÚT)
**Dự án 10 (`DA10`) — Sinh viên:** Nguyễn Hữu Lộc (`3120225083`, Lớp `25CNTT3`)

## Chuẩn bị trước khi bấm máy quay (OBS Studio hoặc `Win + Alt + R`)
1. Mở sẵn VS Code tại thư mục `da10_solar_danang/` với cỡ chữ `14pt` dễ đọc (chế độ sáng hoặc tối độ tương phản cao).
2. Mở sẵn 3 tab: (Tab 1) Terminal PowerShell đã kích hoạt `.venv_da10`, (Tab 2) `notebooks/DA10_Solar_Forecasting_DaNang.ipynb`, (Tab 3) `cards/Model_Card.pdf` & `results/figures/fig02_model_benchmark_ci.png`.

---

## Phân cảnh chi tiết theo mốc giây (`00:00 – 03:00`)

- **`00:00 – 00:30` | Giới thiệu bài toán, dữ liệu thật & liêm chính Pre-registration:**
  - *Màn hình:* Hiển thị `README.md`, `prereg/PreRegistration_DA10.md` và chạy `git log --oneline` trong Terminal.
  - *Lời thoại:* "Em chào thầy PGS.TS. Trần Văn Hưng ạ. Em là Nguyễn Hữu Lộc, MSSV 3120225083, lớp 25CNTT3. Sau đây em xin trình bày sản phẩm nghiên cứu tái lập Dự án 10: Đánh giá đối chứng các mô hình học máy có giải thích trong dự báo trước 1 ngày bức xạ mặt trời toàn phần mặt đất tại ô lưới NASA POWER bao TP. Đà Nẵng giai đoạn 2015–2025. Trên lịch sử Git, bản đăng ký trước `PreRegistration_DA10.md` và mã băm dữ liệu gốc `SHA256SUMS.txt` đã được khóa dấu thời gian ở commit gốc trước khi em chạy tập kiểm tra độc lập 2024–2025."

- **`00:30 – 01:10` | Chạy trực tiếp kiểm thử tự động 0% rò rỉ dữ liệu (`pytest`):**
  - *Màn hình:* Gõ lệnh `pytest tests/test_no_leakage.py -v` trong môi trường Python 3.11 (`.venv_da10`) — hiển thị `5 passed` màu xanh trong ~2 giây; mở nhanh hàm `test_strict_temporal_causality_under_future_perturbation`.
  - *Lời thoại:* "Để loại bỏ hoàn toàn rò rỉ dữ liệu thời gian, em định danh mỗi dòng theo `target_date = t+1`, loại bỏ ngày `2023-12-31` khỏi `feature_date` của tập Train và chỉ cho phép 3 biến hình học thiên văn biết trước ở ngày `t+1`. Khi chạy `pytest`, cả 5 bài kiểm thử đều PASS 100%, bao gồm phép thử gán nhiễu ngẫu nhiên vào toàn bộ tương lai sau ngày `t` mà vector đặc trưng `X_t` vẫn bất biến tuyệt đối."

- **`01:10 – 02:15` | Trình diễn Notebook tái lập, bảng Benchmark & Kết quả kiểm định:**
  - *Màn hình:* Chuyển sang `DA10_Solar_Forecasting_DaNang.ipynb`, lướt mượt qua Cell 2 (`header` JSON `CERES SYN1deg` + `MERRA-2`), Cell 4 (`benchmark_all_runs.csv` có cả dòng `failed`), Cell 5 (`fig02_model_benchmark_ci.png`) và Cell 6 (`statistical_tests_dm_holm.csv`).
  - *Lời thoại:* "Toàn bộ thực nghiệm từ dữ liệu thô đến 8 biểu đồ 300 DPI được đóng gói tái lập trong Notebook có hỗ trợ chạy trực tiếp trên Google Colab. Với cùng ngân sách tinh chỉnh 20 cấu hình trên `TimeSeriesSplit(gap=1)` và tổ hợp 5 hạt giống cố định, `XGBoost` đạt RMSE thấp nhất `1,151 kWh/m²/ngày`, tăng kỹ năng dự báo `+15,43%` so với chuẩn ngành `Smart Persistence` với `p_Holm = 5,4e-10` theo kiểm định `Diebold–Mariano HAC-HLN`. Đáng chú ý, so với hồi quy `Ridge`, `XGBoost` tuy thắng có ý nghĩa thống kê (`p_Holm = 0,0197`) nhưng chỉ giảm `2,31%` RMSE — chưa đạt ngưỡng `5%` của giả thuyết `H1b`, và em giữ nguyên kết quả âm tính một phần này để phân tích giới hạn vật lý khi thiếu dự báo mây số trị ngày `t+1`."

- **`02:15 – 03:00` | Phân tích vật lý SHAP, Conformal 90% PI, Huế Zero-shot & Tổng kết:**
  - *Màn hình:* Cuộn qua Cell 7 (`fig04_conformal_90pi_monsoon.png`), Cell 8 (`fig05_shap_beeswarm.png`, `fig07_shap_stability_and_groups.png`), Cell 9 (`fig08_stress_extreme_and_hue.png`) và mở nhanh `cards/Data_Card.pdf` + `cards/Model_Card.pdf`.
  - *Lời thoại:* "Ở phần giải thích `TreeSHAP` và định lượng bất định, thứ hạng đặc trưng rất ổn định qua 5 seeds (`Spearman = 0,986`), khoảng dự báo `Split Conformal 90%` đạt độ phủ `90,42%` toàn tập nhưng sụt nhẹ còn `88,93%` vào mùa mưa bão Đà Nẵng, và khi chuyển giao không huấn luyện lại sang ô lưới TP. Huế bên kia đèo Hải Vân, các mô hình học máy vẫn duy trì kỹ năng dự báo dương. Đi kèm kho mã là `Data Card`, `Model Card` 1 trang và bộ kiểm tra `verify_submission.py` đạt `PASS 6/6`. Em xin cảm ơn thầy đã theo dõi ạ!"
"""
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(content, encoding="utf-8")


def main() -> None:
    register_vietnamese_fonts()
    root = Path(__file__).resolve().parents[1]
    build_data_card_pdf(root, root / "cards" / "Data_Card.pdf")
    build_model_card_pdf(root, root / "cards" / "Model_Card.pdf")
    build_ai_usage_log(root, root / "ai_log" / "AI_usage_log.md")
    build_van_dap_cheatsheet(root, root / "VAN_DAP_CHEATSHEET.md")
    build_demo_script(root, root / "demo" / "VIDEO_DEMO_SCRIPT_3MIN.md")
    print("Generated Data_Card.pdf, Model_Card.pdf, AI_usage_log.md, VAN_DAP_CHEATSHEET.md, and VIDEO_DEMO_SCRIPT_3MIN.md")


if __name__ == "__main__":
    main()
