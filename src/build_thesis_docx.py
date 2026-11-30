"""Generate complete A4 IMRAD Word Thesis (`DA10_3120225083_NguyenHuuLoc.docx`) & export PDF via Word COM.

Formatting rules (Mục 7 Đề gốc & P4.19):
- Paper: A4 (21.0 cm x 29.7 cm)
- Margins: Left 3.0 cm, Top 2.0 cm, Bottom 2.0 cm, Right 2.0 cm
- Font: Times New Roman 13pt, line spacing 1.5
- Page budget:
  * Main body (`PHẦN 1. MỞ ĐẦU` -> `PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN`): strictly 14–15 pages
  * Including `LỜI CAM ĐOAN LIÊM CHÍNH & BẢN KHAI BÁO SỬ DỤNG AI`: strictly <= 17 pages
- 100% CSV number traceability & 100% bidirectional APA 7th citation traceability.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import pandas as pd


def set_cell_shading(cell, color_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="8" w:space="0" w:color="2C3E50"/>
            <w:bottom w:val="single" w:sz="8" w:space="0" w:color="2C3E50"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="BDC3C7"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
        """
    )
    tbl_pr.append(borders)


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run("Trang ")
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)

    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    p._p.append(fldSimple)


def add_toc_field(doc: Document) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.3
    run = p.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = 'TOC \\o "1-2" \\h \\z \\u'
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)


def format_apa_authors(authors: list[dict[str, str]]) -> str:
    formatted = []
    for a in authors:
        fam = a.get("family", "").strip()
        giv = a.get("given", "").strip()
        initials = " ".join(f"{part[0]}." for part in giv.replace("-", " - ").split() if part and part != "-")
        initials = initials.replace(" - ", "-")
        formatted.append(f"{fam}, {initials}".strip(", "))
    if len(formatted) == 1:
        return formatted[0]
    if len(formatted) <= 20:
        return ", ".join(formatted[:-1]) + ", & " + formatted[-1]
    return ", ".join(formatted[:19]) + ", ... " + formatted[-1]


def inline_cite(art: dict[str, Any]) -> str:
    authors = art["authors"]
    yr = art["year"]
    if len(authors) == 1:
        return f"{authors[0]['family']} ({yr})"
    if len(authors) == 2:
        return f"{authors[0]['family']} & {authors[1]['family']} ({yr})"
    return f"{authors[0]['family']} et al. ({yr})"


def paren_cite(art: dict[str, Any]) -> str:
    authors = art["authors"]
    yr = art["year"]
    if len(authors) == 1:
        return f"{authors[0]['family']}, {yr}"
    if len(authors) == 2:
        return f"{authors[0]['family']} & {authors[1]['family']}, {yr}"
    return f"{authors[0]['family']} et al., {yr}"


def build_docx(
    project_root: Path,
    out_docx: Path,
    fig_width_cm: float = 14.2,
    para_space_after_pt: float = 4.0,
) -> dict[str, Any]:
    res = project_root / "results"
    figs = res / "figures"
    lit_data = json.loads((project_root / "references" / "verified_literature.json").read_text(encoding="utf-8"))
    arts_by_key = {a["cite_key"]: a for a in lit_data["articles"]}

    desc_df = pd.read_csv(res / "descriptive_stats.csv")
    main_df = pd.read_csv(res / "test_main_metrics.csv")
    stat_df = pd.read_csv(res / "statistical_tests_dm_holm.csv")
    seed_df = pd.read_csv(res / "seed_stability_metrics.csv")
    conf_df = pd.read_csv(res / "conformal_90pi_results.csv")
    seas_df = pd.read_csv(res / "seasonal_monsoon_analysis.csv")
    seas_json = json.loads((res / "seasonal_monsoon_analysis.json").read_text(encoding="utf-8"))
    shap_feat_df = pd.read_csv(res / "shap_feature_importance.csv")
    shap_grp_df = pd.read_csv(res / "shap_group_importance.csv")
    shap_phys_df = pd.read_csv(res / "shap_physical_consistency.csv")
    shap_stab = json.loads((res / "shap_stability_summary.json").read_text(encoding="utf-8"))
    cost_df = pd.read_csv(res / "computational_cost.csv")
    ext_df = pd.read_csv(res / "extreme_5pct_analysis.csv")
    hue_df = pd.read_csv(res / "zeroshot_hue_transfer.csv")
    acf_json = json.loads((res / "acf_diagnostics.json").read_text(encoding="utf-8"))
    bench_df = pd.read_csv(res / "benchmark_all_runs.csv")

    doc = Document()

    # Global A4 & Margin setup: Left 3cm, Top/Bottom/Right 2cm
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(2.0)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.different_first_page_header_footer = True
        add_page_number_footer(sec)

    # Normal style: Times New Roman 13pt, 1.5 line spacing
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(para_space_after_pt)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for lvl, sz in [(1, 14), (2, 13), (3, 13)]:
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Times New Roman"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.italic = (lvl == 3)
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.line_spacing = 1.5
        st.paragraph_format.space_before = Pt(8 if lvl == 1 else 6)
        st.paragraph_format.space_after = Pt(3)
        st.paragraph_format.keep_with_next = True

    def add_p(text: str, bold_prefix: str = "", indent: bool = True, align=WD_ALIGN_PARAGRAPH.JUSTIFY) -> None:
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(para_space_after_pt)
        if indent:
            p.paragraph_format.first_line_indent = Cm(0.8)
        if bold_prefix:
            rb = p.add_run(bold_prefix)
            rb.bold = True
            rb.font.name = "Times New Roman"
            rb.font.size = Pt(13)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)

    def add_h1(title: str) -> None:
        h = doc.add_heading(level=1)
        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = h.add_run(title)
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)
        r.bold = True

    def add_h2(title: str) -> None:
        h = doc.add_heading(level=2)
        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = h.add_run(title)
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True

    def add_doc_table(caption: str, headers: list[str], rows: list[list[str]], font_pt: float = 10.5) -> None:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.space_before = Pt(5)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.line_spacing = 1.3
        cp.paragraph_format.keep_with_next = True
        rc = cp.add_run(caption)
        rc.bold = True
        rc.font.name = "Times New Roman"
        rc.font.size = Pt(11.5)

        tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl)

        for j, h_text in enumerate(headers):
            cell = tbl.cell(0, j)
            set_cell_shading(cell, "EAECEE")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(h_text)
            run.bold = True
            run.font.name = "Times New Roman"
            run.font.size = Pt(font_pt)

        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                cell = tbl.cell(i + 1, j)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_before = Pt(1.5)
                p.paragraph_format.space_after = Pt(1.5)
                run = p.add_run(str(val))
                run.font.name = "Times New Roman"
                run.font.size = Pt(font_pt)
                if "XGBoost" in str(row[0]):
                    run.bold = True

    def add_figure(img_path: Path, caption: str, width_cm: float | None = None) -> None:
        w = width_cm if width_cm is not None else fig_width_cm
        ip = doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_before = Pt(3)
        ip.paragraph_format.space_after = Pt(1)
        ip.paragraph_format.line_spacing = 1.05
        ip.paragraph_format.keep_with_next = True
        run = ip.add_run()
        run.add_picture(str(img_path), width=Cm(w))

        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.line_spacing = 1.15
        rc = cp.add_run(caption)
        rc.italic = True
        rc.font.name = "Times New Roman"
        rc.font.size = Pt(11.0)

    # =========================================================================
    # 1. TRANG BÌA (COVER PAGE)
    # =========================================================================
    cover_lines = [
        ("ĐẠI HỌC ĐÀ NẴNG", 13, True),
        ("TRƯỜNG ĐẠI HỌC SƯ PHẠM", 14, True),
        ("KHOA TIN HỌC", 13, True),
        ("─────────────────────────", 12, False),
    ]
    for txt, sz, bld in cover_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.4
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld

    doc.add_paragraph().paragraph_format.space_after = Pt(18)

    for txt, sz, bld in [
        ("TIỂU LUẬN KẾT THÚC HỌC PHẦN", 15, True),
        ("PHƯƠNG PHÁP NGHIÊN CỨU KHOA HỌC TRONG KHOA HỌC TỰ NHIÊN", 13, True),
        ("PHƯƠNG ÁN THỰC HIỆN: DỰ ÁN 10", 13, True),
        ("(Phát triển và đánh giá thuật toán hoặc mô hình học máy cho một bài toán KHTN)", 12, False),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.4
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld

    doc.add_paragraph().paragraph_format.space_after = Pt(14)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.line_spacing = 1.45
    title_p.paragraph_format.space_after = Pt(24)
    rt = title_p.add_run(
        "ĐỀ TÀI:\nĐÁNH GIÁ ĐỐI CHỨNG CÁC MÔ HÌNH HỌC MÁY CÓ GIẢI THÍCH (SHAP) TRONG DỰ BÁO TRƯỚC MỘT NGÀY BỨC XẠ MẶT TRỜI TOÀN PHẦN MẶT ĐẤT CHO Ô LƯỚI NASA POWER BAO THÀNH PHỐ ĐÀ NẴNG GIAI ĐOẠN 2015–2025"
    )
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14)
    rt.bold = True

    info_lines = [
        "Họ và tên sinh viên : Nguyễn Hữu Lộc",
        "Mã số sinh viên     : 3120225083",
        "Lớp / Ngành học     : 25CNTT3 — Công nghệ thông tin",
        "Giảng viên giảng dạy: PGS.TS. Trần Văn Hưng",
    ]
    for line in info_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(2.8)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(line)
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True

    doc.add_paragraph().paragraph_format.space_after = Pt(28)
    p_loc = doc.add_paragraph()
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_loc = p_loc.add_run("Đà Nẵng, tháng 11 năm 2026")
    r_loc.font.name = "Times New Roman"
    r_loc.font.size = Pt(13)
    r_loc.italic = True

    doc.add_page_break()

    # =========================================================================
    # 2. LỜI CAM ĐOAN LIÊM CHÍNH & BẢN KHAI BÁO SỬ DỤNG AI (STRICTLY ~1.5 PAGES)
    # =========================================================================
    p_decl_title = doc.add_paragraph()
    p_decl_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_dt = p_decl_title.add_run("LỜI CAM ĐOAN LIÊM CHÍNH KHOA HỌC VÀ BẢN KHAI BÁO SỬ DỤNG AI")
    r_dt.bold = True
    r_dt.font.size = Pt(14)

    add_p(
        "Tôi là Nguyễn Hữu Lộc (MSSV: 3120225083, Lớp: 25CNTT3, Ngành CNTT), cam đoan bài làm và gói sản phẩm Dự án 10 hoàn toàn trung thực: (1) 100% dữ liệu tải từ cổng chính thức NASA POWER API v2.10.5 (lưu kèm header JSON và SHA256SUMS.txt); (2) Bản đăng ký trước prereg/PreRegistration_DA10.md được khóa tại commit bc6d524 trước khi chạy tập Test 2024–2025, giữ nguyên cả kết quả âm tính một phần (H1b) và lần lỗi biên (benchmark_all_runs.csv); (3) Cả 20 bài báo bình duyệt đều xác thực DOI thật (HTTP 200 trên CrossRef).",
        bold_prefix="1. Cam đoan liêm chính: ",
    )
    add_p(
        "Tôi khai báo minh bạch các mô hình AI đã hỗ trợ và cách kiểm chứng độc lập (chi tiết tại ai_log/AI_usage_log.md và Phụ lục B):",
        bold_prefix="2. Khai báo sử dụng AI: ",
    )

    ai_summary_rows = [
        [
            "Gemini 4 Carbon (Medium)\n(Antigravity IDE)",
            "Tư vấn chọn Dự án 10 phù hợp ngành CNTT & phác thảo kiến trúc kế hoạch nghiên cứu (v1.0 -> v2.0).",
            "Đối chiếu trực tiếp Ma trận Mục 3, yêu cầu Mục 6, Mục 7 & Thang điểm Mục 8; loại bỏ toàn bộ con số ví dụ giả định.",
        ],
        [
            "Claude (Anthropic)\n(Thẩm định chéo độc lập)",
            "Phản biện độc lập bản kế hoạch sơ bộ, chỉ ra 23 điểm hiệu chỉnh bắt buộc P0–P4 về rò rỉ dữ liệu & kiểm định thống kê.",
            "Tích hợp đủ Smart Persistence, Forecast Skill Score, kiểm định DM-HAC-HLN hiệu chỉnh Holm, Split Conformal 90% PI và tách tập theo target_date.",
        ],
        [
            "Gemini 4 Carbon (High)\n(Antigravity IDE)",
            "Hỗ trợ viết mã Python 3.11 tải dữ liệu, xác thực CrossRef API, kiểm thử pytest chống rò rỉ, chạy 5 seeds, TreeSHAP & định dạng tài liệu.",
            "Tự chạy kiểm tra lại toàn bộ mã nguồn, đối chiếu từng con số giữa CSV và bảng Word/Slide, rà soát trực quan 8 đồ thị 300 DPI và nắm vững thuật toán để bảo vệ vấn đáp.",
        ],
    ]
    add_doc_table(
        "Bảng khai báo tóm tắt các công cụ AI đã sử dụng và quy trình kiểm chứng của sinh viên",
        ["Công cụ & Tên mô hình thật", "Mục đích & Phần việc hỗ trợ", "Cách sinh viên kiểm chứng & chịu trách nhiệm"],
        ai_summary_rows,
        font_pt=10.0,
    )

    p_sig = doc.add_paragraph()
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.paragraph_format.space_before = Pt(8)
    r_sig = p_sig.add_run("Đà Nẵng, ngày 30 tháng 11 năm 2026\nSinh viên thực hiện\nNguyễn Hữu Lộc (MSSV: 3120225083)")
    r_sig.font.name = "Times New Roman"
    r_sig.font.size = Pt(12.5)
    r_sig.italic = True

    doc.add_page_break()

    # =========================================================================
    # 3. MỤC LỤC, DANH MỤC BẢNG & DANH MỤC HÌNH (EXCLUDED FROM 12-18 PAGE COUNT)
    # =========================================================================
    p_toc = doc.add_paragraph()
    p_toc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rtoc = p_toc.add_run("MỤC LỤC")
    rtoc.bold = True
    rtoc.font.size = Pt(14)
    add_toc_field(doc)

    p_lot = doc.add_paragraph()
    p_lot.paragraph_format.space_before = Pt(8)
    rlot = p_lot.add_run("DANH MỤC BẢNG BIỂU CHÍNH")
    rlot.bold = True
    rlot.font.size = Pt(13)
    for t_item in [
        "Bảng 1. Thống kê mô tả 11 biến bức xạ và khí tượng ngày tại ô lưới Đà Nẵng giai đoạn 2015–2025 (N = 4.018 ngày).",
        "Bảng 2. Kết quả đối chứng 6 mô hình trên tập kiểm tra độc lập 2024–2025 (N = 731 ngày) kèm khoảng tin cậy 95% Moving Block Bootstrap.",
        "Bảng 3. Kết quả kiểm định thống kê Diebold–Mariano HAC-HLN và Wilcoxon signed-rank có hiệu chỉnh đa so sánh Holm–Bonferroni.",
        "Bảng 4. Độ phủ thực nghiệm khoảng dự báo Split Conformal 90% và phân rã sai số giữa mùa khô với mùa mưa bão Đà Nẵng.",
        "Bảng 5. Kiểm chứng tính nhất quán vật lý của giá trị TreeSHAP (H2a) và tỷ trọng đóng góp theo 4 cụm biến tương quan.",
        "Bảng 6. Chi phí tính toán thực tế, phân tích 5% ngày mưa/mây cực đoan và chuyển giao không huấn luyện lại sang ô lưới TP. Huế.",
    ]:
        add_p(t_item, indent=False)

    p_lof = doc.add_paragraph()
    p_lof.paragraph_format.space_before = Pt(6)
    rlof = p_lof.add_run("DANH MỤC HÌNH VẼ MINH HỌA")
    rlof.bold = True
    rlof.font.size = Pt(13)
    for f_item in [
        "Hình 1. Chuỗi bức xạ mặt trời ngày tại Đà Nẵng (2015–2025), ranh giới tách tập và phân phối theo tháng mùa gió mùa.",
        "Hình 2. Đối chứng RMSE và Forecast Skill Score (SS_smart) kèm khoảng tin cậy 95% Block Bootstrap trên tập Test.",
        "Hình 3. Dải dự báo phi tham số Split Conformal 90% qua chuyển tiếp mùa mưa bão 2024 và độ phủ thực nghiệm theo mùa.",
        "Hình 4. Biểu đồ Beeswarm phân bố giá trị đóng góp biên TreeSHAP của 15 đặc trưng quan trọng nhất trên tập Test.",
        "Hình C1–C4 (Phụ lục C). Chẩn đoán ACF (L = 7), phụ thuộc SHAP, độ ổn định 5 seeds – cụm biến và phân tích cực đoan – Huế.",
    ]:
        add_p(f_item, indent=False)

    doc.add_page_break()

    # =========================================================================
    # START OF MAIN CONTENT (TARGET: STRICTLY 14–15 PAGES THROUGH PHẦN 7)
    # =========================================================================
    add_h1("PHẦN 1. MỞ ĐẦU")

    add_p(
        f"Chuyển dịch năng lượng theo hướng tăng tỷ trọng điện mặt trời tại duyên hải miền Trung Việt Nam đòi hỏi dự báo bức xạ mặt trời toàn phần mặt đất (GHI) có độ tin cậy định lượng cao ({paren_cite(arts_by_key['bui2022curtailment'])}; {paren_cite(arts_by_key['nguyen2025solar2'])}). Thành phố Đà Nẵng (~16°B) có bức xạ dồi dào từ tháng 1 đến tháng 8 nhưng chịu nhiễu động mây đối lưu và gió mùa Đông Bắc tương tác địa hình Bạch Mã – Hải Vân vào các tháng 9–12, biến dự báo trước một ngày (τ = t + 1) thành phép thử tiêu biểu giữa Vật lý khí quyển và Khoa học máy tính ({paren_cite(arts_by_key['yang2018history'])}; {paren_cite(arts_by_key['voyant2017machine'])}). Tuy nhiên, nhiều công bố hiện nay gặp rủi ro tái lập do: (i) rò rỉ thời gian khi dùng biến trời quang/khí tượng ngày t + 1 hoặc chuẩn hóa toàn chuỗi ({paren_cite(arts_by_key['riyanto2026solar4'])}); (ii) thiếu đối chứng với Smart Persistence và Climatology ({paren_cite(arts_by_key['yang2020verification'])}); và (iii) thiếu định lượng bất định dự báo. Nghiên cứu này thiết lập thí nghiệm đối chứng nghiêm ngặt đánh giá các mô hình cây quyết định có giải thích trên dữ liệu NASA POWER (2015–2025) tại ô lưới bao TP. Đà Nẵng.",
        bold_prefix="1.1. Lý do chọn đề tài và bối cảnh khoa học: ",
    )

    add_p(
        "Ba câu hỏi nghiên cứu gắn với hệ giả thuyết đã khóa cứng trước thực nghiệm tại prereg/PreRegistration_DA10.md (commit bc6d524 trước khi mở tập Test 2024–2025): (RQ1) Khi loại bỏ hoàn toàn rò rỉ thời gian ở τ = t + 1, Random Forest và XGBoost có đạt kỹ năng dương so với Smart Persistence và vượt hồi quy điều chuẩn Ridge một biên độ thực tiễn không? (RQ2) Giá trị đóng góp biên TreeSHAP có ổn định qua 5 hạt giống, giữa hai họ mô hình và nhất quán cơ chế truyền xạ khí quyển không? (RQ3) Độ phủ khoảng dự báo Split Conformal 90% và sai số biến đổi ra sao giữa mùa khô, mùa mưa bão, nhóm 5% ngày mưa cực đoan và khi chuyển giao không huấn luyện lại sang TP. Huế?",
        bold_prefix="1.2. Câu hỏi nghiên cứu và hệ giả thuyết khoa học: ",
    )
    add_p(
        f"• H1a: Tổ hợp 5 seeds của XGBoost đạt SS_smart > 0 so với Smart Persistence trên tập Test 2024–2025, có ý nghĩa theo kiểm định DM-HAC-HLN (α = 0,05, hiệu chỉnh Holm). • H1b: XGBoost giảm ≥ X = 5,0% RMSE so với Ridge kèm ý nghĩa thống kê (DM-HAC-HLN, α = 0,05, Holm); ngưỡng bảo thủ X = 5,0% được khóa từ biên phân tán 2%–25% trong tài liệu khi không dùng dự báo mây số trị ngày t + 1 ({paren_cite(arts_by_key['voyant2017machine'])}; {paren_cite(arts_by_key['yang2020verification'])}). • H2a: Giá trị TreeSHAP tương quan Spearman âm với CLOUD_AMT_t, RH2M_t và tương quan dương với TOA_SW_DWN_next, DTR_t. • H2b: Sai số chuẩn hóa nRMSE mùa mưa bão (tháng 9–12) cao hơn mùa khô (tháng 1–8) với khoảng tin cậy 95% Moving Block Bootstrap (B = 1.000) của ΔnRMSE nằm hoàn toàn trên 0.",
    )

    add_p(
        "Đối tượng nghiên cứu là bức xạ mặt trời ngày ALLSKY_SFC_SW_DWN (kWh/m²/ngày) và các biến khí tượng đồng hành tại ô lưới NASA POWER bao TP. Đà Nẵng (16,0544°B, 108,2022°Đ; 2015–2025, 4.018 ngày) và mở rộng kiểm tra Zero-shot tại ô lưới TP. Huế (16,4637°B, 107,5909°Đ; 2024–2025). Đề tài thuộc loại hình nghiên cứu ứng dụng thực nghiệm tính toán có đối chứng, thực hiện đủ 4 chức năng KHTN (mô tả chế độ 11 năm, dự báo có khoảng bất định là trọng tâm, giải thích qua SHAP và định hướng ứng dụng năng lượng tái tạo).",
        bold_prefix="1.3. Mục tiêu, đối tượng – phạm vi, loại hình và chức năng nghiên cứu: ",
    )

    # =========================================================================
    # PHẦN 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ KHOA HỌC
    # =========================================================================
    add_h1("PHẦN 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ KHOA HỌC")

    add_h2("2.1. Cơ sở vật lý truyền xạ khí quyển và chế độ bức xạ mặt trời miền Trung")
    add_p(
        f"Bức xạ mặt trời toàn phần tới mặt phẳng ngang tại mặt đất trong ngày (H_allsky) chịu sự chi phối của hai tầng vật lý: bức xạ đỉnh khí quyển (H_TOA) là hàm hình học thiên văn hoàn toàn tất định theo vĩ độ φ và ngày thứ DOY trong năm ({paren_cite(arts_by_key['sayago2020daily'])}), còn quá trình truyền qua khí quyển bị suy giảm phi tuyến bởi tán xạ Rayleigh, hấp thụ hơi nước – sol khí và đặc biệt là phản xạ cùng độ dày quang học của mây ({paren_cite(arts_by_key['rutan2015ceres'])}). Chỉ số quang đãng K_t = H_allsky / H_TOA chuẩn hóa trạng thái bầu trời và tách biến động thời tiết ngẫu nhiên khỏi chu kỳ thiên văn ({paren_cite(arts_by_key['marquez2013proposed'])}).",
    )

    add_h2("2.2. Tổng quan phản biện các hướng nghiên cứu và chuẩn thẩm định dữ liệu")
    add_p(
        "Chiến lược tìm kiếm tài liệu được thực hiện trên CrossRef, OpenAlex, Scopus và Google Scholar đến ngày 30/11/2026 với tổ hợp từ khóa Boolean: (\"solar irradiance\" OR \"daily solar radiation\" OR \"NASA POWER\" OR \"CERES SYN1deg\") AND (\"forecasting\" OR \"validation\" OR \"skill score\") AND (\"Random Forest\" OR \"XGBoost\" OR \"SHAP\" OR \"conformal prediction\" OR \"Vietnam\" OR \"Southeast Asia\"), tuyển chọn 20 bài báo bình duyệt có DOI thật và 3 tài liệu chuẩn dữ liệu quốc tế:",
    )
    add_p(
        f"(1) Độ không đảm bảo đo của dữ liệu vệ tinh – tái phân tích: Trong NASA POWER (NASA LaRC, 2025a, 2025b), nhóm bức xạ và mây thuộc sản phẩm vệ tinh CERES SYN1deg lưới 1° × 1°, còn nhóm khí tượng thuộc tái phân tích GMAO MERRA-2 lưới 0,5° × 0,625° ({paren_cite(arts_by_key['gelaro2017merra2'])}). Đối chiếu với 85 trạm toàn cầu (37 trạm mặt đất BSRN — WCRP BSRN, 2025 — và 48 phao biển), {inline_cite(arts_by_key['rutan2015ceres'])} xác định bức xạ sóng ngắn mặt đất CERES SYN1deg có độ lệch tháng +3,0 W/m² (5,7%) và độ lệch chuẩn ngày ~31,0 W/m² (15,3%, tức ~0,74 kWh/m²/ngày). Thẩm định trực tiếp bức xạ ngày NASA POWER ghi nhận RMSE = 1,78 MJ/m²/ngày (~0,49 kWh/m²/ngày) vào ngày quang mây tại Tây Ban Nha ({paren_cite(arts_by_key['sayago2020daily'])}); RMSE < 2,73 MJ/m²/ngày (~0,76 kWh/m²/ngày) và MBE = +0,65 MJ/m²/ngày tại Bồ Đào Nha ({paren_cite(arts_by_key['rodrigues2021evaluation'])}); RMSE 0,13–0,46 kWh/m²/ngày (ven biển TB 0,30; MBE +0,13) tại đới nhiệt đới Ghana ({paren_cite(arts_by_key['quansah2022assessment'])}); và RMSE gốc 3,398 MJ/m²/ngày (~0,944 kWh/m²/ngày) tại Indonesia ({paren_cite(arts_by_key['riyanto2026solar4'])}).",
    )
    add_p(
        f"(2) Chuẩn đánh giá, mô hình cây, SHAP và bất định: {inline_cite(arts_by_key['marquez2013proposed'])}, {inline_cite(arts_by_key['yang2018history'])} và {inline_cite(arts_by_key['yang2020verification'])} yêu cầu loại bỏ MAPE (bất ổn định khi bức xạ ngày mưa thấp) và dùng Forecast Skill Score (SS = 1 − RMSE_model / RMSE_ref) so với Climatology và Smart Persistence. Trên dữ liệu khí tượng dạng bảng, Random Forest ({paren_cite(arts_by_key['breiman2001random'])}) và XGBoost ({paren_cite(arts_by_key['chen2016xgboost'])}) thuộc nhóm mô hình phi tuyến hiệu quả hàng đầu ({paren_cite(arts_by_key['voyant2017machine'])}), được giải thích chính xác qua TreeSHAP ({paren_cite(arts_by_key['lundberg2020local'])}), kiểm định chuỗi thời gian qua {inline_cite(arts_by_key['diebold1995comparing'])} hiệu chỉnh mẫu hữu hạn {inline_cite(arts_by_key['harvey1997testing'])}, và định lượng khoảng dự báo phi tham số bằng Split Conformal Prediction ({paren_cite(arts_by_key['lei2018distribution'])}). Tại Đông Nam Á và Việt Nam, các công trình của {inline_cite(arts_by_key['safari2026solar1'])}, {inline_cite(arts_by_key['bui2022curtailment'])}, {inline_cite(arts_by_key['nguyen2025solar3'])} và {inline_cite(arts_by_key['nguyen2025solar2'])} khẳng định tiềm năng của học máy tập hợp cây, song {inline_cite(arts_by_key['riyanto2026solar4'])} cảnh báo nguy cơ rò rỉ biến đồng thời.",
    )

    add_h2("2.3. Xác lập khoảng trống tri thức có giới hạn phạm vi")
    add_p(
        "Trong phạm vi khảo sát trên CrossRef, OpenAlex, Scopus và Google Scholar tính đến tháng 11/2026 với bộ từ khóa nêu tại Mục 2.2, các nghiên cứu tại dải ven biển Trung Trung Bộ (Đà Nẵng – Huế) còn hạn chế ở sự kết hợp đồng thời ba yếu tố: (i) đăng ký trước (pre-registration) kèm kiểm thử tự động 0% rò rỉ biến ngày t + 1; (ii) đối chứng công bằng với cả Smart Persistence và Ridge dưới kiểm định DM-HAC-HLN hiệu chỉnh Holm; và (iii) lượng hóa sụt giảm độ phủ Conformal cùng đa cộng tuyến TreeSHAP trong mùa mưa bão gió mùa Đông Bắc.",
    )

    # =========================================================================
    # PHẦN 3. THIẾT KẾ NGHIÊN CỨU VÀ PHƯƠNG PHÁP
    # =========================================================================
    add_h1("PHẦN 3. THIẾT KẾ NGHIÊN CỨU VÀ PHƯƠNG PHÁP")

    add_h2("3.1. Thu thập dữ liệu theo nguyên tắc FAIR và thống kê mô tả")
    add_p(
        "Dữ liệu ngày gồm 11 tham số được truy xuất tự động qua kịch bản src/download_nasa_power.py từ giao diện lập trình NASA POWER Daily API v2.10.5 (community=RE, chuẩn thời gian mặt trời địa phương LST, giá trị khuyết mặc định -999,0; NASA LaRC, 2025a, 2025b). Để tuân thủ bốn nguyên tắc FAIR (Findable, Accessible, Interoperable, Reusable), toàn bộ phản hồi JSON nguyên bản chứa khối siêu dữ liệu header (xác nhận sources=[\"MERRA2\", \"SYN1DEG\", \"POWER\"], tọa độ lưới Đà Nẵng [108,202°Đ; 16,054°B; cao độ lưới 155,61 m] và Huế [107,591°Đ; 16,464°B; 164,53 m]), tệp CSV chuẩn hóa và tệp mã băm mật mã data/raw/SHA256SUMS.txt được lưu trữ đầy đủ kèm thẻ dữ liệu Data_Card.pdf. Kiểm tra chất lượng dữ liệu (QA/QC) xác nhận chuỗi 4.018 ngày tại Đà Nẵng (01/01/2015–31/12/2025) và 731 ngày tại Huế (01/01/2024–31/12/2025) liên tục tuyệt đối, có đúng 0 giá trị khuyết ở cả 11 tham số và mọi giá trị vật lý đều nằm trong miền hợp lệ (0 < ALLSKY_SFC_SW_DWN < TOA_SW_DWN).",
    )

    # Bảng 1 from descriptive_stats.csv
    b1_rows = []
    for _, r in desc_df.iterrows():
        b1_rows.append(
            [
                str(r["Variable"]),
                str(r["Unit"]),
                str(r["Source"]),
                f"{r['Mean']:.2f} ± {r['SD']:.2f}",
                f"{r['Median']:.2f} ({r['IQR']:.2f})",
                f"{r['Min']:.2f} – {r['Max']:.2f}",
                f"{r['Skewness']:+.2f}",
            ]
        )
    add_doc_table(
        "Bảng 1. Thống kê mô tả 11 biến bức xạ và khí tượng ngày tại ô lưới Đà Nẵng giai đoạn 2015–2025 (N = 4.018 ngày, 0 ngày khuyết)",
        ["Tham số", "Đơn vị", "Nguồn gốc", "Mean ± SD", "Median (IQR)", "Min – Max", "Độ lệch"],
        b1_rows,
        font_pt=9.5,
    )

    add_p(
        "Số liệu Bảng 1 và Hình 1 phản ánh rõ nét bản chất khí hậu bức xạ ven biển Đà Nẵng: bức xạ mặt đất trung bình đạt 4,84 ± 1,85 kWh/m²/ngày (trung vị 5,26 kWh/m²/ngày, lệch trái -0,57 do các đợt mưa mây dày kéo bức xạ xuống cực tiểu 0,33 kWh/m²/ngày), độ phủ mây trung bình cao (73,30 ± 27,12%) và lượng mưa ngày có phân phối lệch phải cực mạnh (+7,18; cực đại 386,08 mm/ngày vào các đợt mưa lớn miền Trung).",
    )
    add_figure(
        figs / "fig01_climatology_and_split.png",
        "Hình 1. (a) Chuỗi bức xạ mặt trời ngày tại Đà Nẵng giai đoạn 2015–2025 kèm ranh giới tách tập Test độc lập; (b) Phân phối bức xạ theo tháng làm nổi bật sự sụt giảm và phân tán rộng vào mùa mưa bão (tháng 9–12).",
    )

    add_h2("3.2. Kiến trúc 30 đặc trưng nhân quả thời gian và kiểm thử chống rò rỉ")
    add_p(
        "Mỗi mẫu học máy được định danh bởi cặp (feature_date = t, target_date = τ = t + 1) dự báo y_τ = ALLSKY_SFC_SW_DWN_{t+1}. Ba mươi đặc trưng X_t chia làm 4 cụm vật lý: (1) Hình học thiên văn tất định tại t + 1 (3 biến duy nhất ở tương lai được phép dùng: TOA_SW_DWN_next, sin_DOY_next, cos_DOY_next); (2) Lịch sử bức xạ tại ≤ t (12 biến: ALLSKY_t, độ trễ t−1, t−2, t−3, t−7, trung bình trượt 3 và 7 ngày, độ lệch chuẩn trượt 7 ngày, KT_t, KT_lag1, KT_roll3_mean, CLR_RATIO_t); (3) Động lực mây – ẩm – mưa tại ≤ t (8 biến: CLOUD_AMT_t, lag1, roll3_mean, diff1; RH2M_t, diff1; PRECTOTCORR_log_t, roll3_sum); (4) Nhiệt – áp – gió tại ≤ t (7 biến: T2M_t, biên độ nhiệt ngày DTR_t, DTR_lag1, PS_t, PS_diff1, WS10M_t, WS10M_roll3_mean). Sau khởi động độ trễ 7 ngày, tập Train gồm 3.279 mẫu (target_date ≤ 31/12/2023; loại bỏ dòng feature_date = 31/12/2023 vì mục tiêu thuộc 01/01/2024) và tập Test độc lập gồm 731 mẫu (01/01/2024–31/12/2025). Kiểm định chéo trên Train dùng TimeSeriesSplit(n_splits=5, gap=1) để ngăn nhãn mục tiêu cuối của fold train trùng với đặc trưng ALLSKY_t đầu của fold validation; cả 5 bài kiểm thử nhân quả trong tests/test_no_leakage.py đều đạt PASS 100%.",
    )

    add_h2("3.3. Thiết kế đối chứng 6 mô hình, kiểm định thống kê, Conformal và SHAP")
    bp = acf_json["best_params"]
    add_p(
        f"Sáu mô hình được đặt trên cùng một mặt bằng thông tin: (B1) Raw Persistence (y_hat_{{t+1}} = ALLSKY_t); (B2) DOY Climatology (trung bình tuần hoàn cửa sổ ±7 ngày theo ngày-trong-năm chỉ ước lượng trên phần train của từng fold); (B3) Smart Persistence chuẩn ngành (y_hat_{{t+1}} = KT_t · TOA_SW_DWN_{{t+1}}); (B4) Hồi quy tuyến tính điều chuẩn L2 Ridge kết hợp StandardScaler nội bộ từng fold (tinh chỉnh 20 giá trị log-alpha trên [10^-3, 10^4], tối ưu CV đạt α = {bp['Ridge']['alpha']:.4f}); (M1) Random Forest Regressor và (M2) XGBoost Regressor cùng được tìm kiếm ngẫu nhiên đúng n_iter = 20 cấu hình trên cùng 5-fold TimeSeriesSplit(gap=1) với hạt giống cố định 42 (cấu hình tối ưu CV: Random Forest đạt n_estimators={bp['RandomForest']['n_estimators']}, max_depth={bp['RandomForest']['max_depth']}, min_samples_leaf={bp['RandomForest']['min_samples_leaf']}, max_features={bp['RandomForest']['max_features']}; XGBoost đạt n_estimators={bp['XGBoost']['n_estimators']}, max_depth={bp['XGBoost']['max_depth']}, learning_rate={bp['XGBoost']['learning_rate']}, subsample={bp['XGBoost']['subsample']}, colsample_bytree={bp['XGBoost']['colsample_bytree']}, reg_lambda={bp['XGBoost']['reg_lambda']}). Sau khi khóa siêu tham số, các mô hình được huấn luyện lại trên toàn bộ tập Train 2015–2023 với 5 hạt giống độc lập SEEDS = [42, 123, 456, 789, 2026] và suy luận trên tập Test đúng một lần duy nhất.",
    )
    add_p(
        f"Hiệu năng dự báo được đánh giá qua chỉ số chính Forecast Skill Score (SS_clim, SS_smart) cùng RMSE, MAE, nRMSE (%), MBE và R² ({paren_cite(arts_by_key['yang2020verification'])}). Để tính khoảng tin cậy 95% bảo toàn cấu trúc phụ thuộc chuỗi, nghiên cứu khảo sát hàm tự tương quan phần dư ngoài mẫu trên tập Train (N_oof = 2.730; Hình C1 tại Phụ lục C): hệ số ACF(1) = {acf_json['train_oof_acf']['acf_values'][1]:.3f} đã nằm trong dải nhiễu trắng ±{acf_json['train_oof_acf']['ci_bound']:.3f} nhờ các biến trễ hấp thụ quán tính bậc nhất, song theo quy tắc đăng ký trước L = max(7, k_ACF), độ dài khối L = 7 ngày được chọn cho 1.000 mẫu Moving Block Bootstrap nhằm bao phủ trọn chu kỳ synop tuần lễ (trùng khớp với dao động ACF(7) = {acf_json['test_residual_acf']['acf_values'][7]:.3f} trên tập Test). Sự khác biệt giữa các mô hình trên tập Test được kiểm định chính thức bằng kiểm định Diebold–Mariano trên hiệu sai số bình phương d_τ = e_{{1,τ}}² − e_{{2,τ}}² sử dụng ước lượng phương sai Newey–West HAC (nhân Bartlett, băng thông tự động q = 6 ngày) kèm hệ số hiệu chỉnh mẫu hữu hạn Harvey–Leybourne–Newbold đối chiếu phân phối Student-t (df = 730) và kiểm định phụ Wilcoxon signed-rank, áp dụng hiệu chỉnh bậc thang Holm–Bonferroni trên họ 6 cặp so sánh ({paren_cite(arts_by_key['diebold1995comparing'])}; {paren_cite(arts_by_key['harvey1997testing'])}). Cuối cùng, khoảng dự báo phi tham số 90% được kiến tạo bằng Split Conformal Prediction ({paren_cite(arts_by_key['lei2018distribution'])}) hiệu chuẩn trên trọn năm 2023 (365 ngày) độc lập trước tập Test; đồng thời giải thích mô hình bằng TreeSHAP chính xác trên cả 5 hạt giống ({paren_cite(arts_by_key['lundberg2020local'])}).",
    )

    # =========================================================================
    # PHẦN 4. KẾT QUẢ NGHIÊN CỨU
    # =========================================================================
    add_h1("PHẦN 4. KẾT QUẢ NGHIÊN CỨU")

    add_h2("4.1. Hiệu năng đối chứng trên tập kiểm tra độc lập và độ ổn định hạt giống")
    b2_rows = []
    for _, r in main_df.iterrows():
        b2_rows.append(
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
    add_doc_table(
        "Bảng 2. Kết quả đối chứng 6 mô hình trên tập kiểm tra độc lập 2024–2025 (N = 731 ngày) kèm khoảng tin cậy 95% Moving Block Bootstrap (B = 1.000, L = 7 ngày)",
        ["Mô hình", "RMSE [95% CI]", "MAE", "nRMSE", "MBE", "R²", "SS_clim", "SS_smart [95% CI]"],
        b2_rows,
        font_pt=9.2,
    )

    rf_sd = seed_df.loc[seed_df["Model"] == "Random Forest"].iloc[0]
    xgb_sd = seed_df.loc[seed_df["Model"] == "XGBoost"].iloc[0]
    add_p(
        f"Kết quả thực nghiệm tại Bảng 2 và Hình 2 cho thấy sự phân tầng hiệu năng rất rõ rệt giữa nhóm mô hình tham chiếu đơn biến và nhóm mô hình học máy đa biến có đặc trưng vật lý. Baseline DOY Climatology có sai số lớn nhất (RMSE = 1,511 kWh/m²/ngày, R² = 0,344, SS_smart = -10,99%) kèm thiên lệch dự báo thừa MBE = +0,192 kWh/m²/ngày do không nắm bắt được các đợt mây mưa ngắn hạn trong năm 2024–2025. Hai mô hình quán tính Raw Persistence và Smart Persistence đạt RMSE lần lượt là 1,362 và 1,362 kWh/m²/ngày (chênh lệch tuyệt đối 1,3618 so với 1,3615 kWh/m²/ngày vì biến thiên bức xạ đỉnh khí quyển giữa hai ngày liên tiếp rất nhỏ). Cả ba mô hình khai thác 30 đặc trưng nhân quả đều vượt xa mốc chuẩn ngành: Ridge đạt RMSE = 1,179 kWh/m²/ngày (SS_smart = +13,43%), Random Forest đạt RMSE = 1,171 kWh/m²/ngày (SS_smart = +14,03%), và XGBoost dẫn đầu trên mọi tiêu chí sai số với RMSE = 1,151 kWh/m²/ngày (95% CI [1,051; 1,261]), MAE = 0,838 kWh/m²/ngày, nRMSE = 24,61%, R² = 0,619, nâng kỹ năng dự báo lên +23,81% so với Climatology và +15,43% (95% CI [+12,2%; +18,2%]) so với Smart Persistence. Xét qua 5 hạt giống độc lập, cả hai họ mô hình cây đều thể hiện độ ổn định số học rất cao: RMSE cá thể của XGBoost đạt {xgb_sd['RMSE_seed_mean']:.4f} ± {xgb_sd['RMSE_seed_sd']:.4f} kWh/m²/ngày (tổ hợp 5-seed giảm nhẹ xuống {xgb_sd['Ensemble_5Seed_RMSE']:.4f}) và Random Forest đạt {rf_sd['RMSE_seed_mean']:.4f} ± {rf_sd['RMSE_seed_sd']:.4f} kWh/m²/ngày.",
    )
    add_figure(
        figs / "fig02_model_benchmark_ci.png",
        "Hình 2. So sánh trực quan RMSE (a) và chỉ số kỹ năng dự báo SS_smart (b) kèm thanh sai số khoảng tin cậy 95% Moving Block Bootstrap của 6 mô hình trên tập Test 2024–2025.",
    )

    add_h2("4.2. Kiểm định thống kê DM-HAC-HLN và đánh giá trung thực giả thuyết H1a, H1b")
    b3_rows = []
    for _, r in stat_df.iterrows():
        b3_rows.append(
            [
                str(r["Comparison"]),
                f"{r['RMSE_1']:.3f} vs {r['RMSE_2']:.3f}",
                f"{r['RMSE_Reduction_pct']:+.2f}%",
                f"{r['dm_hln_stat']:.3f}",
                f"{r['dm_hln_p_one_sided_holm']:.3e}" if r["dm_hln_p_one_sided_holm"] < 0.001 else f"{r['dm_hln_p_one_sided_holm']:.4f}",
                f"{r['dm_hln_p_two_sided_holm']:.3e}" if r["dm_hln_p_two_sided_holm"] < 0.001 else f"{r['dm_hln_p_two_sided_holm']:.4f}",
                f"{r['wilcoxon_p_two_sided_holm']:.3e}" if r["wilcoxon_p_two_sided_holm"] < 0.001 else f"{r['wilcoxon_p_two_sided_holm']:.4f}",
                "Có" if bool(r["reject_dm_hln_p_two_sided_holm_005"]) else "Không",
            ]
        )
    add_doc_table(
        "Bảng 3. Kết quả kiểm định Diebold–Mariano HAC-HLN (q = 6 ngày) và Wilcoxon kèm hiệu chỉnh đa so sánh Holm–Bonferroni trên họ 6 cặp so sánh (N = 731)",
        ["Cặp đối chứng", "RMSE (1 vs 2)", "Giảm RMSE", "DM-HLN", "p_1-phía (Holm)", "p_2-phía (Holm)", "Wilcoxon p_2 (Holm)", "Ý nghĩa α=0,05"],
        b3_rows,
        font_pt=8.8,
    )

    add_p(
        "Đối chiếu Bảng 3 với hệ giả thuyết đã đăng ký trước cho phép rút ra hai kết luận định lượng minh bạch. Thứ nhất, giả thuyết H1a được ủng hộ mạnh mẽ: so với Smart Persistence, tổ hợp XGBoost giảm trung bình bình phương sai số -0,5281 (kWh/m²/ngày)², đạt thống kê DM-HLN = -6,404 với p_1-phía,Holm = 5,44e-10 và p_2-phía,Holm = 1,09e-09 (kiểm định phụ Wilcoxon cũng đồng thuận ở p_2-phía,Holm = 5,32e-05). Thứ hai, đối với giả thuyết H1b (XGBoost đối đầu hồi quy tuyến tính Ridge), kết quả ghi nhận một phát hiện âm tính một phần rất đáng chú ý: xét về ý nghĩa thống kê thuần túy, XGBoost vượt trội có ý nghĩa so với Ridge sau hiệu chỉnh Holm (DM-HLN = -2,336, p_1-phía,Holm = 0,0197 < 0,05; p_2-phía,Holm = 0,0395 < 0,05) cũng như vượt Random Forest (DM-HLN = -2,529, p_2-phía,Holm = 0,0350), trong khi Random Forest không khác biệt có ý nghĩa với Ridge (mức giảm 0,68%, p_2-phía,Holm = 0,4890). Tuy nhiên, xét về độ lớn hiệu ứng thực tiễn, mức giảm RMSE của XGBoost so với Ridge chỉ đạt +2,31%, không vượt qua ngưỡng X = 5,0% đã khóa cứng trong bản đăng ký trước. Tuân thủ nguyên tắc liêm chính chống HARKing, nghiên cứu kết luận bác bỏ phần ngưỡng biên độ 5,0% của giả thuyết H1b.",
    )

    add_h2("4.3. Khoảng dự báo Split Conformal 90% và phân tích mùa mưa bão (H2b)")
    b4_rows = []
    for _, r in conf_df.iterrows():
        b4_rows.append(
            [
                str(r["Regime"]),
                str(int(r["N_days"])),
                f"{r['Empirical_Coverage_pct']:.2f}% ({r['Coverage_Gap_pct']:+.2f}%)",
                f"{r['MPIW_kWh_m2_day']:.3f} ({r['PINAW_pct_of_range']:.1f}%)",
                "—",
                "—",
            ]
        )
    for _, r in seas_df.iterrows():
        b4_rows.append(
            [
                f"Sai số điểm XGB: {r['Season']}",
                str(int(r["N_days"])),
                "—",
                "—",
                f"{r['RMSE']:.3f} (MAE {r['MAE']:.3f})",
                f"{r['nRMSE_pct']:.2f}% [{r['nRMSE_ci_low']:.2f}, {r['nRMSE_ci_high']:.2f}]",
            ]
        )
    add_doc_table(
        "Bảng 4. Độ phủ thực nghiệm của khoảng dự báo Split Conformal 90% (q_0,90 = 1,817 kWh/m²/ngày) và phân rã sai số điểm XGBoost giữa mùa khô với mùa mưa bão Đà Nẵng",
        ["Chế độ / Phân tầng mùa", "Số ngày", "Độ phủ PICP (Lệch)", "Độ rộng MPIW (PINAW)", "RMSE (MAE)", "nRMSE [95% Block CI]"],
        b4_rows,
        font_pt=9.0,
    )

    add_p(
        f"Bảng 4 và Hình 3 minh chứng hiệu quả đồng thời chỉ rõ giới hạn theo mùa của suy luận Conformal phi tham số. Trên toàn bộ 731 ngày kiểm tra, khoảng dự báo Split Conformal 90% đạt độ phủ thực nghiệm 90,42% (lệch +0,42% so với mức danh định 90,0%, độ rộng trung bình MPIW = 3,629 kWh/m²/ngày), xác nhận tính hợp lệ biên hữu hạn mẫu. Tuy nhiên, khi tách theo chế độ gió mùa, độ phủ trong mùa khô (tháng 1–8, N = 487) đạt 91,17% nhưng sụt xuống 88,93% (-1,07% dưới mức danh định) trong mùa mưa bão (tháng 9–12, N = 244). Song hành với hiện tượng đó, sai số tương đối nRMSE của XGBoost tăng vọt từ 21,72% (mùa khô, bức xạ trung bình 5,232 kWh/m²/ngày) lên 33,05% (mùa mưa bão, bức xạ trung bình giảm còn 3,572 kWh/m²/ngày). Hiệu số ΔnRMSE = +11,32 điểm phần trăm có khoảng tin cậy 95% Moving Block Bootstrap là [+6,71%; +18,15%], nằm hoàn toàn trên 0 và xác nhận trọn vẹn giả thuyết H2b.",
    )
    add_figure(
        figs / "fig04_conformal_90pi_monsoon.png",
        "Hình 3. (a) Dải dự báo Split Conformal 90% trên giai đoạn chuyển tiếp từ mùa khô sang mùa mưa bão năm 2024; (b) Độ phủ thực nghiệm PICP (%) tổng thể và phân tách theo hai mùa.",
    )

    add_h2("4.4. Giải thích mô hình TreeSHAP, tính nhất quán vật lý (H2a) và cụm biến")
    b5_rows = []
    for _, r in shap_phys_df.iterrows():
        b5_rows.append(
            [
                f"Biến kiểm tra: {r['feature']}",
                "Âm (<0)" if r["expected_sign"] == "negative" else "Dương (>0)",
                f"{r['xgb_spearman_rho']:+.3f} ({'Đúng' if r['xgb_consistent'] else 'Ngược'})",
                f"{r['rf_spearman_rho']:+.3f} ({'Đúng' if r['rf_consistent'] else 'Ngược'})",
                str(r["physical_mechanism"])[:58] + "...",
            ]
        )
    for _, r in shap_grp_df.iterrows():
        b5_rows.append(
            [
                f"Tổng hợp: {r['group']} ({int(r['n_features'])} biến)",
                "Cụm cộng tính",
                f"|Φ|={r['xgb_group_mean_abs_shap']:.3f} ({r['xgb_share_pct']:.1f}%)",
                f"|Φ|={r['rf_group_mean_abs_shap']:.3f} ({r['rf_share_pct']:.1f}%)",
                "Tổng |SHAP| cộng gộp xử lý chia sẻ tín hiệu đa cộng tuyến",
            ]
        )
    add_doc_table(
        "Bảng 5. Kiểm chứng tính nhất quán dấu vật lý của TreeSHAP (H2a) và tỷ trọng đóng góp cộng gộp theo 4 cụm đặc trưng tương quan trên tập Test",
        ["Đặc trưng / Cụm vật lý", "Kỳ vọng", "XGBoost (5-seed)", "Random Forest (5-seed)", "Ý nghĩa cơ chế truyền xạ / Thống kê"],
        b5_rows,
        font_pt=8.9,
    )

    add_p(
        f"Phân tích TreeSHAP trên tập Test (Bảng 5, Hình 4 và Hình C2–C3 tại Phụ lục C) cho thấy thứ hạng đặc trưng cực kỳ ổn định qua 5 seeds: tương quan hạng Spearman trung bình từng cặp đạt {shap_stab['xgb_pairwise_seed_spearman_mean']:.3f} ở XGBoost (tối thiểu {shap_stab['xgb_pairwise_seed_spearman_min']:.3f}) và {shap_stab['rf_pairwise_seed_spearman_mean']:.3f} ở Random Forest; tương quan hạng giữa hai họ mô hình đạt ρ_s = {shap_stab['xgb_vs_rf_spearman_rho']:.3f} (p = 1,47e-09). Năm biến dẫn đầu XGBoost là ALLSKY_t (Mean |SHAP| = 0,504 kWh/m²/ngày), TOA_SW_DWN_next (0,270), PRECTOTCORR_log_t (0,182), cos_DOY_next (0,180) và CLOUD_AMT_t (0,167). Ở giả thuyết H2a, CLOUD_AMT_t (ρ_s = -0,964 ở XGB; -0,916 ở RF), TOA_SW_DWN_next (+0,953; +0,867) và DTR_t (+0,486; +0,635) khớp tuyệt đối cơ chế truyền xạ trên cả hai mô hình; riêng RH2M_t mang dấu âm đúng kỳ vọng trên RF (ρ_s = -0,655) nhưng dương biên nhỏ trên XGB (+0,357, hạng 23/30, Mean |SHAP| = 0,014). Khi gom theo 4 cụm biến tương quan (Hình C3b), Cụm lịch sử bức xạ chiếm 40,7%, Cụm thiên văn 26,9%, Cụm mây – ẩm – mưa 22,4% và Cụm nhiệt – áp – gió 10,0% tổng |Φ| của XGBoost.",
    )
    add_figure(
        figs / "fig05_shap_beeswarm.png",
        "Hình 4. Biểu đồ Beeswarm phân bố đóng góp biên TreeSHAP của 15 đặc trưng hàng đầu trên tập Test (N = 731).",
        width_cm=fig_width_cm * 0.90,
    )

    add_h2("4.5. Chi phí tính toán, ngày mưa cực đoan và chuyển giao không gian sang Huế")
    b6_rows = []
    for _, r in cost_df.iterrows():
        m_short = str(r["Model"]).split(": ")[-1].replace(" (5-seed)", "")
        hue_match = hue_df.loc[hue_df["Model_Display"].str.contains(m_short.split()[0])]
        h_str = f"{hue_match['RMSE'].iloc[0]:.3f} ({hue_match['SS_smart'].iloc[0]*100:+.2f}%)" if len(hue_match) else "—"
        b6_rows.append(
            [
                str(r["Model"]),
                f"{r['Total_5Seed_Train_Time_s']:.3f} s",
                f"{r['Infer_Time_731Days_ms']:.2f} ms",
                f"{r['Model_Size_KB']:.1f} KB",
                h_str,
            ]
        )
    add_doc_table(
        "Bảng 6. Chi phí tính toán thực tế trên máy trạm cá nhân (Intel 2 nhân vật lý / 4 luồng, RAM 7,84 GB) và hiệu năng chuyển giao Zero-shot sang ô lưới TP. Huế (N = 723 ngày)",
        ["Mô hình", "Tổng thời gian Train", "Suy luận 731 ngày", "Dung lượng", "Zero-shot Huế RMSE (SS_smart)"],
        b6_rows,
        font_pt=9.2,
    )

    ext_xgb_norm = ext_df.loc[(ext_df["Model"] == "XGBoost") & (ext_df["Regime"].str.contains("bình thường"))].iloc[0]
    ext_xgb_bad = ext_df.loc[(ext_df["Model"] == "XGBoost") & (ext_df["Regime"].str.contains("cực đoan"))].iloc[0]
    xgb_cost_r = cost_df.loc[cost_df["Model"].str.contains("XGBoost")].iloc[0]
    rf_cost_r = cost_df.loc[cost_df["Model"].str.contains("Random Forest")].iloc[0]
    speedup_ratio = rf_cost_r["Total_5Seed_Train_Time_s"] / max(xgb_cost_r["Total_5Seed_Train_Time_s"], 1e-6)
    size_ratio = rf_cost_r["Model_Size_KB"] / max(xgb_cost_r["Model_Size_KB"], 1e-6)
    add_p(
        f"Bảng 6 (và Hình C4 tại Phụ lục C) lượng hóa chi phí tính toán và sức chịu đựng ngoài phân phối của mô hình. Tổ hợp 5 seeds XGBoost chỉ mất {xgb_cost_r['Total_5Seed_Train_Time_s']:.3f} giây huấn luyện và {xgb_cost_r['Infer_Time_731Days_ms']:.2f} ms suy luận 731 ngày ({xgb_cost_r['Model_Size_KB']:.1f} KB), nhanh gấp {speedup_ratio:.1f} lần và gọn hơn {size_ratio:.1f} lần so với Random Forest ({rf_cost_r['Total_5Seed_Train_Time_s']:.3f} giây; {rf_cost_r['Model_Size_KB']:.1f} KB). Trên nhóm 5% ngày mưa/mây cực đoan nhất tại Đà Nẵng (N = 37 ngày, mưa TB {ext_xgb_bad['Mean_Precip_mm']:.1f} mm/ngày, mây 99,5%, bức xạ thực còn {ext_xgb_bad['Mean_Obs_ALLSKY']:.2f} kWh/m²/ngày), RMSE của XGBoost tăng từ {ext_xgb_norm['RMSE']:.3f} (nhóm 95% ngày thường, SS_smart = +17,12%) lên {ext_xgb_bad['RMSE']:.3f} kWh/m²/ngày kèm dự báo thừa MBE = {ext_xgb_bad['MBE']:+.3f} (SS_smart = {ext_xgb_bad['SS_smart']*100:+.2f}%). Ngược lại, khi chuyển giao không huấn luyện lại sang ô lưới TP. Huế bên kia đèo Hải Vân (N = 723 ngày, 2024–2025), trong khi DOY Climatology Đà Nẵng sụp đổ (RMSE = 1,636; MBE = +0,785; SS_smart = -32,53%), cả ba mô hình học máy đều bảo toàn kỹ năng dương so với Smart Persistence tại Huế: Random Forest đạt +7,25% (RMSE = 1,145), Ridge đạt +5,64% (RMSE = 1,165) và XGBoost đạt +4,50% (RMSE = 1,179), dù có thiên lệch dương MBE +0,385 đến +0,469 kWh/m²/ngày.",
    )

    # =========================================================================
    # PHẦN 5. THẢO LUẬN
    # =========================================================================
    add_h1("PHẦN 5. THẢO LUẬN")

    add_h2("5.1. Ý nghĩa vật lý của khoảng cách hiệu năng và giá trị của kết quả âm tính H1b")
    add_p(
        f"Việc XGBoost và Random Forest tạo ra bước nhảy kỹ năng +14,03% đến +15,43% so với Smart Persistence khẳng định rằng giả định bảo toàn chỉ số quang đãng K_t giữa hai ngày liên tiếp là không đủ trong khí hậu ven biển nhiệt đới gió mùa: các đợt không khí lạnh hoặc nhiễu động nhiệt đới thường kéo bức xạ về trạng thái trung bình khí hậu sau 24–48 giờ, và thông tin kết hợp từ biên độ nhiệt ngày DTR_t, biến thiên mây 24 giờ cùng lượng mưa giúp mô hình học máy điều chỉnh hiệu quả xu thế hồi quy về trung bình có điều kiện ({paren_cite(arts_by_key['yang2020verification'])}; {paren_cite(arts_by_key['safari2026solar1'])}). Song song đó, phát hiện âm tính một phần ở giả thuyết H1b — XGBoost thắng Ridge có ý nghĩa thống kê (p_Holm = 0,0197) nhưng biên độ giảm RMSE chỉ đạt 2,31% thay vì ≥ 5,0% — mang lại bài học khoa học sâu sắc: khi người nghiên cứu đã kiến tạo đúng các biến phi tuyến có cơ sở vật lý (như tỷ số KT_t, CLR_RATIO_t, logarit lượng mưa và cặp điều hòa sin/cos DOY), một mô hình tuyến tính điều chuẩn L2 đã khai thác được tới 87% lợi thế kỹ năng khả dĩ (+13,43% trên +15,43%). Phần lợi thế tăng thêm 2,31% của XGBoost đến từ việc nắm bắt ngưỡng phi tuyến gãy khúc khi độ phủ mây vượt 85% (Hình C2b tại Phụ lục C), còn bức tường sai số ~1,15 kWh/m²/ngày phản ánh bất định ngẫu nhiên nội tại của sự hình thành mây ngày t + 1 mà không một thuật toán tự hồi quy thuần túy nào vượt qua được nếu thiếu dự báo thời tiết số trị (NWP).",
    )

    add_h2("5.2. Đa cộng tuyến khí quyển trong TreeSHAP và ranh giới giải thích – nhân quả")
    add_p(
        f"Sự đối lập dấu tương quan SHAP của biến độ ẩm tương đối RH2M_t giữa Random Forest (ρ_s = -0,655) và XGBoost (ρ_s = +0,357 với biên độ rất nhỏ 0,014 kWh/m²/ngày) là minh chứng thực nghiệm rõ ràng cho hiện tượng phân chia tín hiệu giữa các biến đồng tuyến ({paren_cite(arts_by_key['lundberg2020local'])}). Trong khí quyển nhiệt đới ẩm Đà Nẵng, độ ẩm tương đối, độ che phủ mây và lượng mưa gắn kết chặt chẽ với nhau. Ở Random Forest, các cây độc lập lấy mẫu ngẫu nhiên tập con đặc trưng (max_features = 0,6) nên RH2M_t thường xuyên được chọn thay mặt cho trạng thái mây ẩm và nhận dấu âm trực tiếp. Ngược lại, ở XGBoost học tuần tự trên phần dư với độ sâu cây nông (max_depth = 3), các nhánh tách đầu tiên ưu tiên dùng PRECTOTCORR_log_t và CLOUD_AMT_t để chiết xuất toàn bộ mức sụt giảm bức xạ do mây mưa; ở các cây sau, RH2M_t chỉ còn đóng vai trò hiệu chỉnh phần dư vi mô giữa ngày ẩm mù nhẹ và ngày mưa dông lớn. Điều này củng cố nguyên tắc cốt lõi: giá trị SHAP chỉ giải thích hành vi toán học của hàm dự báo trên phân phối dữ liệu, tuyệt đối không tự nó chứng minh quan hệ nhân quả vật lý độc lập, và việc đánh giá theo cụm biến cộng tính (Cụm mây – ẩm – mưa chiếm 22,4%) là thiết yếu.",
    )

    add_h2("5.3. Hạn chế không gian, giả định vận hành Hindcast và đạo đức dữ liệu")
    add_p(
        f"Nghiên cứu tồn tại ba giới hạn cần được nhận diện tường minh khi diễn giải ứng dụng. Một là sai số đại diện không gian và lệch độ phân giải lưới: bức xạ CERES SYN1deg đại diện cho trung bình cả ô lưới 1° × 1° (~110 km × 110 km, độ bất định nội tại ~0,74 kWh/m²/ngày theo {inline_cite(arts_by_key['rutan2015ceres'])}) bao trùm cả mặt biển Vịnh Đà Nẵng lẫn sườn núi Trường Sơn – Hải Vân, trong khi khí tượng MERRA-2 có lưới 0,5° × 0,625° ({paren_cite(arts_by_key['gelaro2017merra2'])}). Thử nghiệm chuyển giao sang TP. Huế minh họa trực tiếp hiệu ứng địa hình này: bức chắn đèo Hải Vân giữ mây tầng thấp mùa đông dày đặc hơn ở phía Bắc (bức xạ trung bình Huế chỉ 4,11 kWh/m²/ngày), gây thiên lệch dương MBE ~ +0,4 kWh/m²/ngày cho các mô hình huấn luyện tại Đà Nẵng và khiến mô hình lấy mẫu túi Random Forest (+7,25%) khái quát hóa không gian tốt hơn mô hình khớp sát cực trị địa phương XGBoost (+4,50%). Hai là giả định vận hành Hindcast: thí nghiệm giả định trung bình ngày t có sẵn ngay cuối ngày t, trong khi sản phẩm CERES/MERRA-2 thực tế có độ trễ xử lý vài ngày và vào 5% ngày mưa bão cực đoan, việc thiếu dự báo mây NWP ngày t + 1 khiến mô hình dự báo thừa đáng kể (MBE = +1,21 kWh/m²/ngày). Ba là về đạo đức và pháp lý dữ liệu: dù dữ liệu khí quyển lưới vĩ mô thuộc phạm vi công cộng và không chứa thông tin định danh cá nhân (không phát sinh rủi ro quyền riêng tư), người dùng cần lưu ý thiên lệch ước lượng vệ tinh ở dải ven biển nhiệt đới nhiều mây ({paren_cite(arts_by_key['quansah2022assessment'])}) để tránh quyết định đầu tư sai lệch cho dự án điện mặt trời quy mô nhỏ. Nghiên cứu thực hiện ghi công nguyên văn theo quy định của NASA: \"These data were obtained from the NASA Langley Research Center (LaRC) POWER Project funded through the NASA Earth Science/Applied Science Program.\"",
    )

    # =========================================================================
    # PHẦN 6. KẾT LUẬN VÀ KIẾN NGHỊ
    # =========================================================================
    add_h1("PHẦN 6. KẾT LUẬN VÀ KIẾN NGHỊ")

    add_p(
        "Từ quy trình thực nghiệm đối chứng đã đăng ký trước trên chuỗi dữ liệu 11 năm (2015–2025) tại ô lưới NASA POWER bao thành phố Đà Nẵng, nghiên cứu rút ra bốn kết luận chính: (1) Kiến trúc tách tập theo ngày mục tiêu τ = t + 1 kết hợp kiểm thử tự động loại bỏ triệt để rò rỉ dữ liệu thời gian và bảo đảm tính tái lập hoàn toàn qua 5 hạt giống ngẫu nhiên (SD_RMSE = 0,0022 kWh/m²/ngày). (2) Tổ hợp XGBoost đạt hiệu năng cao nhất (RMSE = 1,151 kWh/m²/ngày, SS_smart = +15,43%, p_Holm = 5,44e-10), xác nhận giả thuyết H1a; tuy thắng có ý nghĩa thống kê trước hồi quy Ridge (p_Holm = 0,0197), biên độ giảm RMSE chỉ đạt 2,31% (< ngưỡng 5,0% của H1b), cho thấy thiết kế đặc trưng vật lý tốt đóng vai trò quan trọng không kém độ phức tạp thuật toán. (3) Khoảng dự báo Split Conformal 90% đạt độ phủ chuẩn xác 90,42% toàn tập nhưng sụt xuống 88,93% trong mùa mưa bão (tháng 9–12), đi kèm mức tăng sai số tương đối ΔnRMSE = +11,32% (95% CI [+6,71%; +18,15%], xác nhận H2b). (4) Phân tích TreeSHAP ổn định cao giữa các hạt giống (ρ_s = 0,986) và nhất quán vật lý ở cấp độ cụm đặc trưng, đồng thời mô hình vẫn giữ kỹ năng dương (+4,50% đến +7,25%) khi chuyển giao không huấn luyện lại sang ô lưới TP. Huế.",
    )
    add_p(
        "Hướng phát triển tiếp theo cần được triển khai dưới dạng một đề cương nghiên cứu liên ngành kết hợp ba lĩnh vực: Khí tượng học – Vật lý khí quyển (tích hợp trường dự báo mây và bức xạ từ mô hình dự báo thời tiết số trị ECMWF/GFS ở chân trời 24–48 giờ), Kỹ thuật điện – Đo lường (lắp đặt và đồng bộ dữ liệu bức xạ kế chuẩn pyranometer mặt đất tại Đà Nẵng để hiệu chỉnh sai số đại diện ô lưới 110 km), và Khoa học máy tính (áp dụng Adaptive Conformal Inference thích nghi theo chế độ gió mùa để khắc phục sụt giảm độ phủ vào mùa mưa bão).",
    )

    # =========================================================================
    # PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN (1–2 TRANG)
    # =========================================================================
    add_h1("PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN")

    add_p(
        "Thực hiện trọn vẹn Dự án 10 đã giúp tôi chuyển hóa lý thuyết sáu chương của học phần thành năng lực kiểm soát bằng chứng thực chất:",
    )
    add_p(
        "• Chương 1 & Chương 2 (Bản chất KHTN, câu hỏi – giả thuyết và khoảng trống có giới hạn): Thay vì chỉ chạy thuật toán tối ưu điểm số, tôi định vị rõ bài toán thuộc nghiên cứu ứng dụng thực nghiệm tính toán phục vụ chức năng dự báo có giải thích, ghim môi trường Python 3.11.9 tương thích Google Colab và cố định 5 hạt giống. Khi tổng quan 20 bài báo bình duyệt qua CrossRef API, khó khăn về độ phân tán rộng của mức cải thiện RMSE trong tài liệu được tôi giải quyết bằng cách giới hạn phạm vi tuyên bố khoảng trống tri thức và khóa ngưỡng bảo thủ X = 5,0% trước thực nghiệm.",
    )
    add_p(
        "• Chương 3 & Chương 4 (Thiết kế đối chứng, dữ liệu FAIR, độ bất định và kiểm định thống kê): Vòng thẩm định phản biện giúp tôi khắc phục triệt để bẫy rò rỉ tại biên năm 2023-12-31 và giao điểm các fold CV bằng quy tắc tách theo target_date, đặt gap=1 và kiểm thử tự động pytest. Đồng thời, việc đối chiếu header JSON cùng sai số chuẩn BSRN (~0,74 kWh/m²/ngày), kết hợp kiểm định DM-HAC-HLN hiệu chỉnh Holm, Moving Block Bootstrap L = 7 ngày và Split Conformal 90% giúp biến dữ liệu thô thành bằng chứng có khoảng bất định chặt chẽ.",
    )
    add_p(
        "• Chương 5 & Chương 6 (Lập luận IMRAD, liêm chính khoa học và trách nhiệm sử dụng AI): Bài học sâu sắc nhất đến từ việc giữ nguyên bản đăng ký trước (commit bc6d524) khi đối diện kết quả XGBoost chỉ giảm 2,31% RMSE trước Ridge (< 5,0%) và RH2M_t đổi dấu SHAP do đa cộng tuyến với mưa/mây, qua đó khám phá ra vai trò tuyến tính hóa của các biến vật lý. Việc tự rà soát trực quan phát hiện lỗi lọc chuỗi con \"5%\" trùng \"95%\" ở đồ thị cực đoan cũng khẳng định AI chỉ là công cụ hỗ trợ, còn người nghiên cứu chịu trách nhiệm kiểm chứng cuối cùng.",
    )

    doc.add_page_break()

    # =========================================================================
    # 8. TÀI LIỆU THAM KHẢO (APA 7TH EDITION - 100% BIDIRECTIONAL MATCH)
    # =========================================================================
    add_h1("TÀI LIỆU THAM KHẢO")

    ref_entries: list[tuple[str, str]] = []
    for art in lit_data["articles"]:
        sort_key = f"{art['first_author_family'].lower()}_{art['year']}_{art['title'][:20].lower()}"
        au_str = format_apa_authors(art["authors"])
        yr = art["year"]
        title = art["title"]
        jour = art["journal"]
        vol = art.get("volume", "")
        iss = art.get("issue", "")
        pg = art.get("page", "")
        doi_url = f"https://doi.org/{art['doi']}"

        if "proceedings" in art.get("type", ""):
            loc_part = f"In {jour}" + (f" (pp. {pg})." if pg else ".")
        else:
            vol_iss = f"{vol}({iss})" if (vol and iss) else vol
            parts = [p for p in [jour, vol_iss, pg] if p]
            loc_part = ", ".join(parts) + "."
        apa_line = f"{au_str} ({yr}). {title}. {loc_part} {doi_url}"
        ref_entries.append((sort_key, apa_line))

    # Add the 3 verified technical / data standard references matching inline citations
    tech_apa = [
        (
            "nasa_larc_2025a",
            "NASA Langley Research Center [LaRC]. (2025a). NASA POWER Project Methodology and Validation Documentation (API v2.10.5). https://power.larc.nasa.gov/docs/methodology/ (Truy cập ngày 30/11/2026).",
        ),
        (
            "nasa_larc_2025b",
            "NASA Langley Research Center [LaRC]. (2025b). NASA POWER Project Data Portal: CERES SYN1deg and MERRA-2 Renewable Energy Community Dataset. https://power.larc.nasa.gov/ (Truy cập ngày 30/11/2026).",
        ),
        (
            "wcrp_bsrn_2025",
            "World Climate Research Programme [WCRP] BSRN. (2025). Baseline Surface Radiation Network (BSRN): Global Reference Radiation Observations. https://bsrn.awi.de/ (Truy cập ngày 30/11/2026).",
        ),
    ]
    ref_entries.extend(tech_apa)
    ref_entries.sort(key=lambda x: x[0])

    for _, ref_txt in ref_entries:
        pr = doc.add_paragraph()
        pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pr.paragraph_format.left_indent = Cm(1.0)
        pr.paragraph_format.first_line_indent = Cm(-1.0)
        pr.paragraph_format.line_spacing = 1.35
        pr.paragraph_format.space_after = Pt(4)
        rr = pr.add_run(ref_txt)
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(12)

    doc.add_page_break()

    # =========================================================================
    # 9. PHỤ LỤC (EXCLUDED FROM 12-18 PAGE COUNT)
    # =========================================================================
    add_h1("PHỤ LỤC")

    add_h2("Phụ lục A. Nhật ký các phép thử biên cấu hình lỗi trong benchmark_all_runs.csv")
    failed_sub = bench_df.loc[bench_df["status"] == "failed"]
    app_a_rows = []
    for _, r in failed_sub.iterrows():
        app_a_rows.append(
            [
                str(int(r["run_id"])),
                str(r["stage"]),
                str(r["model"]),
                str(r["params_json"]),
                str(r["status"]),
                str(r["error"])[:95],
            ]
        )
    add_doc_table(
        f"Bảng A1. Trích xuất {len(failed_sub)} bản ghi kiểm định biên lỗi cấu hình trong tổng số {len(bench_df)} lần chạy thực nghiệm (results/benchmark_all_runs.csv)",
        ["ID", "Giai đoạn", "Mô hình", "Tham số thử", "Trạng thái", "Thông báo ngoại lệ bắt giữ"],
        app_a_rows,
        font_pt=8.8,
    )

    add_h2("Phụ lục B. Nhật ký chi tiết sử dụng AI có trách nhiệm (Trích xuất từ ai_log/AI_usage_log.md)")
    app_b_rows = [
        ["1", "Thiết kế khung v1.0", "Gemini 4 Carbon (Medium)", "Đối chiếu đề gốc & đề xuất kiến trúc DA10", "Loại bỏ toàn bộ số mẫu giả định; kiểm tra khớp Mục 6–8 đề thi."],
        ["2", "Thẩm định phản biện độc lập", "Claude (Anthropic)", "Rà soát 23 điểm P0–P4 về rò rỉ & thống kê", "Bổ sung Smart Persistence, Skill Score, DM-HAC-HLN, Holm, Conformal."],
        ["3", "Hợp nhất Master Plan v2.0", "Gemini 4 Carbon (Medium)", "Khóa quy trình 3 pha & 6 bài test tự động", "Kiểm tra môi trường Python 3.11.9 tương thích Google Colab."],
        ["4", "Xác thực DOI & tải NASA POWER", "Gemini 4 Carbon (High)", "Viết script CrossRef API & tải 11 biến ngày", "Kiểm tra HTTP 200 cho 20 DOI, đọc header JSON & commit bc6d524."],
        ["5", "Thực nghiệm 5 seeds & SHAP", "Gemini 4 Carbon (High)", "Cài đặt 30 biến, pytest, DM-HLN, Conformal, SHAP", "Chạy pytest 5/5 PASS, rà soát CSV & sửa lỗi lọc nhãn đồ thị fig08."],
        ["6", "Báo cáo, Cards, Slide & Kiểm định", "Gemini 4 Carbon (High)", "Định dạng Word/Slide/Cards & verify_submission.py", "Đối chiếu khớp 100% số liệu CSV, đếm trang PDF qua Word COM."],
    ]
    add_doc_table(
        "Bảng B1. Nhật ký chi tiết 6 giai đoạn sử dụng công cụ AI và kiểm chứng của sinh viên",
        ["#", "Giai đoạn", "Mô hình AI thật", "Mục đích hỗ trợ", "Cách sinh viên kiểm chứng & hiệu đính"],
        app_b_rows,
        font_pt=9.0,
    )

    add_h2("Phụ lục C. Biểu đồ chẩn đoán kỹ thuật bổ sung (ACF, Phụ thuộc SHAP, Ổn định 5 Seeds & Huế)")
    add_figure(
        figs / "fig03_acf_block_selection.png",
        "Hình C1. Chẩn đoán hàm tự tương quan phần dư (ACF) đến độ trễ 30 ngày trên phần dư ngoài mẫu tập Train (a) và phần dư tập Test (b) phục vụ chọn độ dài khối L = 7 ngày.",
        width_cm=13.2,
    )
    add_figure(
        figs / "fig06_shap_dependence_physics.png",
        "Hình C2. Quan hệ phụ thuộc phi tuyến của giá trị SHAP theo TOA_SW_DWN_next (a) và ngưỡng sụt giảm mạnh khi CLOUD_AMT_t vượt 85% (b).",
        width_cm=13.2,
    )
    add_figure(
        figs / "fig07_shap_stability_and_groups.png",
        "Hình C3. (a) Độ ổn định Mean ± SD của |SHAP| qua 5 seeds giữa XGBoost và Random Forest; (b) Tỷ trọng đóng góp theo 4 cụm biến vật lý.",
        width_cm=13.2,
    )
    add_figure(
        figs / "fig08_stress_extreme_and_hue.png",
        "Hình C4. (a) So sánh RMSE giữa 95% ngày bình thường và 5% ngày mưa/mây cực đoan tại Đà Nẵng; (b) Kết quả dự báo Zero-shot tại ô lưới TP. Huế.",
        width_cm=13.2,
    )

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return {"docx_path": str(out_docx), "n_refs": len(ref_entries)}


def export_pdf_via_word_com_and_audit_pages(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    """Open .docx in Microsoft Word COM, run Fields.Update() (TOC & page numbers), save .docx and export .pdf, then count exact section pages via PyMuPDF."""
    import fitz
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc_com = word.Documents.Open(str(docx_path.resolve()))
        doc_com.Fields.Update()
        for toc in doc_com.TablesOfContents:
            toc.Update()
        doc_com.Repaginate()
        doc_com.Save()
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        # wdFormatPDF = 17
        doc_com.SaveAs(str(pdf_path.resolve()), FileFormat=17)
        doc_com.Close(False)
    finally:
        word.Quit()
        pythoncom.CoUninitialize()

    pdf_doc = fitz.open(str(pdf_path))
    total_pages = len(pdf_doc)
    page_markers: dict[str, int] = {}
    for pno in range(total_pages):
        txt = pdf_doc[pno].get_text("text")
        if "LỜI CAM ĐOAN LIÊM CHÍNH KHOA HỌC" in txt and "decl_start" not in page_markers:
            page_markers["decl_start"] = pno + 1
        if "MỤC LỤC" in txt and "toc_start" not in page_markers and pno >= 1:
            page_markers["toc_start"] = pno + 1
        if "PHẦN 1. MỞ ĐẦU" in txt and "1.1. Lý do chọn đề tài" in txt and "main_start" not in page_markers:
            page_markers["main_start"] = pno + 1
        if "TÀI LIỆU THAM KHẢO" in txt and "Breiman, L. (2001)" in txt and "ref_start" not in page_markers:
            page_markers["ref_start"] = pno + 1
        if "ref_start" in page_markers and (pno + 1) > page_markers["ref_start"] and "Phụ lục A." in txt and "app_start" not in page_markers:
            page_markers["app_start"] = pno + 1
    pdf_doc.close()

    decl_pages = page_markers["toc_start"] - page_markers["decl_start"]
    main_pages = page_markers["ref_start"] - page_markers["main_start"]
    main_plus_decl = main_pages + decl_pages
    return {
        "total_pdf_pages": total_pages,
        "markers": page_markers,
        "decl_pages": decl_pages,
        "main_intro_to_reflection_pages": main_pages,
        "main_plus_decl_pages": main_plus_decl,
    }


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    sub_dir = root.parent / "DA10_3120225083_NguyenHuuLoc"
    docx_out = sub_dir / "DA10_3120225083_NguyenHuuLoc.docx"
    pdf_out = root / "DA10_3120225083_NguyenHuuLoc.pdf"

    # Auto-calibrate figure width / paragraph spacing if needed so main_pages is strictly in [14, 15] and main_plus_decl <= 17
    configs = [
        (12.2, 2.5),
        (11.2, 1.8),
        (10.2, 1.2),
        (9.4, 0.5),
        (13.2, 3.5),
        (14.0, 4.5),
    ]
    for fw, sp in configs:
        build_docx(root, docx_out, fig_width_cm=fw, para_space_after_pt=sp)
        audit = export_pdf_via_word_com_and_audit_pages(docx_out, pdf_out)
        print(f"[Attempt fw={fw}cm, sp={sp}pt] -> {audit}")
        if 14 <= audit["main_intro_to_reflection_pages"] <= 15 and audit["main_plus_decl_pages"] <= 17:
            print("EXACT PAGE BUDGET LOCKED!")
            break


if __name__ == "__main__":
    main()
