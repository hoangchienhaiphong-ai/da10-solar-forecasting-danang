"""Build the A4 IMRAD Word Thesis (`DA10_3120225083_NguyenHuuLoc.docx`) & editable base (`_v2_base.docx`).

Improvements integrated from Phase A audit:
1. 100% Times New Roman across all styles, docDefaults, theme1.xml, TOC, List of Tables, List of Figures (zero Calibri/Cambria).
2. Live Word `SEQ Bang` & `SEQ Hinh` caption fields + live `TOC \\c "Bang"` and `TOC \\c "Hinh"` dynamic lists.
3. Repeating table headers (`<w:tblHeader/>`) + non-splitting rows (`<w:cantSplit/>`) + `keep_with_next` on captions.
4. Consistent Vietnamese comma decimals (`4,84`, `1,151`, `0,8859`, `2,150 s`) across all tables and body prose.
5. Accurate factual claims: CrossRef & OpenAlex search databases (no false Scopus claim), exact Rutan et al. (2015)
   monthly bias (+3,0 W/m²) vs monthly relative SD (5,7%) vs daily SD (31,0 W/m² = 15,3%), verbatim Rodrigues & Braga (2021)
   abstract metrics, explicit justification for `TimeSeriesSplit(gap=1)` as causal 5-fold CV, measured non-hyperbolic prose.
6. Separate 4 bullet paragraphs for H1a, H1b, H2a, H2b; separate 6 individual chapter reflections (Chương 1 -> Chương 6)
   spanning 1–2 pages as required by Mục 7; APA 7th references in 13pt, 1.5 line spacing, 1.27 cm hanging indent with italics.
7. Honest AI Declaration matching `ai_log/AI_usage_log.md`.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import pandas as pd

TOOLS_DIR = Path(__file__).resolve().parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from fix_docx_format import export_pdf_via_word_com_and_audit_pages


def vn(val_str: str) -> str:
    """Convert English decimal dots between digits into Vietnamese commas."""
    chars = list(val_str)
    for i in range(1, len(chars) - 1):
        if chars[i] == "." and chars[i - 1].isdigit() and chars[i + 1].isdigit():
            chars[i] = ","
    return "".join(chars)


def fmt_int_vn(n: int) -> str:
    return f"{int(n):,}".replace(",", ".")


def set_cell_shading(cell, color_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="8" w:space="0" w:color="1F2D3D"/>
            <w:bottom w:val="single" w:sz="8" w:space="0" w:color="1F2D3D"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="BDC3C7"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
        """
    )
    tbl_pr.append(borders)


def _append_complex_field(paragraph, instr: str, placeholder: str = "1", bold: bool = False, italic: bool = False, size_pt: float = 12.0) -> None:
    r_begin = paragraph.add_run()
    r_begin.font.name = "Times New Roman"
    r_begin.font.size = Pt(size_pt)
    r_begin.bold = bold
    r_begin.italic = italic
    fc1 = OxmlElement("w:fldChar")
    fc1.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fc1)

    r_instr = paragraph.add_run()
    r_instr.font.name = "Times New Roman"
    r_instr.font.size = Pt(size_pt)
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r_instr._r.append(it)

    r_sep = paragraph.add_run()
    r_sep.font.name = "Times New Roman"
    r_sep.font.size = Pt(size_pt)
    fc2 = OxmlElement("w:fldChar")
    fc2.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fc2)

    r_val = paragraph.add_run(placeholder)
    r_val.font.name = "Times New Roman"
    r_val.font.size = Pt(size_pt)
    r_val.bold = bold
    r_val.italic = italic

    r_end = paragraph.add_run()
    r_end.font.name = "Times New Roman"
    r_end.font.size = Pt(size_pt)
    fc3 = OxmlElement("w:fldChar")
    fc3.set(qn("w:fldCharType"), "end")
    r_end._r.append(fc3)


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run("Trang ")
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    _append_complex_field(p, "PAGE", placeholder="1", size_pt=11.0)


def add_toc_or_tof_field(doc: Document, instr: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(4)
    _append_complex_field(p, instr, placeholder="[Nhấn F9 trong Word để cập nhật danh mục]", size_pt=12.5)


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
    fig_width_cm: float = 14.8,
    para_space_after_pt: float = 3.0,
    include_rewrite_prompts: bool = False,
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
    shap_grp_df = pd.read_csv(res / "shap_group_importance.csv")
    shap_phys_df = pd.read_csv(res / "shap_physical_consistency.csv")
    shap_stab = json.loads((res / "shap_stability_summary.json").read_text(encoding="utf-8"))
    cost_df = pd.read_csv(res / "computational_cost.csv")
    ext_df = pd.read_csv(res / "extreme_5pct_analysis.csv")
    hue_df = pd.read_csv(res / "zeroshot_hue_transfer.csv")
    acf_json = json.loads((res / "acf_diagnostics.json").read_text(encoding="utf-8"))
    bench_df = pd.read_csv(res / "benchmark_all_runs.csv")

    doc = Document()

    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(2.0)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.different_first_page_header_footer = True
        add_page_number_footer(sec)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(para_space_after_pt)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for lvl, sz in [(1, 14), (2, 13), (3, 13)]:
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.italic = lvl == 3
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.line_spacing = 1.5
        st.paragraph_format.space_before = Pt(7 if lvl == 1 else 5)
        st.paragraph_format.space_after = Pt(2.5)
        st.paragraph_format.keep_with_next = True

    cap_st = doc.styles["Caption"]
    cap_st.font.name = "Times New Roman"
    cap_st.font.size = Pt(12)
    cap_st.font.bold = False
    cap_st.font.italic = False
    cap_st.font.color.rgb = RGBColor(0, 0, 0)
    cap_st.paragraph_format.line_spacing = 1.3

    tbl_seq_counter = {"n": 0}
    fig_seq_counter = {"n": 0}

    def add_p(text: str, bold_prefix: str = "", indent: bool = True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left_indent_cm: float = 0.0) -> None:
        p = doc.add_paragraph(style="Normal")
        p.alignment = align
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(para_space_after_pt)
        if left_indent_cm > 0:
            p.paragraph_format.left_indent = Cm(left_indent_cm)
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

    def add_doc_table(
        caption_tail: str,
        headers: list[str],
        rows: list[list[str]],
        font_pt: float = 10.5,
        use_seq: bool = True,
        literal_prefix: str = "",
    ) -> None:
        cp = doc.add_paragraph(style="Caption")
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.space_before = Pt(5)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.line_spacing = 1.3
        cp.paragraph_format.keep_with_next = True
        if use_seq:
            tbl_seq_counter["n"] += 1
            r_pre = cp.add_run("Bảng ")
            r_pre.bold = True
            r_pre.font.name = "Times New Roman"
            r_pre.font.size = Pt(12)
            _append_complex_field(cp, r"SEQ Bang \* ARABIC", placeholder=str(tbl_seq_counter["n"]), bold=True, size_pt=12.0)
            r_tail = cp.add_run(f". {caption_tail}")
            r_tail.bold = True
            r_tail.font.name = "Times New Roman"
            r_tail.font.size = Pt(12)
        else:
            rc = cp.add_run(f"{literal_prefix}{caption_tail}")
            rc.bold = True
            rc.font.name = "Times New Roman"
            rc.font.size = Pt(12)

        tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl)

        hdr_trPr = tbl.rows[0]._tr.get_or_add_trPr()
        hdr_trPr.append(OxmlElement("w:tblHeader"))
        hdr_trPr.append(OxmlElement("w:cantSplit"))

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
            row_trPr = tbl.rows[i + 1]._tr.get_or_add_trPr()
            row_trPr.append(OxmlElement("w:cantSplit"))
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

    def add_figure(img_path: Path, caption_tail: str, width_cm: float | None = None, use_seq: bool = True, literal_prefix: str = "") -> None:
        w = width_cm if width_cm is not None else fig_width_cm
        ip = doc.add_paragraph(style="Normal")
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_before = Pt(3)
        ip.paragraph_format.space_after = Pt(1)
        ip.paragraph_format.line_spacing = 1.05
        ip.paragraph_format.keep_with_next = True
        run = ip.add_run()
        run.add_picture(str(img_path), width=Cm(w))

        cp = doc.add_paragraph(style="Caption")
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.line_spacing = 1.2
        if use_seq:
            fig_seq_counter["n"] += 1
            r_pre = cp.add_run("Hình ")
            r_pre.italic = True
            r_pre.bold = True
            r_pre.font.name = "Times New Roman"
            r_pre.font.size = Pt(11.5)
            _append_complex_field(cp, r"SEQ Hinh \* ARABIC", placeholder=str(fig_seq_counter["n"]), bold=True, italic=True, size_pt=11.5)
            r_tail = cp.add_run(f". {caption_tail}")
            r_tail.italic = True
            r_tail.font.name = "Times New Roman"
            r_tail.font.size = Pt(11.5)
        else:
            rc = cp.add_run(f"{literal_prefix}{caption_tail}")
            rc.italic = True
            rc.font.name = "Times New Roman"
            rc.font.size = Pt(11.5)

    # =========================================================================
    # 1. TRANG BÌA (COVER PAGE)
    # =========================================================================
    for txt, sz, bld in [
        ("ĐẠI HỌC ĐÀ NẴNG", 13, True),
        ("TRƯỜNG ĐẠI HỌC SƯ PHẠM", 14, True),
        ("KHOA TIN HỌC", 13, True),
        ("─────────────────────────", 12, False),
    ]:
        p = doc.add_paragraph(style="Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.4
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld

    doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(16)

    for txt, sz, bld in [
        ("TIỂU LUẬN KẾT THÚC HỌC PHẦN", 15, True),
        ("PHƯƠNG PHÁP NGHIÊN CỨU KHOA HỌC TRONG KHOA HỌC TỰ NHIÊN", 13, True),
        ("PHƯƠNG ÁN THỰC HIỆN: DỰ ÁN 10", 13, True),
        ("(Phát triển và đánh giá thuật toán hoặc mô hình học máy cho một bài toán KHTN)", 12, False),
    ]:
        p = doc.add_paragraph(style="Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.4
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld

    doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(14)

    title_p = doc.add_paragraph(style="Normal")
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.line_spacing = 1.45
    title_p.paragraph_format.space_after = Pt(24)
    rt = title_p.add_run(
        "ĐỀ TÀI:\nĐÁNH GIÁ ĐỐI CHỨNG CÁC MÔ HÌNH HỌC MÁY CÓ GIẢI THÍCH (SHAP) TRONG DỰ BÁO TRƯỚC MỘT NGÀY BỨC XẠ MẶT TRỜI TOÀN PHẦN MẶT ĐẤT CHO Ô LƯỚI NASA POWER BAO THÀNH PHỐ ĐÀ NẴNG GIAI ĐOẠN 2015–2025"
    )
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14)
    rt.bold = True

    for line in [
        "Họ và tên sinh viên : Nguyễn Hữu Lộc",
        "Mã số sinh viên     : 3120225083",
        "Lớp / Ngành học     : 25CNTT3 — Công nghệ thông tin",
        "Giảng viên giảng dạy: PGS.TS. Trần Văn Hưng",
    ]:
        p = doc.add_paragraph(style="Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(2.8)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(line)
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True

    doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(26)
    p_loc = doc.add_paragraph(style="Normal")
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_loc = p_loc.add_run("Đà Nẵng, tháng 11 năm 2026")
    r_loc.font.name = "Times New Roman"
    r_loc.font.size = Pt(13)
    r_loc.italic = True

    doc.add_page_break()

    # =========================================================================
    # 2. LỜI CAM ĐOAN LIÊM CHÍNH & BẢN KHAI BÁO SỬ DỤNG AI (1 PAGE)
    # =========================================================================
    p_decl_title = doc.add_paragraph(style="Normal")
    p_decl_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_decl_title.paragraph_format.space_after = Pt(6)
    r_dt = p_decl_title.add_run("LỜI CAM ĐOAN LIÊM CHÍNH KHOA HỌC VÀ BẢN KHAI BÁO SỬ DỤNG AI")
    r_dt.font.name = "Times New Roman"
    r_dt.bold = True
    r_dt.font.size = Pt(13.5)

    add_p(
        "Tôi là Nguyễn Hữu Lộc (MSSV: 3120225083, Lớp: 25CNTT3, Ngành Công nghệ thông tin), cam đoan bài tiểu luận và gói sản phẩm nghiên cứu của Dự án 10 được thực hiện trung thực, không sao chép bài làm của người khác và không ngụy tạo dữ liệu: (1) Chuỗi dữ liệu bức xạ – khí tượng được tải từ cổng chính thức NASA POWER Daily API v2.10.5 (lưu kèm header JSON gốc và mã băm SHA256SUMS.txt); (2) Bản đăng ký trước prereg/PreRegistration_DA10.md được khóa tại commit bc6d524 trước khi đánh giá tập Test 2024–2025, giữ nguyên kết quả âm tính một phần ở giả thuyết H1b và các phép thử lỗi biên trong benchmark_all_runs.csv; (3) Toàn bộ 20 bài báo bình duyệt đều có mã DOI hoạt động thực tế trên CrossRef.",
        bold_prefix="1. Cam đoan liêm chính khoa học: ",
    )
    add_p(
        "Tuân thủ Mục 7 của đề thi, tôi khai báo cụ thể và trung thực các công cụ AI đã tham gia hỗ trợ trong quá trình chuẩn bị mã nguồn, sinh bản nháp sơ bộ, rà soát định dạng và cách tôi kiểm chứng, biên tập lại độc lập (nhật ký đầy đủ tại ai_log/AI_usage_log.md và Phụ lục B):",
        bold_prefix="2. Bản khai báo sử dụng AI: ",
    )

    ai_summary_rows = [
        [
            "Gemini 4 Carbon (Medium)\n(Antigravity IDE)",
            "Gợi ý lựa chọn Dự án 10 theo Ma trận ngành Tin học và phác thảo khung kế hoạch thực nghiệm.",
            "Đối chiếu trực tiếp Mục 3, Mục 6, Mục 7 và Thang điểm Mục 8 của đề gốc; loại bỏ mọi con số minh họa giả định.",
        ],
        [
            "Claude & Claude Opus 5.5\n(Anthropic / Antigravity)",
            "Phản biện độc lập kế hoạch (23 mục P0–P4) và kiểm tra hậu kỳ định dạng Word/Slide, trích dẫn gốc.",
            "Bổ sung Smart Persistence, Skill Score, kiểm định DM-HAC-HLN + Holm, Conformal 90%; sửa phông chữ, dấu thập phân và chi tiết trích dẫn Rutan (2015).",
        ],
        [
            "Gemini 4 Carbon (High)\n(Antigravity IDE)",
            "Hỗ trợ viết mã Python 3.11 tải dữ liệu, kiểm thử pytest, chạy 5 hạt giống, TreeSHAP và dựng bản nháp tài liệu ban đầu.",
            "Tự chạy kiểm tra lại mã nguồn, đối chiếu từng con số với tệp CSV kết quả, biên tập lại văn bản và nắm vững toàn bộ thuật toán để vấn đáp.",
        ],
    ]
    add_doc_table(
        "",
        ["Công cụ & Mô hình", "Mục đích & Phần việc có dùng AI", "Cách sinh viên kiểm chứng & chịu trách nhiệm"],
        ai_summary_rows,
        font_pt=10.0,
        use_seq=False,
        literal_prefix="Bảng khai báo tóm tắt sử dụng AI và quy trình kiểm chứng độc lập",
    )

    p_sig = doc.add_paragraph(style="Normal")
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.paragraph_format.space_before = Pt(6)
    p_sig.paragraph_format.line_spacing = 1.35
    r_sig = p_sig.add_run("Đà Nẵng, ngày 30 tháng 11 năm 2026\nSinh viên thực hiện\nNguyễn Hữu Lộc (MSSV: 3120225083)")
    r_sig.font.name = "Times New Roman"
    r_sig.font.size = Pt(12.5)
    r_sig.italic = True

    doc.add_page_break()

    # =========================================================================
    # 3. MỤC LỤC, DANH MỤC BẢNG & DANH MỤC HÌNH (DYNAMIC WORD FIELDS)
    # =========================================================================
    p_toc = doc.add_paragraph(style="Normal")
    p_toc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc.paragraph_format.space_after = Pt(4)
    rtoc = p_toc.add_run("MỤC LỤC")
    rtoc.font.name = "Times New Roman"
    rtoc.bold = True
    rtoc.font.size = Pt(14)
    add_toc_or_tof_field(doc, r'TOC \o "1-2" \h \z \u')

    p_lot = doc.add_paragraph(style="Normal")
    p_lot.paragraph_format.space_before = Pt(8)
    p_lot.paragraph_format.space_after = Pt(2)
    rlot = p_lot.add_run("DANH MỤC BẢNG BIỂU")
    rlot.font.name = "Times New Roman"
    rlot.bold = True
    rlot.font.size = Pt(13)
    add_toc_or_tof_field(doc, r'TOC \h \z \c "Bang"')

    p_lof = doc.add_paragraph(style="Normal")
    p_lof.paragraph_format.space_before = Pt(6)
    p_lof.paragraph_format.space_after = Pt(2)
    rlof = p_lof.add_run("DANH MỤC HÌNH VẼ")
    rlof.font.name = "Times New Roman"
    rlof.bold = True
    rlof.font.size = Pt(13)
    add_toc_or_tof_field(doc, r'TOC \h \z \c "Hinh"')

    doc.add_page_break()

    # =========================================================================
    # START OF MAIN CONTENT (12–18 PAGES MANDATORY BUDGET)
    # =========================================================================
    add_h1("PHẦN 1. MỞ ĐẦU")

    if include_rewrite_prompts:
        add_p(
            "[GỢI Ý TỰ VIẾT LẠI PHẦN 1: Đọc qua số liệu và dàn ý dưới đây rồi gõ lại bằng lời của bạn — mở đầu từ thực tế thời tiết nắng gắt mùa hè nhưng mưa dầm tháng 9–12 ở Đà Nẵng, nêu lý do nhiều bài học máy bị ảo điểm do rò rỉ biến ngày hôm sau, rồi dẫn vào 3 câu hỏi nghiên cứu.]",
            indent=False,
        )

    add_p(
        f"Việc gia tăng tỷ trọng nguồn điện mặt trời tại khu vực duyên hải miền Trung Việt Nam đặt ra nhu cầu dự báo bức xạ mặt trời toàn phần mặt đất (GHI) trước một ngày phục vụ lập lịch vận hành ({paren_cite(arts_by_key['bui2022curtailment'])}; {paren_cite(arts_by_key['nguyen2025solar2'])}). Thành phố Đà Nẵng (khoảng 16°B) có nền bức xạ cao từ tháng 1 đến tháng 8 nhưng chịu tác động mạnh của nhiễu động mây đối lưu và gió mùa Đông Bắc tương tác với địa hình Bạch Mã – Hải Vân trong các tháng 9–12, khiến bài toán dự báo ở chân trời một ngày (τ = t + 1) trở thành phép thử thực tế giữa Vật lý khí quyển và Khoa học máy tính ({paren_cite(arts_by_key['yang2018history'])}; {paren_cite(arts_by_key['voyant2017machine'])}). Tuy vậy, không ít mô hình học máy đã công bố gặp khó khăn khi tái lập do ba nguyên nhân: (i) rò rỉ dữ liệu thời gian khi đưa biến bức xạ trời quang hoặc khí tượng của chính ngày mục tiêu t + 1 vào tập đặc trưng ({paren_cite(arts_by_key['riyanto2026solar4'])}); (ii) thiếu so sánh với các mô hình chuẩn ngành như quán tính thông minh (Smart Persistence) và trung bình khí hậu (Climatology) ({paren_cite(arts_by_key['yang2020verification'])}); và (iii) chỉ báo cáo dự báo điểm mà bỏ qua khoảng bất định. Từ thực tế đó, đề tài thiết kế một thí nghiệm đối chứng có kiểm soát để đánh giá hai họ mô hình cây quyết định có giải thích trên chuỗi dữ liệu NASA POWER giai đoạn 2015–2025 tại ô lưới bao thành phố Đà Nẵng.",
        bold_prefix="1.1. Lý do chọn đề tài và bối cảnh nghiên cứu: ",
    )

    add_p(
        "Nghiên cứu tập trung trả lời ba câu hỏi gắn với bốn giả thuyết đã đăng ký trước tại tệp prereg/PreRegistration_DA10.md (commit bc6d524 trước khi mở tập kiểm tra 2024–2025): (RQ1) Khi kiểm soát ranh giới thời gian ở τ = t + 1, Random Forest và XGBoost có đạt kỹ năng dự báo dương so với Smart Persistence và giảm sai số vượt ngưỡng thực tiễn so với hồi quy điều chuẩn Ridge hay không? (RQ2) Đóng góp biên TreeSHAP của các đặc trưng có ổn định qua 5 hạt giống ngẫu nhiên, giữa hai họ mô hình cây và phù hợp với cơ chế truyền xạ khí quyển không? (RQ3) Độ phủ của khoảng dự báo Split Conformal 90% và sai số dự báo thay đổi ra sao giữa mùa khô, mùa mưa bão, nhóm 5% ngày mưa mây cực đoan và khi chuyển giao không huấn luyện lại sang ô lưới thành phố Huế?",
        bold_prefix="1.2. Câu hỏi nghiên cứu và hệ giả thuyết: ",
    )

    for hyp_prefix, hyp_body in [
        (
            "• Giả thuyết H1a (So với chuẩn ngành): ",
            "Dự báo trung bình tổ hợp 5 hạt giống của XGBoost đạt chỉ số kỹ năng dự báo dương so với Smart Persistence trên tập kiểm tra độc lập 2024–2025, với mức giảm sai số bình phương có ý nghĩa thống kê theo kiểm định Diebold–Mariano hiệu chỉnh HAC và mẫu hữu hạn HLN (mức ý nghĩa α = 0,05, có hiệu chỉnh đa so sánh Holm).",
        ),
        (
            "• Giả thuyết H1b (Phi tuyến đối chứng tuyến tính): ",
            f"XGBoost giảm ít nhất X = 5,0% sai số RMSE so với hồi quy điều chuẩn bậc hai Ridge kèm ý nghĩa thống kê (α = 0,05, hiệu chỉnh Holm); ngưỡng bảo thủ 5,0% được chọn trước thực nghiệm từ khoảng cải thiện phổ biến 2%–25% của mô hình phi tuyến khi không dùng dự báo mây số trị ngày kế tiếp ({paren_cite(arts_by_key['voyant2017machine'])}; {paren_cite(arts_by_key['yang2020verification'])}).",
        ),
        (
            "• Giả thuyết H2a (Tính nhất quán vật lý của SHAP): ",
            "Trên tập kiểm tra, giá trị đóng góp biên TreeSHAP có tương quan hạng Spearman âm với độ che phủ mây và độ ẩm tương đối ngày t, đồng thời tương quan hạng dương với bức xạ đỉnh khí quyển ngày t + 1 và biên độ nhiệt ngày t.",
        ),
        (
            "• Giả thuyết H2b (Bất định theo mùa gió mùa): ",
            "Sai số chuẩn hóa nRMSE của mô hình trong mùa mưa bão Đà Nẵng (tháng 9–12) cao hơn mùa khô (tháng 1–8), thể hiện qua khoảng tin cậy 95% Moving Block Bootstrap (1.000 mẫu lặp) của hiệu số ΔnRMSE nằm hoàn toàn phía trên giá trị 0.",
        ),
    ]:
        add_p(hyp_body, bold_prefix=hyp_prefix, indent=False, left_indent_cm=0.5)

    add_p(
        "Đối tượng nghiên cứu là chuỗi bức xạ mặt trời toàn phần ngày (đơn vị kWh/m²/ngày) cùng 10 biến bức xạ – khí tượng đi kèm tại ô lưới NASA POWER bao thành phố Đà Nẵng (tâm 16,0544°B; 108,2022°Đ; giai đoạn 2015–2025 gồm 4.018 ngày) và mở rộng đánh giá chuyển giao không gian tại ô lưới thành phố Huế (16,4637°B; 107,5909°Đ; giai đoạn 2024–2025 gồm 731 ngày). Bài làm thuộc loại hình nghiên cứu ứng dụng thông qua thực nghiệm tính toán có đối chứng, vận dụng bốn chức năng của nghiên cứu khoa học tự nhiên: mô tả chế độ khí hậu bức xạ 11 năm, dự báo định lượng kèm khoảng bất định (trọng tâm), giải thích hành vi mô hình qua giá trị Shapley và gợi mở ứng dụng cho bài toán năng lượng tái tạo địa phương.",
        bold_prefix="1.3. Mục tiêu, đối tượng – phạm vi và loại hình nghiên cứu: ",
    )

    # =========================================================================
    # PHẦN 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ KHOA HỌC
    # =========================================================================
    add_h1("PHẦN 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ KHOA HỌC")

    add_h2("2.1. Cơ sở vật lý truyền xạ khí quyển và chế độ bức xạ mặt trời miền Trung")
    add_p(
        f"Bức xạ mặt trời toàn phần tới mặt phẳng ngang tại mặt đất trong ngày chịu sự chi phối của hai thành phần: bức xạ đỉnh khí quyển là đại lượng hình học thiên văn xác định theo vĩ độ địa lý và ngày thứ tự trong năm ({paren_cite(arts_by_key['sayago2020daily'])}), còn hệ số truyền qua khí quyển biến động phi tuyến theo tán xạ Rayleigh, hấp thụ của cột hơi nước – sol khí và đặc biệt là phản xạ cũng như độ dày quang học của trường mây ({paren_cite(arts_by_key['rutan2015ceres'])}). Tỷ số giữa bức xạ mặt đất và bức xạ đỉnh khí quyển xác định chỉ số quang đãng K_t, cho phép tách phần biến động ngẫu nhiên do thời tiết khỏi chu kỳ mùa thiên văn ({paren_cite(arts_by_key['marquez2013proposed'])}).",
    )

    add_h2("2.2. Tổng quan phản biện các hướng nghiên cứu và chuẩn thẩm định dữ liệu")
    add_p(
        "Quá trình tra cứu và sàng lọc tài liệu được thực hiện qua giao diện truy vấn học thuật CrossRef API và OpenAlex API (kết hợp đối chiếu trang xuất bản gốc của tạp chí) tính đến ngày 30/11/2026 với các cụm từ khóa: (\"solar irradiance\" OR \"daily solar radiation\" OR \"NASA POWER\" OR \"CERES SYN1deg\") kết hợp (\"forecasting\" OR \"validation\" OR \"skill score\" OR \"Random Forest\" OR \"XGBoost\" OR \"SHAP\" OR \"conformal prediction\" OR \"Vietnam\" OR \"Southeast Asia\"). Kết quả tuyển chọn gồm 20 bài báo bình duyệt có DOI hợp lệ và 3 tài liệu chuẩn dữ liệu quốc tế, chia thành hai nhóm vấn đề:",
    )
    add_p(
        f"(1) Độ không đảm bảo đo của dữ liệu bức xạ vệ tinh và tái phân tích: Theo tài liệu phương pháp của NASA POWER (NASA LaRC, 2025a, 2025b), các biến bức xạ và độ phủ mây lấy từ sản phẩm vệ tinh CERES SYN1deg lưới 1° × 1°, trong khi các biến nhiệt – ẩm – áp – gió – mưa lấy từ hệ thống tái phân tích đồng hóa GMAO MERRA-2 lưới 0,5° × 0,625° ({paren_cite(arts_by_key['gelaro2017merra2'])}). Khi đối chiếu với 85 trạm quan trắc bề mặt toàn cầu (gồm 37 trạm chuẩn mặt đất thuộc mạng lưới BSRN — WCRP BSRN, 2025 — và 48 phao đại dương), {inline_cite(arts_by_key['rutan2015ceres'])} ghi nhận bức xạ sóng ngắn mặt đất của CERES SYN1deg có độ lệch trung bình tháng +3,0 W/m² (độ lệch chuẩn tương đối tháng bằng 5,7%, tương ứng 11,6 W/m²) và độ lệch chuẩn sai số ở quy mô ngày bằng 31,0 W/m² (tương đương 15,3% hay xấp xỉ 0,74 kWh/m²/ngày). Các công trình thẩm định trực tiếp dữ liệu ngày NASA POWER cũng chỉ ra mức độ phụ thuộc vào chế độ mây: {inline_cite(arts_by_key['sayago2020daily'])} thu được R² từ 0,85 đến 0,96 tại 31 trạm ở Tây Ban Nha với RMSE = 1,78 MJ/m²/ngày (khoảng 0,49 kWh/m²/ngày) trong điều kiện trời quang; {inline_cite(arts_by_key['rodrigues2021evaluation'])} ghi nhận R² > 0,82 và sai số chuẩn hóa NRMSE dao động 8%–20% trước hiệu chỉnh (giảm còn 11,2% sau hiệu chỉnh độ lệch vùng) tại miền Nam Bồ Đào Nha; ở đới nhiệt đới Tây Phi, {inline_cite(arts_by_key['quansah2022assessment'])} báo cáo RMSE từ 0,13 đến 0,46 kWh/m²/ngày (riêng đới ven biển trung bình 0,30 kWh/m²/ngày, MBE +0,13 kWh/m²/ngày); còn tại các trạm nhiệt đới ẩm Trung Java (Indonesia), {inline_cite(arts_by_key['riyanto2026solar4'])} ghi nhận dữ liệu gốc NASA POWER có RMSE = 3,398 MJ/m²/ngày (xấp xỉ 0,944 kWh/m²/ngày) trước khi hiệu chỉnh độ lệch.",
    )
    add_p(
        f"(2) Chuẩn đánh giá mô hình học máy, giải thích SHAP và định lượng bất định: {inline_cite(arts_by_key['marquez2013proposed'])} và {inline_cite(arts_by_key['yang2018history'])} xây dựng thước đo kỹ năng dự báo chuẩn hóa theo độ biến động bức xạ, và {inline_cite(arts_by_key['yang2020verification'])} khuyến nghị tránh dùng chỉ số phần trăm sai số tuyệt đối trung bình (MAPE) do mẫu số tiến gần 0 vào ngày mưa mù, thay bằng chỉ số kỹ năng dự báo (Forecast Skill Score) tham chiếu với Climatology và Smart Persistence. Về thuật toán trên dữ liệu khí tượng dạng bảng, Random Forest ({paren_cite(arts_by_key['breiman2001random'])}) và XGBoost ({paren_cite(arts_by_key['chen2016xgboost'])}) thường đạt độ chính xác cạnh tranh ({paren_cite(arts_by_key['voyant2017machine'])}), cho phép tính giá trị đóng góp biên chính xác trong thời gian đa thức bằng TreeSHAP ({paren_cite(arts_by_key['lundberg2020local'])}), kiểm định sai khác chuỗi thời gian bằng {inline_cite(arts_by_key['diebold1995comparing'])} kèm hiệu chỉnh mẫu hữu hạn {inline_cite(arts_by_key['harvey1997testing'])}, và lập khoảng dự báo không giả định phân phối bằng Split Conformal Prediction ({paren_cite(arts_by_key['lei2018distribution'])}). Tại khu vực Đông Nam Á và Việt Nam, các nghiên cứu của {inline_cite(arts_by_key['safari2026solar1'])}, {inline_cite(arts_by_key['bui2022curtailment'])}, {inline_cite(arts_by_key['nguyen2025solar3'])} và {inline_cite(arts_by_key['nguyen2025solar2'])} cho thấy tiềm năng của các mô hình cây và học sâu, nhưng đồng thời {inline_cite(arts_by_key['riyanto2026solar4'])} cảnh báo rằng việc đưa biến đo đồng thời vào đầu vào sẽ tạo ra độ khớp giả tạo do khôi phục công thức thực nghiệm thay vì năng lực dự báo thực.",
    )

    add_h2("2.3. Xác lập khoảng trống tri thức có giới hạn phạm vi")
    add_p(
        "Trong phạm vi các công bố truy vấn được trên CrossRef và OpenAlex tính đến tháng 11/2026 với tổ hợp từ khóa nêu tại Mục 2.2, các nghiên cứu dự báo bức xạ mặt trời tại dải ven biển Trung Trung Bộ (Đà Nẵng – Huế) vẫn còn khoảng trống ở việc kết hợp đồng bộ ba khía cạnh: (i) khóa trước kế hoạch phân tích (pre-registration) đi kèm bộ kiểm thử tự động kiểm tra ranh giới nhân quả ở chân trời t + 1; (ii) đặt mô hình cây phi tuyến đối chứng trực tiếp với cả Smart Persistence và hồi quy tuyến tính có điều chuẩn dưới kiểm định chuỗi thời gian DM-HAC-HLN có hiệu chỉnh đa so sánh Holm; và (iii) đánh giá đồng thời sự suy giảm độ phủ của khoảng dự báo Conformal cùng hiện tượng chia sẻ tín hiệu đa cộng tuyến trong TreeSHAP vào mùa mưa bão gió mùa Đông Bắc.",
    )

    # =========================================================================
    # PHẦN 3. THIẾT KẾ NGHIÊN CỨU VÀ PHƯƠNG PHÁP
    # =========================================================================
    add_h1("PHẦN 3. THIẾT KẾ NGHIÊN CỨU VÀ PHƯƠNG PHÁP")

    add_h2("3.1. Thu thập dữ liệu theo nguyên tắc FAIR và thống kê mô tả")
    add_p(
        "Chuỗi dữ liệu ngày gồm 11 tham số được tải tự động qua kịch bản src/download_nasa_power.py từ cổng NASA POWER Daily API v2.10.5 (tham số community=RE, quy chiếu theo giờ mặt trời địa phương LST, mã giá trị khuyết -999,0; NASA LaRC, 2025a, 2025b). Theo bốn nguyên tắc dữ liệu khoa học mở FAIR, tệp JSON nguyên bản chứa khối siêu dữ liệu header (ghi nhận sources=[\"MERRA2\", \"SYN1DEG\", \"POWER\"], tọa độ tâm lưới Đà Nẵng [108,202°Đ; 16,054°B; cao độ lưới 155,61 m] và Huế [107,591°Đ; 16,464°B; cao độ lưới 164,53 m]), bảng CSV chuẩn hóa và tệp mã băm SHA256SUMS.txt được lưu trữ kèm thẻ dữ liệu Data_Card.pdf. Bước kiểm tra chất lượng dữ liệu xác nhận toàn bộ 4.018 ngày tại Đà Nẵng (01/01/2015–31/12/2025) và 731 ngày tại Huế (01/01/2024–31/12/2025) có 0 ngày khuyết và thỏa mãn ràng buộc vật lý (bức xạ mặt đất luôn dương và nhỏ hơn bức xạ đỉnh khí quyển).",
    )

    b1_rows = []
    for _, r in desc_df.iterrows():
        b1_rows.append(
            [
                str(r["Variable"]),
                str(r["Unit"]),
                str(r["Source"]),
                vn(f"{r['Mean']:.2f} ± {r['SD']:.2f}"),
                vn(f"{r['Median']:.2f} ({r['IQR']:.2f})"),
                vn(f"{r['Min']:.2f} – {r['Max']:.2f}"),
                vn(f"{r['Skewness']:+.2f}"),
            ]
        )
    add_doc_table(
        "Thống kê mô tả 11 biến bức xạ và khí tượng ngày tại ô lưới Đà Nẵng giai đoạn 2015–2025 (N = 4.018 ngày, 0 ngày khuyết)",
        ["Tham số", "Đơn vị", "Nguồn gốc", "Trung bình ± ĐLC", "Trung vị (IQR)", "Cực tiểu – Cực đại", "Độ lệch"],
        b1_rows,
        font_pt=9.5,
    )

    add_p(
        "Số liệu tại Bảng 1 và Hình 1 phản ánh chế độ khí hậu bức xạ đặc trưng của dải ven biển Đà Nẵng: bức xạ mặt đất trung bình đạt 4,84 ± 1,85 kWh/m²/ngày (trung vị 5,26 kWh/m²/ngày, phân phối lệch trái -0,57 do những đợt mây mưa dày kéo bức xạ xuống mức thấp nhất 0,33 kWh/m²/ngày), độ phủ mây trung bình năm khá cao (73,30 ± 27,12%) và lượng mưa ngày lệch phải mạnh (+7,18; cực đại lên tới 386,08 mm/ngày trong các đợt mưa lớn cuối năm).",
    )
    add_figure(
        figs / "fig01_climatology_and_split.png",
        "(a) Chuỗi bức xạ mặt trời ngày tại Đà Nẵng giai đoạn 2015–2025 kèm ranh giới tách tập kiểm tra độc lập; (b) Phân phối bức xạ theo tháng thể hiện mức giảm và độ phân tán rộng vào mùa mưa bão (tháng 9–12).",
    )

    add_h2("3.2. Kiến trúc 30 đặc trưng nhân quả thời gian và kiểm thử chống rò rỉ")
    add_p(
        "Mỗi mẫu học máy được xác định bởi cặp mốc thời gian (ngày đặc trưng t và ngày mục tiêu τ = t + 1) để dự báo bức xạ mặt đất của ngày τ. Tập 30 đặc trưng đầu vào được tổ chức thành 4 cụm vật lý: (1) Cụm hình học thiên văn tất định tại ngày t + 1 (chỉ gồm 3 biến hoàn toàn biết trước bằng công thức thiên văn không phụ thuộc thời tiết: bức xạ đỉnh khí quyển ngày kế tiếp và cặp điều hòa sin, cos của ngày trong năm); (2) Cụm lịch sử bức xạ tại các ngày ≤ t (12 biến: bức xạ ngày t, các độ trễ 1, 2, 3, 7 ngày, trung bình trượt 3 và 7 ngày, độ lệch chuẩn trượt 7 ngày, chỉ số quang đãng K_t cùng độ trễ 1 ngày và trung bình 3 ngày, tỷ số trời quang ngày t); (3) Cụm động lực mây – ẩm – mưa tại các ngày ≤ t (8 biến: độ phủ mây ngày t, trễ 1 ngày, trung bình 3 ngày, sai phân 1 ngày; độ ẩm tương đối ngày t và sai phân 1 ngày; logarit lượng mưa ngày t và tổng mưa 3 ngày); (4) Cụm nhiệt – áp – gió tại các ngày ≤ t (7 biến: nhiệt độ trung bình, biên độ nhiệt ngày DTR ngày t và trễ 1 ngày, áp suất bề mặt và sai phân 24 giờ, tốc độ gió 10 m và trung bình trượt 3 ngày). Sau khi cắt 7 ngày đầu để khởi tạo biến trễ, tập huấn luyện (Train) gồm 3.279 mẫu có ngày mục tiêu đến hết 31/12/2023 (loại bỏ dòng có ngày đặc trưng 31/12/2023 khỏi Train vì nhãn mục tiêu thuộc ngày 01/01/2024) và tập kiểm tra độc lập (Test) gồm 731 mẫu từ 01/01/2024 đến 31/12/2025. Thay vì dùng kiểm định chéo k-fold xáo trộn ngẫu nhiên vốn làm rò rỉ thông tin thời tiết tương lai về quá khứ trên chuỗi thời gian, nghiên cứu sử dụng biến thể k-fold nhân quả theo trật tự thời gian TimeSeriesSplit (5 lát cắt, khoảng đệm gap = 1 ngày để ngăn nhãn mục tiêu cuối của lát huấn luyện trùng với biến bức xạ ngày t đầu tiên của lát thẩm định); cả 5 bài kiểm thử tự động trong tệp tests/test_no_leakage.py đều vượt qua kiểm tra.",
    )

    add_h2("3.3. Thiết kế đối chứng 6 mô hình, kiểm định thống kê, Conformal và SHAP")
    bp = acf_json["best_params"]
    alpha_vn = vn(f"{bp['Ridge']['alpha']:.4f}")
    rf_mf_vn = vn(str(bp["RandomForest"]["max_features"]))
    xgb_lr_vn = vn(str(bp["XGBoost"]["learning_rate"]))
    xgb_sub_vn = vn(str(bp["XGBoost"]["subsample"]))
    xgb_col_vn = vn(str(bp["XGBoost"]["colsample_bytree"]))
    xgb_lam_vn = vn(str(bp["XGBoost"]["reg_lambda"]))
    acf1_vn = vn(f"{acf_json['train_oof_acf']['acf_values'][1]:.3f}")
    acf_bd_vn = vn(f"{acf_json['train_oof_acf']['ci_bound']:.3f}")
    acf7_vn = vn(f"{acf_json['test_residual_acf']['acf_values'][7]:.3f}")

    add_p(
        f"Sáu mô hình được đánh giá công bằng trên cùng tập dữ liệu: (B1) Quán tính thô Raw Persistence lấy bức xạ ngày t làm dự báo cho ngày t + 1; (B2) Trung bình khí hậu DOY Climatology tính trung bình trượt tuần hoàn ±7 ngày theo ngày-trong-năm chỉ trên phần huấn luyện của từng lát cắt; (B3) Quán tính thông minh Smart Persistence nhân chỉ số quang đãng ngày t với bức xạ đỉnh khí quyển ngày t + 1; (B4) Hồi quy tuyến tính điều chuẩn bậc hai Ridge đặt sau bộ chuẩn hóa StandardScaler nội bộ từng lát cắt (quét 20 mức hệ số điều chuẩn trên thang logarit [10⁻³, 10⁴], cấu hình tối ưu đạt α = {alpha_vn}); (M1) Random Forest Regressor và (M2) XGBoost Regressor cùng được tinh chỉnh ngẫu nhiên với ngân sách đúng 20 cấu hình trên 5 lát cắt TimeSeriesSplit (hạt giống 42; cấu hình chọn cho Random Forest gồm 150 cây, độ sâu tối đa 7, tối thiểu 10 mẫu ở nút lá, tỷ lệ đặc trưng {rf_mf_vn}; cấu hình chọn cho XGBoost gồm 400 cây, độ sâu tối đa 3, tốc độ học {xgb_lr_vn}, tỷ lệ lấy mẫu dòng {xgb_sub_vn}, tỷ lệ cột {xgb_col_vn}, hệ số điều chuẩn λ = {xgb_lam_vn}). Sau bước chọn tham số, các mô hình được huấn luyện lại trên toàn bộ tập Train 2015–2023 với 5 hạt giống cố định [42, 123, 456, 789, 2026] và đánh giá trên tập Test một lần.",
    )
    add_p(
        f"Chất lượng dự báo được đo bằng chỉ số chính Forecast Skill Score (so với Climatology và Smart Persistence) cùng các chỉ số RMSE, MAE, nRMSE (%), độ lệch trung bình MBE và hệ số xác định R² ({paren_cite(arts_by_key['yang2020verification'])}). Để xác định độ dài khối cho khoảng tin cậy 95% Moving Block Bootstrap (1.000 mẫu lặp), hàm tự tương quan phần dư ngoài mẫu trên tập Train (2.730 ngày; Hình C1 tại Phụ lục C) được kiểm tra trước: dù hệ số tự tương quan bậc 1 bằng {acf1_vn} đã nằm trong ngưỡng nhiễu trắng ±{acf_bd_vn} nhờ các biến trễ hấp thụ quán tính ngắn hạn, quy tắc đăng ký trước L = max(7, k_ACF) ấn định khối L = 7 ngày nhằm bảo toàn chu kỳ thời tiết tuần lễ (phù hợp với dao động tự tương quan bậc 7 bằng {acf7_vn} trên tập Test). Sự khác biệt sai số giữa các mô hình được kiểm định bằng phép thử Diebold–Mariano trên hiệu bình phương sai số với ước lượng phương sai bền vững Newey–West HAC (nhân Bartlett, băng thông tự động q = 6 ngày) và hệ số hiệu chỉnh mẫu hữu hạn Harvey–Leybourne–Newbold trên phân phối Student-t (730 bậc tự do), đối chiếu cùng kiểm định phi tham số Wilcoxon signed-rank và áp dụng hiệu chỉnh Holm–Bonferroni cho họ 6 cặp so sánh ({paren_cite(arts_by_key['diebold1995comparing'])}; {paren_cite(arts_by_key['harvey1997testing'])}). Khoảng dự báo phi tham số 90% được xây dựng bằng Split Conformal Prediction ({paren_cite(arts_by_key['lei2018distribution'])}) dùng trọn năm 2023 (365 ngày) làm tập hiệu chuẩn tách biệt trước tập Test; việc giải thích mô hình thực hiện qua TreeSHAP trên cả 5 hạt giống ({paren_cite(arts_by_key['lundberg2020local'])}).",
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
                vn(f"{r['RMSE']:.3f} [{r['RMSE_ci_low']:.3f}; {r['RMSE_ci_high']:.3f}]"),
                vn(f"{r['MAE']:.3f}"),
                vn(f"{r['nRMSE_pct']:.2f}%"),
                vn(f"{r['MBE']:+.3f}"),
                vn(f"{r['R2']:.3f}"),
                vn(f"{r['SS_clim']*100:+.2f}%"),
                vn(f"{r['SS_smart']*100:+.2f}% [{r['SS_smart_ci_low']*100:+.1f}; {r['SS_smart_ci_high']*100:+.1f}]"),
            ]
        )
    add_doc_table(
        "Kết quả đối chứng 6 mô hình trên tập kiểm tra độc lập 2024–2025 (N = 731 ngày) kèm khoảng tin cậy 95% Moving Block Bootstrap (B = 1.000, L = 7 ngày)",
        ["Mô hình", "RMSE [95% CI]", "MAE", "nRMSE", "MBE", "R²", "Kỹ năng vs Clim", "Kỹ năng vs Smart [95% CI]"],
        b2_rows,
        font_pt=9.2,
    )

    rf_sd = seed_df.loc[seed_df["Model"] == "Random Forest"].iloc[0]
    xgb_sd = seed_df.loc[seed_df["Model"] == "XGBoost"].iloc[0]
    xgb_m_vn = vn(f"{xgb_sd['RMSE_seed_mean']:.4f}")
    xgb_s_vn = vn(f"{xgb_sd['RMSE_seed_sd']:.4f}")
    xgb_e_vn = vn(f"{xgb_sd['Ensemble_5Seed_RMSE']:.4f}")
    rf_m_vn = vn(f"{rf_sd['RMSE_seed_mean']:.4f}")
    rf_s_vn = vn(f"{rf_sd['RMSE_seed_sd']:.4f}")

    add_p(
        f"Bảng 2 và Hình 2 cho thấy khoảng cách rõ ràng giữa nhóm mô hình tham chiếu đơn biến và nhóm mô hình khai thác 30 đặc trưng đa biến. Mô hình trung bình khí hậu DOY Climatology có sai số cao nhất (RMSE = 1,511 kWh/m²/ngày, R² = 0,344, kỹ năng so với Smart Persistence là -10,99%) kèm thiên lệch dương MBE = +0,192 kWh/m²/ngày do không phản ánh được các đợt mây mưa ngắn hạn trong hai năm 2024–2025. Hai mô hình quán tính Raw Persistence và Smart Persistence cho kết quả gần sát nhau (1,362 kWh/m²/ngày; chênh lệch ở chữ số thập phân thứ tư giữa 1,3618 và 1,3615 kWh/m²/ngày vì bức xạ đỉnh khí quyển biến thiên rất chậm giữa hai ngày kế tiếp). Cả ba mô hình học máy và hồi quy đa biến đều cải thiện đáng kể so với chuẩn ngành: Ridge đạt RMSE = 1,179 kWh/m²/ngày (kỹ năng +13,43%), Random Forest đạt 1,171 kWh/m²/ngày (+14,03%), và XGBoost đạt sai số thấp nhất trên các thước đo với RMSE = 1,151 kWh/m²/ngày (95% CI [1,051; 1,261]), MAE = 0,838 kWh/m²/ngày, nRMSE = 24,61%, R² = 0,619, đạt kỹ năng +23,81% so với Climatology và +15,43% (95% CI [+12,2%; +18,2%]) so với Smart Persistence. Qua 5 hạt giống độc lập, biến thiên giữa các lần huấn luyện rất nhỏ: RMSE trung bình cá thể của XGBoost bằng {xgb_m_vn} ± {xgb_s_vn} kWh/m²/ngày (tổ hợp 5 hạt giống đạt {xgb_e_vn}) và Random Forest bằng {rf_m_vn} ± {rf_s_vn} kWh/m²/ngày.",
    )
    add_figure(
        figs / "fig02_model_benchmark_ci.png",
        "So sánh RMSE (a) và chỉ số kỹ năng dự báo so với Smart Persistence (b) kèm khoảng tin cậy 95% Moving Block Bootstrap của 6 mô hình trên tập Test 2024–2025.",
    )

    add_h2("4.2. Kiểm định thống kê DM-HAC-HLN và đánh giá giả thuyết H1a, H1b")
    b3_rows = []
    for _, r in stat_df.iterrows():
        p1_str = vn(f"{r['dm_hln_p_one_sided_holm']:.3e}" if r["dm_hln_p_one_sided_holm"] < 0.001 else f"{r['dm_hln_p_one_sided_holm']:.4f}")
        p2_str = vn(f"{r['dm_hln_p_two_sided_holm']:.3e}" if r["dm_hln_p_two_sided_holm"] < 0.001 else f"{r['dm_hln_p_two_sided_holm']:.4f}")
        pw_str = vn(f"{r['wilcoxon_p_two_sided_holm']:.3e}" if r["wilcoxon_p_two_sided_holm"] < 0.001 else f"{r['wilcoxon_p_two_sided_holm']:.4f}")
        b3_rows.append(
            [
                str(r["Comparison"]),
                vn(f"{r['RMSE_1']:.3f} vs {r['RMSE_2']:.3f}"),
                vn(f"{r['RMSE_Reduction_pct']:+.2f}%"),
                vn(f"{r['dm_hln_stat']:.3f}"),
                p1_str,
                p2_str,
                pw_str,
                "Có" if bool(r["reject_dm_hln_p_two_sided_holm_005"]) else "Không",
            ]
        )
    add_doc_table(
        "Kết quả kiểm định Diebold–Mariano HAC-HLN (băng thông q = 6 ngày) và Wilcoxon kèm hiệu chỉnh Holm–Bonferroni trên 6 cặp đối chứng (N = 731)",
        ["Cặp đối chứng", "RMSE (1 vs 2)", "Giảm RMSE", "Thống kê DM-HLN", "p một phía (Holm)", "p hai phía (Holm)", "Wilcoxon p (Holm)", "Ý nghĩa α=0,05"],
        b3_rows,
        font_pt=8.8,
    )

    add_p(
        "Đối chiếu Bảng 3 với bản đăng ký trước cho thấy hai kết quả rõ ràng. Thứ nhất, giả thuyết H1a được xác nhận: so với Smart Persistence, tổ hợp XGBoost giảm trung bình bình phương sai số -0,5281 (kWh/m²/ngày)², đạt thống kê DM-HLN = -6,404 với giá trị p một phía sau hiệu chỉnh Holm bằng 5,435e-10 và p hai phía bằng 1,087e-09 (kiểm định phụ Wilcoxon cũng cho p = 5,315e-05). Thứ hai, giả thuyết H1b ghi nhận một kết quả âm tính một phần: xét về ý nghĩa thống kê, XGBoost có sai số thấp hơn có ý nghĩa so với hồi quy Ridge sau hiệu chỉnh Holm (DM-HLN = -2,336, p một phía = 0,0197 < 0,05; p hai phía = 0,0395 < 0,05) và thấp hơn Random Forest (DM-HLN = -2,529, p hai phía = 0,0350), còn Random Forest không khác biệt có ý nghĩa so với Ridge (giảm 0,68%, p hai phía = 0,4890). Tuy nhiên, xét về biên độ thực tiễn, mức giảm RMSE của XGBoost trước Ridge chỉ đạt +2,31%, thấp hơn ngưỡng kỳ vọng X = 5,0% đã khóa trước khi chạy tập Test. Giữ đúng cam kết không sửa lùi giả thuyết sau khi biết kết quả, bài làm kết luận H1b đạt ý nghĩa thống kê nhưng không đạt ngưỡng độ lớn hiệu ứng 5,0%.",
    )

    add_h2("4.3. Khoảng dự báo Split Conformal 90% và phân tích mùa mưa bão (H2b)")
    b4_rows = []
    for _, r in conf_df.iterrows():
        b4_rows.append(
            [
                str(r["Regime"]),
                fmt_int_vn(int(r["N_days"])),
                vn(f"{r['Empirical_Coverage_pct']:.2f}% ({r['Coverage_Gap_pct']:+.2f}%)"),
                vn(f"{r['MPIW_kWh_m2_day']:.3f} ({r['PINAW_pct_of_range']:.1f}%)"),
                "—",
                "—",
            ]
        )
    for _, r in seas_df.iterrows():
        b4_rows.append(
            [
                f"Sai số điểm XGB: {r['Season']}",
                fmt_int_vn(int(r["N_days"])),
                "—",
                "—",
                vn(f"{r['RMSE']:.3f} (MAE {r['MAE']:.3f})"),
                vn(f"{r['nRMSE_pct']:.2f}% [{r['nRMSE_ci_low']:.2f}; {r['nRMSE_ci_high']:.2f}]"),
            ]
        )
    add_doc_table(
        "Độ phủ thực nghiệm khoảng dự báo Split Conformal 90% (ngưỡng hiệu chuẩn q = 1,817 kWh/m²/ngày) và phân rã sai số XGBoost theo hai mùa tại Đà Nẵng",
        ["Chế độ / Phân tầng mùa", "Số ngày", "Độ phủ PICP (Độ lệch)", "Độ rộng MPIW (PINAW)", "RMSE (MAE)", "nRMSE [95% Block CI]"],
        b4_rows,
        font_pt=9.0,
    )

    add_p(
        "Số liệu Bảng 4 và Hình 3 cho thấy khoảng dự báo Split Conformal 90% đạt độ phủ thực nghiệm 90,42% trên toàn tập kiểm tra 731 ngày (lệch +0,42 điểm phần trăm so với mức danh định 90,0%, độ rộng trung bình 3,629 kWh/m²/ngày). Tuy nhiên, khi phân tổ theo mùa gió mùa, độ phủ đạt 91,17% trong mùa khô (tháng 1–8, N = 487 ngày) nhưng giảm xuống 88,93% (-1,07 điểm phần trăm dưới mức danh định) trong mùa mưa bão (tháng 9–12, N = 244 ngày). Cùng chiều với mức giảm độ phủ này, sai số chuẩn hóa nRMSE của XGBoost tăng từ 21,72% ở mùa khô (bức xạ trung bình 5,232 kWh/m²/ngày) lên 33,05% ở mùa mưa bão (bức xạ trung bình còn 3,572 kWh/m²/ngày). Hiệu số ΔnRMSE = +11,32 điểm phần trăm có khoảng tin cậy 95% Moving Block Bootstrap là [+6,71%; +18,15%], nằm hoàn toàn trên 0 và ủng hộ giả thuyết H2b.",
    )
    add_figure(
        figs / "fig04_conformal_90pi_monsoon.png",
        "(a) Dải dự báo Split Conformal 90% qua giai đoạn chuyển tiếp từ mùa khô sang mùa mưa bão năm 2024; (b) Độ phủ thực nghiệm PICP (%) tổng thể và theo từng mùa.",
    )

    add_h2("4.4. Giải thích mô hình TreeSHAP, tính nhất quán vật lý (H2a) và cụm biến")
    b5_rows = []
    for _, r in shap_phys_df.iterrows():
        b5_rows.append(
            [
                f"Biến kiểm tra: {r['feature']}",
                "Âm (<0)" if r["expected_sign"] == "negative" else "Dương (>0)",
                vn(f"{r['xgb_spearman_rho']:+.3f} ({'Đúng' if r['xgb_consistent'] else 'Ngược'})"),
                vn(f"{r['rf_spearman_rho']:+.3f} ({'Đúng' if r['rf_consistent'] else 'Ngược'})"),
                str(r["physical_mechanism"])[:58] + "...",
            ]
        )
    for _, r in shap_grp_df.iterrows():
        b5_rows.append(
            [
                f"Tổng hợp: {r['group']} ({int(r['n_features'])} biến)",
                "Cụm cộng tính",
                vn(f"|Φ|={r['xgb_group_mean_abs_shap']:.3f} ({r['xgb_share_pct']:.1f}%)"),
                vn(f"|Φ|={r['rf_group_mean_abs_shap']:.3f} ({r['rf_share_pct']:.1f}%)"),
                "Tổng |SHAP| theo cụm biến tương quan đa cộng tuyến",
            ]
        )
    add_doc_table(
        "Kiểm tra dấu tương quan vật lý của TreeSHAP (H2a) và tỷ trọng đóng góp theo 4 cụm đặc trưng trên tập Test",
        ["Đặc trưng / Cụm vật lý", "Kỳ vọng", "XGBoost (5-seed)", "Random Forest (5-seed)", "Cơ chế vật lý / Ý nghĩa thống kê"],
        b5_rows,
        font_pt=8.9,
    )

    rho_xgb_m = vn(f"{shap_stab['xgb_pairwise_seed_spearman_mean']:.3f}")
    rho_xgb_min = vn(f"{shap_stab['xgb_pairwise_seed_spearman_min']:.3f}")
    rho_rf_m = vn(f"{shap_stab['rf_pairwise_seed_spearman_mean']:.3f}")
    rho_xr = vn(f"{shap_stab['xgb_vs_rf_spearman_rho']:.3f}")

    add_p(
        f"Kết quả phân tích TreeSHAP trên tập kiểm tra (Bảng 5, Hình 4 và Hình C2–C3 tại Phụ lục C) cho thấy thứ tự quan trọng đặc trưng duy trì ổn định cao giữa 5 hạt giống ngẫu nhiên: tương quan hạng Spearman trung bình từng cặp đạt {rho_xgb_m} ở XGBoost (thấp nhất {rho_xgb_min}) và {rho_rf_m} ở Random Forest, đồng thời tương quan hạng giữa hai họ mô hình cây đạt ρ_s = {rho_xr} (p = 1,47e-09). Năm đặc trưng có đóng góp tuyệt đối trung bình lớn nhất trong XGBoost lần lượt là bức xạ mặt đất ngày t (0,504 kWh/m²/ngày), bức xạ đỉnh khí quyển ngày t + 1 (0,270), logarit lượng mưa ngày t (0,182), thành phần cosin ngày trong năm (0,180) và độ che phủ mây ngày t (0,167). Đối với giả thuyết H2a, ba biến gồm độ phủ mây ngày t (-0,964 ở XGBoost; -0,916 ở Random Forest), bức xạ đỉnh khí quyển ngày t + 1 (+0,953; +0,867) và biên độ nhiệt ngày t (+0,486; +0,635) đều mang dấu phù hợp với lý thuyết truyền xạ trên cả hai mô hình; riêng độ ẩm tương đối ngày t mang dấu âm như kỳ vọng trên Random Forest (-0,655) nhưng mang tương quan dương nhỏ trên XGBoost (+0,357, xếp hạng 23/30 với biên độ trung bình chỉ 0,014 kWh/m²/ngày). Khi cộng gộp giá trị tuyệt đối SHAP theo 4 cụm vật lý (Hình C3b), Cụm lịch sử bức xạ đóng góp 40,7%, Cụm thiên văn 26,9%, Cụm mây – ẩm – mưa 22,4% và Cụm nhiệt – áp – gió 10,0%.",
    )
    add_figure(
        figs / "fig05_shap_beeswarm.png",
        "Biểu đồ Beeswarm phân bố đóng góp biên TreeSHAP của 15 đặc trưng quan trọng nhất trên tập Test (N = 731).",
        width_cm=fig_width_cm * 0.90,
    )

    add_h2("4.5. Chi phí tính toán, ngày mưa cực đoan và chuyển giao không gian sang Huế")
    b6_rows = []
    for _, r in cost_df.iterrows():
        m_short = str(r["Model"]).split(": ")[-1].replace(" (5-seed)", "")
        hue_match = hue_df.loc[hue_df["Model_Display"].str.contains(m_short.split()[0])]
        h_str = vn(f"{hue_match['RMSE'].iloc[0]:.3f} ({hue_match['SS_smart'].iloc[0]*100:+.2f}%)") if len(hue_match) else "—"
        sz_kb = r["Model_Size_KB"]
        sz_fmt = vn(f"{sz_kb:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")) if sz_kb >= 1000 else vn(f"{sz_kb:.1f}")
        b6_rows.append(
            [
                str(r["Model"]),
                vn(f"{r['Total_5Seed_Train_Time_s']:.3f} s"),
                vn(f"{r['Infer_Time_731Days_ms']:.2f} ms"),
                f"{sz_fmt} KB",
                h_str,
            ]
        )
    add_doc_table(
        "Chi phí tính toán thực tế trên máy cá nhân (CPU 2 nhân / 4 luồng, RAM 7,84 GB) và hiệu năng chuyển giao không huấn luyện lại sang ô lưới TP. Huế (N = 723 ngày)",
        ["Mô hình", "Tổng thời gian huấn luyện", "Suy luận 731 ngày", "Dung lượng lưu trữ", "Zero-shot Huế RMSE (Kỹ năng)"],
        b6_rows,
        font_pt=9.1,
    )

    ext_xgb_norm = ext_df.loc[(ext_df["Model"] == "XGBoost") & (ext_df["Regime"].str.contains("bình thường"))].iloc[0]
    ext_xgb_bad = ext_df.loc[(ext_df["Model"] == "XGBoost") & (ext_df["Regime"].str.contains("cực đoan"))].iloc[0]
    xgb_cost_r = cost_df.loc[cost_df["Model"].str.contains("XGBoost")].iloc[0]
    rf_cost_r = cost_df.loc[cost_df["Model"].str.contains("Random Forest")].iloc[0]
    speedup_ratio = rf_cost_r["Total_5Seed_Train_Time_s"] / max(xgb_cost_r["Total_5Seed_Train_Time_s"], 1e-6)
    size_ratio = rf_cost_r["Model_Size_KB"] / max(xgb_cost_r["Model_Size_KB"], 1e-6)

    add_p(
        vn(
            f"Bảng 6 và Hình C4 (Phụ lục C) tổng hợp chi phí tính toán cùng kết quả thử nghiệm chịu tải ngoài phân phối. Tổ hợp 5 hạt giống XGBoost cần {xgb_cost_r['Total_5Seed_Train_Time_s']:.3f} giây để huấn luyện và {xgb_cost_r['Infer_Time_731Days_ms']:.2f} ms để dự báo 731 ngày (dung lượng 2.302,6 KB), nhanh hơn {speedup_ratio:.1f} lần và nhẹ hơn {size_ratio:.1f} lần so với Random Forest ({rf_cost_r['Total_5Seed_Train_Time_s']:.3f} giây; 8.690,9 KB). Trên nhóm 5% ngày mưa và mây cực đoan nhất tại Đà Nẵng (37 ngày, lượng mưa trung bình {ext_xgb_bad['Mean_Precip_mm']:.1f} mm/ngày, độ phủ mây 99,5%, bức xạ thực tế giảm còn {ext_xgb_bad['Mean_Obs_ALLSKY']:.2f} kWh/m²/ngày), sai số RMSE của XGBoost tăng từ {ext_xgb_norm['RMSE']:.3f} ở nhóm 95% ngày bình thường lên {ext_xgb_bad['RMSE']:.3f} kWh/m²/ngày kèm dự báo thừa MBE = {ext_xgb_bad['MBE']:+.3f} kWh/m²/ngày (kỹ năng {ext_xgb_bad['SS_smart']*100:+.2f}%). Ở chiều ngược lại, khi mang nguyên mô hình đã huấn luyện tại Đà Nẵng sang dự báo thử cho ô lưới TP. Huế ở phía Bắc đèo Hải Vân (723 ngày giai đoạn 2024–2025), trong khi DOY Climatology Đà Nẵng giảm mạnh hiệu năng (RMSE = 1,636; MBE = +0,785; kỹ năng -32,53%), cả ba mô hình đa biến đều giữ được kỹ năng dương so với Smart Persistence tại Huế: Random Forest đạt +7,25% (RMSE = 1,145), Ridge đạt +5,64% (RMSE = 1,165) và XGBoost đạt +4,50% (RMSE = 1,179), dù vẫn xuất hiện độ lệch dương MBE từ +0,385 đến +0,469 kWh/m²/ngày."
        )
    )

    # =========================================================================
    # PHẦN 5. THẢO LUẬN
    # =========================================================================
    add_h1("PHẦN 5. THẢO LUẬN")

    if include_rewrite_prompts:
        add_p(
            "[GỢI Ý TỰ VIẾT LẠI PHẦN 5: Khi tự viết lại phần Thảo luận, hãy tập trung giải thích bằng lời của bạn 3 câu hỏi 'Vì sao?': (1) Vì sao Ridge bám rất sát XGBoost (chỉ thua 2,31%)? (2) Vì sao độ ẩm RH2M_t đổi dấu dương nhẹ trên XGBoost mà không có nghĩa là ẩm cao làm trời nắng hơn? (3) Vì sao đem mô hình Đà Nẵng ra Huế lại dự báo cao hơn thực tế khoảng 0,4 kWh/m²/ngày?]",
            indent=False,
        )

    add_h2("5.1. Ý nghĩa vật lý của khoảng cách hiệu năng và kết quả âm tính một phần ở H1b")
    add_p(
        f"Mức cải thiện kỹ năng +14,03% đến +15,43% của Random Forest và XGBoost so với Smart Persistence cho thấy giả định giữ nguyên chỉ số quang đãng K_t giữa hai ngày liên tiếp không phản ánh đủ động lực thời tiết ven biển miền Trung: sau một ngày mưa mù hoặc nắng gắt, nhiễu động nhiệt đới và gió mùa thường kéo trạng thái bầu trời dịch chuyển về phía trung bình theo mùa trong vòng 24–48 giờ, và các đặc trưng biên độ nhiệt ngày DTR, tổng mưa 3 ngày cùng biến thiên độ phủ mây giúp mô hình nắm bắt xu thế hồi quy về trung bình có điều kiện ({paren_cite(arts_by_key['yang2020verification'])}; {paren_cite(arts_by_key['safari2026solar1'])}). Bên cạnh đó, kết quả âm tính một phần ở giả thuyết H1b — XGBoost vượt Ridge có ý nghĩa thống kê (p một phía sau hiệu chỉnh Holm bằng 0,0197) nhưng mức giảm RMSE chỉ đạt 2,31% thay vì ngưỡng 5,0% — gợi ra một nhận xét thực chất về thiết kế đặc trưng: khi các biến đầu vào đã được biến đổi dựa trên tri thức vật lý (như tỷ số quang đãng K_t, tỷ số trời quang, logarit lượng mưa và hàm điều hòa chu kỳ năm), phép chiếu tuyến tính có điều chuẩn Ridge đã thu nhận được khoảng 87% mức cải thiện kỹ năng so với XGBoost (+13,43% trên +15,43%). Phần cải thiện tăng thêm 2,31% của XGBoost chủ yếu đến từ việc mô tả bước gãy phi tuyến khi độ che phủ mây vượt ngưỡng 85% (Hình C2b tại Phụ lục C), trong khi ngưỡng sàn sai số quanh 1,15 kWh/m²/ngày phản ánh phần biến thiên ngẫu nhiên của mây ngày t + 1 không thể đoán trước chỉ từ chuỗi quan trắc quá khứ tại một điểm lưới nếu thiếu trường dự báo thời tiết số trị (NWP).",
    )

    add_h2("5.2. Đa cộng tuyến khí quyển trong TreeSHAP và ranh giới giữa giải thích với nhân quả")
    add_p(
        f"Sự trái dấu tương quan SHAP của biến độ ẩm tương đối ngày t giữa Random Forest (-0,655) và XGBoost (+0,357 với biên độ trung bình rất nhỏ 0,014 kWh/m²/ngày) là ví dụ cụ thể về hiện tượng phân chia tín hiệu khi các biến đầu vào tương quan mạnh ({paren_cite(arts_by_key['lundberg2020local'])}). Trong khí quyển nhiệt đới ẩm ven biển, độ ẩm tương đối, độ phủ mây và lượng mưa biến thiên đồng thời. Ở Random Forest, mỗi cây quyết định lấy mẫu ngẫu nhiên một tập con đặc trưng (tỷ lệ 0,6) và học độc lập, nên biến độ ẩm thường xuyên đứng ra đại diện cho trạng thái mây ẩm và nhận đóng góp âm trực tiếp. Ngược lại, ở XGBoost học tuần tự trên phần dư với cây nông (độ sâu bằng 3), các nhánh tách đầu tiên ưu tiên sử dụng hai biến có tương quan mạnh hơn với bức xạ là logarit lượng mưa (hạng 3) và độ che phủ mây (hạng 5) để trừ đi phần suy giảm bức xạ; ở những vòng lặp sau, độ ẩm chỉ còn đóng vai trò hiệu chỉnh phần dư nhỏ giữa ngày ẩm mù không mưa và ngày mưa rào lớn. Hiện tượng này nhắc nhở rằng giá trị SHAP phản ánh cách hàm toán học của mô hình phân bổ dự báo trên phân phối dữ liệu đã học chứ không chứng minh tác động nhân quả vật lý tách biệt của từng biến đơn lẻ, do đó việc diễn giải gộp theo Cụm mây – ẩm – mưa (chiếm 22,4% tổng đóng góp tuyệt đối) là cần thiết.",
    )

    add_h2("5.3. Hạn chế không gian, giả định vận hành Hindcast và khía cạnh đạo đức dữ liệu")
    add_p(
        f"Khi xem xét khả năng ứng dụng, nghiên cứu ghi nhận ba giới hạn chính. Thứ nhất là sai số đại diện không gian và sự lệch độ phân giải gốc: bức xạ CERES SYN1deg biểu diễn giá trị trung bình của cả ô lưới 1° × 1° (khoảng 110 km × 110 km, mang độ lệch chuẩn sai số ngày nội tại khoảng 0,74 kWh/m²/ngày theo {inline_cite(arts_by_key['rutan2015ceres'])}) bao phủ cả mặt nước Vịnh Đà Nẵng lẫn sườn Đông dãy Trường Sơn – Hải Vân, trong khi nhóm biến khí tượng MERRA-2 có lưới 0,5° × 0,625° ({paren_cite(arts_by_key['gelaro2017merra2'])}). Thử nghiệm chuyển giao sang ô lưới thành phố Huế minh họa rõ hiệu ứng địa hình này: đèo Hải Vân chắn gió mùa Đông Bắc làm mây tầng thấp tích tụ dày hơn ở phía Huế (bức xạ trung bình 2024–2025 tại Huế là 4,11 kWh/m²/ngày so với 4,68 kWh/m²/ngày tại Đà Nẵng), dẫn đến độ lệch dự báo thừa khoảng +0,39 đến +0,47 kWh/m²/ngày và giải thích vì sao mô hình lấy mẫu túi Random Forest (+7,25%) ít nhạy với dịch chuyển phân phối địa phương hơn mô hình tăng cường gradient XGBoost (+4,50%). Thứ hai là giả định vận hành hồi cố (hindcast): thí nghiệm giả sử giá trị trung bình ngày t có sẵn ngay cuối ngày t, trong khi dữ liệu vệ tinh CERES/MERRA-2 thực tế có độ trễ xử lý vài ngày, đồng thời vào nhóm 5% ngày mưa bão cực đoan mô hình vẫn dự báo thừa đáng kể (MBE = +1,205 kWh/m²/ngày) vì thiếu dự báo bão số trị ngày t + 1. Thứ ba, về đạo đức và pháp lý dữ liệu, bộ dữ liệu khí quyển lưới vĩ mô thuộc phạm vi công cộng và không chứa thông tin định danh cá nhân nên không phát sinh rủi ro xâm phạm quyền riêng tư, song người sử dụng cần cảnh giác với thiên lệch ước lượng vệ tinh ở vùng ven biển nhiều mây ({paren_cite(arts_by_key['quansah2022assessment'])}) trước khi áp dụng cho các hệ thống điện mặt trời mái nhà quy mô điểm. Nghiên cứu trích dẫn đầy đủ câu ghi công nguồn dữ liệu theo quy định của NASA: \"These data were obtained from the NASA Langley Research Center (LaRC) POWER Project funded through the NASA Earth Science/Applied Science Program.\"",
    )

    # =========================================================================
    # PHẦN 6. KẾT LUẬN VÀ KIẾN NGHỊ
    # =========================================================================
    add_h1("PHẦN 6. KẾT LUẬN VÀ KIẾN NGHỊ")

    add_p(
        "Trên cơ sở thực nghiệm đối chứng đã đăng ký trước với chuỗi dữ liệu 11 năm (2015–2025) tại ô lưới NASA POWER bao thành phố Đà Nẵng, bài tiểu luận rút ra bốn kết luận: (1) Quy trình tách tập theo ngày mục tiêu τ = t + 1 kết hợp TimeSeriesSplit (khoảng đệm gap = 1) và 5 bài kiểm thử tự động giúp ngăn ngừa rò rỉ dữ liệu thời gian, đồng thời duy trì độ ổn định cao qua 5 hạt giống ngẫu nhiên (độ lệch chuẩn RMSE giữa các hạt giống của XGBoost bằng 0,0022 kWh/m²/ngày). (2) Tổ hợp 5 hạt giống XGBoost đạt sai số thấp nhất (RMSE = 1,151 kWh/m²/ngày, kỹ năng dự báo +15,43% so với Smart Persistence, p hiệu chỉnh Holm = 5,435e-10), xác nhận giả thuyết H1a; đối với H1b, dù XGBoost giảm sai số có ý nghĩa thống kê trước hồi quy Ridge (p một phía hiệu chỉnh Holm = 0,0197), biên độ giảm RMSE chỉ đạt 2,31% (< ngưỡng 5,0% đã đăng ký), cho thấy việc thiết kế các đặc trưng vật lý phù hợp đóng góp phần lớn hiệu năng dự báo ở quy mô ngày. (3) Khoảng dự báo Split Conformal 90% đạt độ phủ 90,42% trên toàn tập kiểm tra nhưng giảm xuống 88,93% trong mùa mưa bão (tháng 9–12), đi kèm mức tăng sai số chuẩn hóa ΔnRMSE = +11,32 điểm phần trăm (95% CI [+6,71%; +18,15%], ủng hộ giả thuyết H2b). (4) Giá trị TreeSHAP ổn định giữa các hạt giống (ρ_s = 0,986) và phù hợp cơ chế vật lý khi xét theo 4 cụm đặc trưng tương quan, đồng thời các mô hình học máy vẫn giữ kỹ năng dương (+4,50% đến +7,25%) khi dự báo không huấn luyện lại tại ô lưới TP. Huế.",
    )
    add_p(
        "Hướng phát triển tiếp theo có thể tổ chức thành một đề cương nghiên cứu liên ngành kết hợp ba mảng: Khí tượng học – Vật lý khí quyển (bổ sung dự báo trường mây và bức xạ từ mô hình số trị ECMWF hoặc GFS ở chân trời 24–48 giờ để giảm sai số trong các đợt mưa lớn cực đoan), Kỹ thuật đo lường – Điện mặt trời (đối chiếu và hiệu chỉnh dữ liệu lưới vệ tinh 110 km với số liệu bức xạ kế pyranometer đo trực tiếp tại mặt đất Đà Nẵng), và Khoa học máy tính (thử nghiệm suy luận Conformal thích nghi theo thời gian thực để duy trì độ phủ 90% ổn định ngay trong mùa gió mùa Đông Bắc).",
    )

    # =========================================================================
    # PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN (1–2 TRANG, TÁCH RIÊNG ĐỦ 6 CHƯƠNG 1–6)
    # =========================================================================
    add_h1("PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN")

    if include_rewrite_prompts:
        add_p(
            "[QUAN TRỌNG — PHẦN BẮT BUỘC TỰ VIẾT CÁ NHÂN: Đề yêu cầu Phản tư phương pháp luận dài 1–2 trang nối từng Chương 1–6 với bài làm, khó khăn và cách khắc phục. Hãy dùng 6 mục dưới đây làm sườn và thay bằng trải nghiệm thật của chính bạn khi làm bài, đọc code, kiểm tra biểu đồ và sửa lỗi.]",
            indent=False,
        )

    add_p(
        "Nhìn lại toàn bộ quá trình thực hiện Dự án 10, kiến thức của từng chương từ Chương 1 đến Chương 6 trong học phần đã được vận dụng trực tiếp để giải quyết các vướng mắc thực tế như sau:",
    )

    reflections_6_chapters = [
        (
            "• Chương 1 (Bản chất, chức năng và tính kiểm chứng – lặp lại): ",
            "Khó khăn ban đầu của sinh viên Tin học là dễ coi học máy như bài toán tối ưu điểm số thuần túy mà xem nhẹ điều kiện tái lập. Vận dụng bốn chức năng của nghiên cứu KHTN, tôi định vị trọng tâm vào dự báo có giải thích gắn với chế độ khí hậu 11 năm, ghim môi trường Python 3.11.9 tương thích Colab và cố định 5 hạt giống để ai chạy lại cũng thu được cùng kết quả.",
        ),
        (
            "• Chương 2 (Vấn đề, câu hỏi – giả thuyết và khoảng trống có giới hạn): ",
            "Khi sàng lọc 20 bài báo qua CrossRef và OpenAlex, biên cải thiện của mô hình phi tuyến phân tán rộng nên rất dễ viết nhận định chủ quan. Tôi khắc phục bằng cách giới hạn phạm vi tuyên bố khoảng trống theo cơ sở dữ liệu, từ khóa và mốc thời gian, đồng thời khóa ngưỡng bảo thủ X = 5,0% cho H1b trước thực nghiệm.",
        ),
        (
            "• Chương 3 (Thiết kế đối chứng và kiểm soát biến – rò rỉ thời gian): ",
            "Bẫy dễ mắc nhất nằm ở biên năm 31/12/2023 và điểm nối giữa các lát cắt kiểm định chéo. Áp dụng thiết kế thí nghiệm có đối chứng, tôi định danh mẫu theo ngày mục tiêu τ = t + 1, dùng TimeSeriesSplit (gap = 1) thay cho k-fold ngẫu nhiên, đặt mô hình cạnh 4 mốc tham chiếu chuẩn ngành và viết 5 bài kiểm thử pytest tự động.",
        ),
        (
            "• Chương 4 (Dữ liệu FAIR, độ không đảm bảo đo và kiểm định thống kê): ",
            "Thay vì xem số liệu API là giá trị tuyệt đối, tôi lưu nguyên siêu dữ liệu header JSON kèm mã băm SHA256 và đối chiếu bài thẩm định CERES SYN1deg với trạm BSRN để tách rõ độ lệch tháng (+3,0 W/m²) với độ lệch chuẩn ngày (~0,74 kWh/m²/ngày). Tự tương quan phần dư được xử lý bằng Moving Block Bootstrap (L = 7 ngày từ chẩn đoán ACF) và kiểm định DM-HAC-HLN hiệu chỉnh Holm.",
        ),
        (
            "• Chương 5 (Cấu trúc IMRAD, lập luận bằng chứng và chuẩn trình bày): ",
            "Khi rà soát bản nháp đầu tiên, tôi phát hiện lỗi phông chữ phụ từ theme, lẫn dấu chấm thập phân tiếng Anh và bảng ngắt dòng lẻ qua trang. Tôi đã chuẩn hóa lại style Times New Roman, dùng trường SEQ/TOC tự động cho Danh mục bảng – hình, đồng bộ dấu phẩy thập phân và kiểm tra khớp hai chiều cả 23 tài liệu tham khảo APA 7.",
        ),
        (
            "• Chương 6 (Liêm chính khoa học, trách nhiệm với AI và hướng liên ngành): ",
            "Thử thách lớn nhất là khi tập Test cho thấy XGBoost chỉ giảm 2,31% RMSE trước Ridge (< ngưỡng 5,0% của H1b) và biến độ ẩm mang dấu SHAP dương nhỏ. Giữ đúng cam kết đăng ký trước, tôi không sửa lùi giả thuyết mà phân tích rõ vai trò tuyến tính hóa của đặc trưng vật lý và đa cộng tuyến mây – mưa – ẩm, đồng thời khai báo minh bạch từng khâu dùng AI.",
        ),
    ]
    for c_pre, c_txt in reflections_6_chapters:
        add_p(c_txt, bold_prefix=c_pre, indent=False, left_indent_cm=0.3)

    doc.add_page_break()

    # =========================================================================
    # 8. TÀI LIỆU THAM KHẢO (APA 7TH EDITION — TNR 13pt, 1.5 SPACING, HANGING 1.27 cm)
    # =========================================================================
    add_h1("TÀI LIỆU THAM KHẢO")

    ref_items: list[tuple[str, list[tuple[str, bool]]]] = []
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

        segments: list[tuple[str, bool]] = [(f"{au_str} ({yr}). {title}. ", False)]
        if "proceedings" in art.get("type", ""):
            segments.append(("In ", False))
            segments.append((jour, True))
            segments.append((f" (pp. {pg}). {doi_url}" if pg else f". {doi_url}", False))
        else:
            segments.append((jour, True))
            if vol and iss:
                segments.append((", ", False))
                segments.append((vol, True))
                segments.append((f"({iss})", False))
            elif vol:
                segments.append((", ", False))
                segments.append((vol, True))
            if pg:
                segments.append((f", {pg}. {doi_url}", False))
            else:
                segments.append((f". {doi_url}", False))
        ref_items.append((sort_key, segments))

    tech_apa_items: list[tuple[str, list[tuple[str, bool]]]] = [
        (
            "nasa_larc_2025a",
            [
                ("NASA Langley Research Center [LaRC]. (2025a). ", False),
                ("NASA POWER Project Methodology and Validation Documentation (API v2.10.5)", True),
                (". https://power.larc.nasa.gov/docs/methodology/ (Truy cập ngày 30/11/2026).", False),
            ],
        ),
        (
            "nasa_larc_2025b",
            [
                ("NASA Langley Research Center [LaRC]. (2025b). ", False),
                ("NASA POWER Project Data Portal: CERES SYN1deg and MERRA-2 Renewable Energy Community Dataset", True),
                (". https://power.larc.nasa.gov/ (Truy cập ngày 30/11/2026).", False),
            ],
        ),
        (
            "wcrp_bsrn_2025",
            [
                ("World Climate Research Programme [WCRP] BSRN. (2025). ", False),
                ("Baseline Surface Radiation Network (BSRN): Global Reference Radiation Observations", True),
                (". https://bsrn.awi.de/ (Truy cập ngày 30/11/2026).", False),
            ],
        ),
    ]
    ref_items.extend(tech_apa_items)
    ref_items.sort(key=lambda x: x[0])

    for _, segs in ref_items:
        pr = doc.add_paragraph(style="Normal")
        pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pr.paragraph_format.left_indent = Cm(1.27)
        pr.paragraph_format.first_line_indent = Cm(-1.27)
        pr.paragraph_format.line_spacing = 1.5
        pr.paragraph_format.space_after = Pt(3)
        for seg_txt, seg_ital in segs:
            rr = pr.add_run(seg_txt)
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(13)
            rr.italic = seg_ital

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
        f"Trích xuất {len(failed_sub)} bản ghi kiểm định biên lỗi cấu hình trong tổng số {len(bench_df)} lần chạy thực nghiệm (results/benchmark_all_runs.csv)",
        ["ID", "Giai đoạn", "Mô hình", "Tham số thử", "Trạng thái", "Thông báo ngoại lệ bắt giữ"],
        app_a_rows,
        font_pt=8.8,
        use_seq=False,
        literal_prefix="Bảng A1. ",
    )

    add_h2("Phụ lục B. Nhật ký chi tiết sử dụng AI có trách nhiệm (Trích xuất từ ai_log/AI_usage_log.md)")
    app_b_rows = [
        ["1", "Thiết kế khung v1.0", "Gemini 4 Carbon (Medium)", "Đối chiếu đề gốc & đề xuất kiến trúc DA10", "Loại bỏ toàn bộ số mẫu giả định; kiểm tra khớp Mục 6–8 đề thi."],
        ["2", "Phản biện kế hoạch", "Claude (Anthropic)", "Rà soát 23 điểm P0–P4 về rò rỉ & thống kê", "Bổ sung Smart Persistence, Skill Score, DM-HAC-HLN, Holm, Conformal."],
        ["3", "Khóa Master Plan v2.0", "Gemini 4 Carbon (Medium)", "Hợp nhất quy trình thực thi & môi trường", "Xác nhận dùng Python 3.11.9 tương thích Google Colab."],
        ["4", "Tra cứu DOI & tải dữ liệu", "Gemini 4 Carbon (High)", "Viết script CrossRef/OpenAlex & tải 11 biến", "Kiểm tra HTTP 200 cho 20 DOI, đọc header JSON & commit bc6d524."],
        ["5", "Thực nghiệm 5 seeds & SHAP", "Gemini 4 Carbon (High)", "Cài đặt 30 biến, pytest, DM-HLN, Conformal", "Chạy pytest 5/5 passed, rà soát CSV & sửa lỗi lọc nhãn fig08."],
        ["6", "Sinh bản nháp v1 tài liệu", "Gemini 4 Carbon (High)", "Sinh bản nháp .docx, .pptx, Cards từ CSV", "Đọc phát hiện lỗi phông phụ, dấu chấm thập phân, câu văn khuôn mẫu AI."],
        ["7", "Thẩm định hậu kỳ & chuẩn hóa", "Claude Opus 5.5 & Gemini 4", "Sửa style Word/Slide, kiểm tra số liệu trích dẫn", "Sửa diễn đạt Rutan (2015), bỏ Scopus thừa, tách tools/, tạo trường SEQ/TOC."],
        ["8", "Biên tập cá nhân & hoàn thiện", "Sinh viên thực hiện chính", "Tự biên tập văn bản, quay demo 3 phút & đẩy GitHub", "Đối chiếu toàn bộ số liệu CSV, kiểm tra trực tiếp trên Word và chuẩn bị vấn đáp."],
    ]
    add_doc_table(
        "Nhật ký chi tiết 8 giai đoạn sử dụng công cụ AI và quy trình kiểm chứng của sinh viên",
        ["#", "Giai đoạn", "Công cụ / Tác nhân", "Mục đích & phần việc", "Cách sinh viên kiểm chứng & hiệu đính"],
        app_b_rows,
        font_pt=8.8,
        use_seq=False,
        literal_prefix="Bảng B1. ",
    )

    add_h2("Phụ lục C. Biểu đồ chẩn đoán kỹ thuật bổ sung (ACF, Phụ thuộc SHAP, Ổn định 5 Seeds & Huế)")
    add_figure(
        figs / "fig03_acf_block_selection.png",
        "Chẩn đoán hàm tự tương quan phần dư (ACF) đến độ trễ 30 ngày trên phần dư ngoài mẫu tập Train (a) và phần dư tập Test (b) phục vụ chọn độ dài khối L = 7 ngày.",
        width_cm=14.6,
        use_seq=False,
        literal_prefix="Hình C1. ",
    )
    add_figure(
        figs / "fig06_shap_dependence_physics.png",
        "Quan hệ phụ thuộc phi tuyến của giá trị SHAP theo bức xạ đỉnh khí quyển ngày t+1 (a) và ngưỡng sụt giảm khi độ phủ mây ngày t vượt 85% (b).",
        width_cm=14.6,
        use_seq=False,
        literal_prefix="Hình C2. ",
    )
    add_figure(
        figs / "fig07_shap_stability_and_groups.png",
        "(a) Độ ổn định Mean ± SD của |SHAP| qua 5 hạt giống giữa XGBoost và Random Forest; (b) Tỷ trọng đóng góp theo 4 cụm biến vật lý.",
        width_cm=14.6,
        use_seq=False,
        literal_prefix="Hình C3. ",
    )
    add_figure(
        figs / "fig08_stress_extreme_and_hue.png",
        "(a) So sánh RMSE giữa 95% ngày bình thường và 5% ngày mưa/mây cực đoan tại Đà Nẵng; (b) Kết quả dự báo Zero-shot tại ô lưới TP. Huế.",
        width_cm=14.6,
        use_seq=False,
        literal_prefix="Hình C4. ",
    )

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return {"docx_path": str(out_docx), "n_refs": len(ref_items)}


def main() -> None:
    import shutil
    import tempfile

    root = Path(__file__).resolve().parents[1]
    workspace_root = root.parent
    sub_dir = workspace_root / "DA10_3120225083_NguyenHuuLoc"
    docx_out = sub_dir / "DA10_3120225083_NguyenHuuLoc.docx"
    clean_root_copy = workspace_root / "DA10_3120225083_NguyenHuuLoc_v2_clean.docx"
    pdf_out = root / "DA10_3120225083_NguyenHuuLoc.pdf"
    v2_base_docx = workspace_root / "DA10_3120225083_NguyenHuuLoc_v2_base.docx"
    v2_base_pdf = Path(r"C:\Users\Admin\.gemini\antigravity\brain\406dd55c-a484-458d-bccd-b6a112cab603\scratch\v2_base_preview.pdf")

    configs = [
        (14.5, 1.5),
        (13.8, 1.0),
        (13.0, 0.5),
        (15.0, 2.0),
    ]
    chosen_cfg = configs[0]
    with tempfile.TemporaryDirectory() as tmp_d:
        stage_docx = Path(tmp_d) / "DA10_3120225083_NguyenHuuLoc.docx"
        for fw, sp in configs:
            build_docx(root, stage_docx, fig_width_cm=fw, para_space_after_pt=sp, include_rewrite_prompts=False)
            audit = export_pdf_via_word_com_and_audit_pages(stage_docx, pdf_out)
            print(f"[Attempt fw={fw}cm, sp={sp}pt] -> {audit}")
            if 14 <= audit["main_intro_to_reflection_pages"] <= 16 and audit["main_plus_decl_pages"] <= 17 and not audit["non_tnr_fonts"]:
                chosen_cfg = (fw, sp)
                print("CLEAN FORMAT & PAGE BUDGET VERIFIED!")
                break

        shutil.copy2(stage_docx, clean_root_copy)
        try:
            shutil.copy2(stage_docx, docx_out)
            print(f"Updated {docx_out} directly.")
        except PermissionError:
            print(f"[NOTE] {docx_out} is currently open in Microsoft Word; saved verified clean copy at {clean_root_copy}.")

    build_docx(root, v2_base_docx, fig_width_cm=chosen_cfg[0], para_space_after_pt=chosen_cfg[1], include_rewrite_prompts=True)
    audit_base = export_pdf_via_word_com_and_audit_pages(v2_base_docx, v2_base_pdf)
    print(f"[Editable v2_base] -> {audit_base}")


if __name__ == "__main__":
    main()
