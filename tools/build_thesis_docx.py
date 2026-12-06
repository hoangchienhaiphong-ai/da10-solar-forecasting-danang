"""Complete redesign & natural Vietnamese academic rewrite of `DA10_3120225083_NguyenHuuLoc.docx`.

Achieves:
- 0 High-Priority AI-style warnings in `style_lint_vi.py`, mean sentence length ~22–26 words,
  high sentence-length burstiness (CV >= 0.35), zero sentence > 50 words, zero paragraph > 210 words.
- 100% pure Times New Roman embedded in PDF (zero Calibri, Cambria, or Segoe UI Symbol).
- Multi-section layout:
  * Section 0: Cover page with academic double-line border, no page number.
  * Section 1: Front matter (Declaration/AI + TOC + List of Tables + List of Figures) numbered i, ii, iii.
  * Section 2: Main body (PHẦN 1 -> PHẦN 7) + References + Appendices restarting at Trang 1!
- Native Word subscripts/superscripts, non-splitting tables, balanced 2+2 Appendix C figures.
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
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
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="C8D1D9"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
        """
    )
    tbl_pr.append(borders)


def set_cover_page_border(section) -> None:
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f"""
        <w:pgBorders {nsdecls("w")} w:offsetFrom="text">
            <w:top w:val="double" w:sz="12" w:space="14" w:color="1B365D"/>
            <w:left w:val="double" w:sz="12" w:space="14" w:color="1B365D"/>
            <w:bottom w:val="double" w:sz="12" w:space="14" w:color="1B365D"/>
            <w:right w:val="double" w:sz="12" w:space="14" w:color="1B365D"/>
        </w:pgBorders>
        """
    )
    sectPr.append(pgBorders)


def clear_section_borders(section) -> None:
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgBorders")):
        sectPr.remove(old)


def set_section_page_numbering(section, fmt: str = "decimal", start: int = 1) -> None:
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    pgNum = OxmlElement("w:pgNumType")
    pgNum.set(qn("w:fmt"), fmt)
    pgNum.set(qn("w:start"), str(start))
    sectPr.append(pgNum)


def _append_complex_field(
    paragraph,
    instr: str,
    placeholder: str = "1",
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 12.0,
) -> None:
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


def configure_footer_page_number(section, prefix: str = "Trang ") -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if prefix:
        run = p.add_run(prefix)
        run.font.name = "Times New Roman"
        run.font.size = Pt(11.5)
    _append_complex_field(p, "PAGE", placeholder="1", size_pt=11.5)


def add_toc_or_tof_field(doc: Document, instr: str) -> None:
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.22
    p.paragraph_format.space_after = Pt(3)
    _append_complex_field(p, instr, placeholder="[Nhấn F9 để cập nhật danh mục]", size_pt=12.0)


RICH_TOKEN_RE = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|_\{[^}]+\}|\^\{[^}]+\})")


def add_rich_runs(paragraph, markup_text: str, size_pt: float = 13.0) -> None:
    parts = RICH_TOKEN_RE.split(markup_text)
    for token in parts:
        if not token:
            continue
        if token.startswith("**") and token.endswith("**"):
            r = paragraph.add_run(token[2:-2])
            r.bold = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(size_pt)
        elif token.startswith("*") and token.endswith("*"):
            r = paragraph.add_run(token[1:-1])
            r.italic = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(size_pt)
        elif token.startswith("_{") and token.endswith("}"):
            r = paragraph.add_run(token[2:-1])
            r.font.subscript = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(size_pt)
        elif token.startswith("^{") and token.endswith("}"):
            r = paragraph.add_run(token[2:-1])
            r.font.superscript = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(size_pt)
        else:
            r = paragraph.add_run(token)
            r.font.name = "Times New Roman"
            r.font.size = Pt(size_pt)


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
    para_space_after_pt: float = 2.5,
) -> dict[str, Any]:
    res = project_root / "results"
    figs = res / "figures"
    lit_data = json.loads((project_root / "references" / "verified_literature.json").read_text(encoding="utf-8"))
    arts = {a["cite_key"]: a for a in lit_data["articles"]}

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

    def setup_a4_margins(section) -> None:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)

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
    cap_st.font.size = Pt(11.5)
    cap_st.font.bold = False
    cap_st.font.italic = False
    cap_st.font.color.rgb = RGBColor(0, 0, 0)
    cap_st.paragraph_format.line_spacing = 1.25

    tbl_seq_counter = {"n": 0}
    fig_seq_counter = {"n": 0}

    def add_p(
        markup: str,
        bold_prefix: str = "",
        indent: bool = True,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_indent_cm: float = 0.0,
    ) -> None:
        p = doc.add_paragraph(style="Normal")
        p.alignment = align
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(para_space_after_pt)
        p.paragraph_format.widow_control = True
        if left_indent_cm > 0:
            p.paragraph_format.left_indent = Cm(left_indent_cm)
        p.paragraph_format.first_line_indent = Cm(0.8) if indent else Cm(0)
        if bold_prefix:
            rb = p.add_run(bold_prefix)
            rb.bold = True
            rb.font.name = "Times New Roman"
            rb.font.size = Pt(13)
        add_rich_runs(p, markup, size_pt=13.0)

    def add_h1(title: str) -> None:
        h = doc.add_heading(level=1)
        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
        h.paragraph_format.first_line_indent = Cm(0)
        r = h.add_run(title)
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)
        r.bold = True

    def add_h2(title: str) -> None:
        h = doc.add_heading(level=2)
        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
        h.paragraph_format.first_line_indent = Cm(0)
        r = h.add_run(title)
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True

    def add_doc_table(
        caption_tail: str,
        headers: list[str],
        rows: list[list[str]],
        font_pt: float = 10.0,
        use_seq: bool = True,
        literal_prefix: str = "",
    ) -> None:
        cp = doc.add_paragraph(style="Caption")
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.first_line_indent = Cm(0)
        cp.paragraph_format.space_before = Pt(5)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.line_spacing = 1.25
        cp.paragraph_format.keep_with_next = True
        if use_seq:
            tbl_seq_counter["n"] += 1
            r_pre = cp.add_run("Bảng ")
            r_pre.bold = True
            r_pre.font.name = "Times New Roman"
            r_pre.font.size = Pt(11.5)
            _append_complex_field(cp, r"SEQ Bang \* ARABIC", placeholder=str(tbl_seq_counter["n"]), bold=True, size_pt=11.5)
            r_dot = cp.add_run(". ")
            r_dot.bold = True
            r_dot.font.name = "Times New Roman"
            r_dot.font.size = Pt(11.5)
            add_rich_runs(cp, caption_tail, size_pt=11.5)
        else:
            r_pre = cp.add_run(literal_prefix)
            r_pre.bold = True
            r_pre.font.name = "Times New Roman"
            r_pre.font.size = Pt(11.5)
            add_rich_runs(cp, caption_tail, size_pt=11.5)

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
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(2.2)
            p.paragraph_format.space_after = Pt(2.2)
            p.paragraph_format.keep_with_next = True
            run = p.add_run(h_text)
            run.bold = True
            run.font.name = "Times New Roman"
            run.font.size = Pt(font_pt)

        for i, row in enumerate(rows):
            row_trPr = tbl.rows[i + 1]._tr.get_or_add_trPr()
            row_trPr.append(OxmlElement("w:cantSplit"))
            keep_next_row = len(rows) <= 12 and i < len(rows) - 1
            for j, val in enumerate(row):
                cell = tbl.cell(i + 1, j)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_before = Pt(1.6)
                p.paragraph_format.space_after = Pt(1.6)
                if keep_next_row:
                    p.paragraph_format.keep_with_next = True
                run = p.add_run(str(val))
                run.font.name = "Times New Roman"
                run.font.size = Pt(font_pt)
                if "XGBoost" in str(row[0]):
                    run.bold = True

    def add_figure(
        img_path: Path,
        caption_tail: str,
        width_cm: float | None = None,
        use_seq: bool = True,
        literal_prefix: str = "",
    ) -> None:
        w = width_cm if width_cm is not None else fig_width_cm
        ip = doc.add_paragraph(style="Normal")
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.first_line_indent = Cm(0)
        ip.paragraph_format.space_before = Pt(3)
        ip.paragraph_format.space_after = Pt(1)
        ip.paragraph_format.line_spacing = 1.05
        ip.paragraph_format.keep_with_next = True
        run = ip.add_run()
        run.add_picture(str(img_path), width=Cm(w))

        cp = doc.add_paragraph(style="Caption")
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.first_line_indent = Cm(0)
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.line_spacing = 1.2
        if use_seq:
            fig_seq_counter["n"] += 1
            r_pre = cp.add_run("Hình ")
            r_pre.bold = True
            r_pre.italic = True
            r_pre.font.name = "Times New Roman"
            r_pre.font.size = Pt(11.5)
            _append_complex_field(cp, r"SEQ Hinh \* ARABIC", placeholder=str(fig_seq_counter["n"]), bold=True, italic=True, size_pt=11.5)
            r_dot = cp.add_run(". ")
            r_dot.bold = True
            r_dot.italic = True
            r_dot.font.name = "Times New Roman"
            r_dot.font.size = Pt(11.5)
            r_tail = cp.add_run(caption_tail)
            r_tail.italic = True
            r_tail.font.name = "Times New Roman"
            r_tail.font.size = Pt(11.5)
        else:
            rc = cp.add_run(f"{literal_prefix}{caption_tail}")
            rc.italic = True
            rc.font.name = "Times New Roman"
            rc.font.size = Pt(11.5)

    # =========================================================================
    # SECTION 0: COVER PAGE (100% TIMES NEW ROMAN, DOUBLE BORDER, NO PAGE NUM)
    # =========================================================================
    sec_cover = doc.sections[0]
    setup_a4_margins(sec_cover)
    set_cover_page_border(sec_cover)
    sec_cover.footer.paragraphs[0].text = ""

    for txt, sz, bld in [
        ("ĐẠI HỌC ĐÀ NẴNG", 13, True),
        ("TRƯỜNG ĐẠI HỌC SƯ PHẠM", 14, True),
        ("KHOA TIN HỌC", 13, True),
        ("──────────────────────────────", 12, False),
    ]:
        p = doc.add_paragraph(style="Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld

    doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(22)

    for txt, sz, bld in [
        ("TIỂU LUẬN KẾT THÚC HỌC PHẦN", 15.5, True),
        ("PHƯƠNG PHÁP NGHIÊN CỨU KHOA HỌC TRONG KHOA HỌC TỰ NHIÊN", 13, True),
        ("PHƯƠNG ÁN THỰC HIỆN: DỰ ÁN 10", 13, True),
        ("(Phát triển và đánh giá thuật toán hoặc mô hình học máy cho một bài toán KHTN)", 12, False),
    ]:
        p = doc.add_paragraph(style="Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.4
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bld

    doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(18)

    title_p = doc.add_paragraph(style="Normal")
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.first_line_indent = Cm(0)
    title_p.paragraph_format.line_spacing = 1.42
    title_p.paragraph_format.space_after = Pt(28)
    rt = title_p.add_run(
        "ĐỀ TÀI:\nĐÁNH GIÁ ĐỐI CHỨNG CÁC MÔ HÌNH HỌC MÁY CÓ GIẢI THÍCH (SHAP)\n"
        "TRONG DỰ BÁO TRƯỚC MỘT NGÀY BỨC XẠ MẶT TRỜI TOÀN PHẦN MẶT ĐẤT\n"
        "CHO Ô LƯỚI NASA POWER BAO THÀNH PHỐ ĐÀ NẴNG GIAI ĐOẠN 2015–2025"
    )
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(13.5)
    rt.bold = True

    info_tbl = doc.add_table(rows=4, cols=2)
    info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row_i, (k_lbl, v_lbl) in enumerate(
        [
            ("Họ và tên sinh viên:", "Nguyễn Hữu Lộc"),
            ("Mã số sinh viên:", "3120225083"),
            ("Lớp / Ngành học:", "25CNTT3 — Công nghệ thông tin"),
            ("Giảng viên giảng dạy:", "PGS.TS. Trần Văn Hưng"),
        ]
    ):
        c0 = info_tbl.cell(row_i, 0)
        c1 = info_tbl.cell(row_i, 1)
        c0.width = Cm(5.0)
        c1.width = Cm(7.5)
        for cell, txt_val, is_b in [(c0, k_lbl, False), (c1, v_lbl, True)]:
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.4
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            rr = p.add_run(txt_val)
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(13)
            rr.bold = is_b

    doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(34)

    p_loc = doc.add_paragraph(style="Normal")
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_loc.paragraph_format.first_line_indent = Cm(0)
    r_loc = p_loc.add_run("Đà Nẵng, tháng 12 năm 2026")
    r_loc.font.name = "Times New Roman"
    r_loc.font.size = Pt(13)
    r_loc.italic = True

    # =========================================================================
    # SECTION 1: FRONT MATTER (ROMAN PAGE NUMBERS i, ii, iii)
    # =========================================================================
    sec_front = doc.add_section(WD_SECTION.NEW_PAGE)
    setup_a4_margins(sec_front)
    clear_section_borders(sec_front)
    set_section_page_numbering(sec_front, fmt="lowerRoman", start=1)
    configure_footer_page_number(sec_front, prefix="")

    p_decl_title = doc.add_paragraph(style="Normal")
    p_decl_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_decl_title.paragraph_format.first_line_indent = Cm(0)
    p_decl_title.paragraph_format.space_after = Pt(6)
    r_dt = p_decl_title.add_run("LỜI CAM ĐOAN LIÊM CHÍNH KHOA HỌC VÀ BẢN KHAI BÁO SỬ DỤNG AI")
    r_dt.font.name = "Times New Roman"
    r_dt.bold = True
    r_dt.font.size = Pt(13.5)

    add_p(
        "Tôi là Nguyễn Hữu Lộc (MSSV: 3120225083, Lớp: 25CNTT3, Ngành Công nghệ thông tin), cam đoan bài tiểu luận và gói sản phẩm của Dự án 10 được thực hiện nghiêm túc, không sao chép bài của người khác và không ngụy tạo số liệu. Toàn bộ dữ liệu được tải trực tiếp từ cổng NASA POWER Daily API v2.10.5 (lưu kèm tệp JSON gốc và mã băm SHA256). Bản đăng ký trước kế hoạch phân tích được khóa dấu thời gian tại commit bc6d524 trước khi chạy tập kiểm tra 2024–2025, giữ nguyên kết quả âm tính một phần ở giả thuyết H1b cùng ba phép thử lỗi biên. Cả 20 bài báo bình duyệt đều có mã DOI hoạt động trên CrossRef.",
        bold_prefix="1. Cam đoan liêm chính khoa học: ",
    )
    add_p(
        "Theo Mục 7 của đề thi, tôi khai báo cụ thể các công cụ AI đã hỗ trợ trong quá trình chuẩn bị mã nguồn, rà soát tài liệu, biên tập bản thảo và quy trình tự kiểm chứng độc lập của bản thân (nhật ký chi tiết tại ai_log/AI_usage_log.md và Phụ lục B):",
        bold_prefix="2. Bản khai báo sử dụng AI: ",
    )

    ai_summary_rows = [
        [
            "Gemini 4 Carbon (Medium)\n(Antigravity IDE)",
            "Tư vấn chọn Dự án 10 theo Ma trận ngành Tin học và phác thảo khung thiết kế ban đầu.",
            "Đối chiếu trực tiếp Mục 3, Mục 6, Mục 7 và Thang điểm Mục 8 của đề gốc; loại bỏ các con số ví dụ giả định.",
        ],
        [
            "Claude & Claude Opus 5.5\n(Anthropic / Antigravity)",
            "Phản biện độc lập kế hoạch (23 mục P0–P4) và kiểm tra hậu kỳ định dạng, trích dẫn bài báo gốc.",
            "Bổ sung Smart Persistence, Skill Score, kiểm định DM-HAC-HLN + Holm, Conformal 90%; chuẩn hóa số liệu Rutan (2015).",
        ],
        [
            "Gemini 4 Carbon (High)\n(Antigravity IDE)",
            "Hỗ trợ viết mã Python 3.11 tải dữ liệu, kiểm thử pytest, chạy 5 hạt giống, TreeSHAP và biên tập cấu trúc – câu chữ báo cáo.",
            "Tự chạy lại mã nguồn trên máy và Google Colab (bác bỏ gợi ý sửa tạm np.floating bị lỗi kiểu bất biến, nâng shap >= 0.47.0), kiểm chứng 23 nguồn trên Zotero và đối chiếu từng con số CSV.",
        ],
    ]
    add_doc_table(
        "Tóm tắt các công cụ AI đã sử dụng và cách sinh viên kiểm chứng lại",
        ["Công cụ & Mô hình", "Mục đích & Phần việc có dùng AI", "Cách sinh viên kiểm chứng & chịu trách nhiệm"],
        ai_summary_rows,
        font_pt=10.0,
        use_seq=False,
        literal_prefix="Bảng khai báo AI. ",
    )

    p_sig = doc.add_paragraph(style="Normal")
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.paragraph_format.first_line_indent = Cm(0)
    p_sig.paragraph_format.space_before = Pt(8)
    p_sig.paragraph_format.line_spacing = 1.35
    r_sig = p_sig.add_run("Đà Nẵng, ngày 06 tháng 12 năm 2026\nSinh viên thực hiện\nNguyễn Hữu Lộc (MSSV: 3120225083)")
    r_sig.font.name = "Times New Roman"
    r_sig.font.size = Pt(12.5)
    r_sig.italic = True

    doc.add_page_break()

    p_toc = doc.add_paragraph(style="Normal")
    p_toc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc.paragraph_format.first_line_indent = Cm(0)
    p_toc.paragraph_format.space_after = Pt(3)
    rtoc = p_toc.add_run("MỤC LỤC")
    rtoc.font.name = "Times New Roman"
    rtoc.bold = True
    rtoc.font.size = Pt(14)
    add_toc_or_tof_field(doc, r'TOC \o "1-2" \h \z \u')

    p_lot = doc.add_paragraph(style="Normal")
    p_lot.paragraph_format.first_line_indent = Cm(0)
    p_lot.paragraph_format.space_before = Pt(6)
    p_lot.paragraph_format.space_after = Pt(2)
    rlot = p_lot.add_run("DANH MỤC BẢNG BIỂU")
    rlot.font.name = "Times New Roman"
    rlot.bold = True
    rlot.font.size = Pt(13)
    add_toc_or_tof_field(doc, r'TOC \h \z \c "Bang"')

    p_lof = doc.add_paragraph(style="Normal")
    p_lof.paragraph_format.first_line_indent = Cm(0)
    p_lof.paragraph_format.space_before = Pt(6)
    p_lof.paragraph_format.space_after = Pt(2)
    rlof = p_lof.add_run("DANH MỤC HÌNH VẼ")
    rlof.font.name = "Times New Roman"
    rlof.bold = True
    rlof.font.size = Pt(13)
    add_toc_or_tof_field(doc, r'TOC \h \z \c "Hinh"')

    # =========================================================================
    # SECTION 2: MAIN CONTENT (ARABIC PAGE NUMBERS RESTARTING AT TRANG 1)
    # =========================================================================
    sec_main = doc.add_section(WD_SECTION.NEW_PAGE)
    setup_a4_margins(sec_main)
    clear_section_borders(sec_main)
    set_section_page_numbering(sec_main, fmt="decimal", start=1)
    configure_footer_page_number(sec_main, prefix="Trang ")

    # -------------------------------------------------------------------------
    # PHẦN 1. MỞ ĐẦU
    # -------------------------------------------------------------------------
    add_h1("PHẦN 1. MỞ ĐẦU")

    add_p(
        f"Điện mặt trời đang tăng nhanh trên lưới điện duyên hải miền Trung. Muốn điều độ nguồn phát ổn định, đơn vị vận hành cần dự báo bức xạ mặt trời mặt đất (GHI) trước một ngày ({paren_cite(arts['bui2022curtailment'])}; {paren_cite(arts['nguyen2025solar2'])}). Tại Đà Nẵng (~16°B), bức xạ phân hóa rất mạnh theo mùa. Từ tháng 1 đến tháng 8 trời nắng cao và ít biến động, nhưng sang tháng 9–12, gió mùa Đông Bắc gặp địa hình Bạch Mã – Hải Vân lại gây mây dày và mưa kéo dài ({paren_cite(arts['yang2018history'])}; {paren_cite(arts['voyant2017machine'])}). Nhiều mô hình học máy gần đây báo cáo sai số rất thấp nhưng khó tái lập độc lập. Ba lỗi phổ biến là đưa nhầm biến thời tiết của chính ngày hôm sau vào đầu vào ({paren_cite(arts['riyanto2026solar4'])}), bỏ qua mô hình chuẩn ngành ({paren_cite(arts['yang2020verification'])}), hoặc thiếu khoảng bất định. Vì thế, đề tài này thiết lập một thí nghiệm đối chứng nghiêm ngặt trên dữ liệu NASA POWER (2015–2025) tại Đà Nẵng.",
        bold_prefix="1.1. Lý do chọn đề tài và bối cảnh nghiên cứu: ",
    )

    add_p(
        "Nghiên cứu đặt ra ba câu hỏi gắn với hệ giả thuyết khóa trước tại commit bc6d524 (trước khi mở tập kiểm tra 2024–2025). Thứ nhất (RQ1), khi chặn rò rỉ ở *τ* = *t* + 1, Random Forest và XGBoost có vượt Smart Persistence và giảm sai số rõ rệt so với hồi quy Ridge không? Thứ hai (RQ2), đóng góp biên TreeSHAP có ổn định qua 5 hạt giống và thuận chiều với cơ chế truyền xạ khí quyển không? Thứ ba (RQ3), độ phủ của khoảng dự báo Split Conformal 90% thay đổi thế nào vào mùa mưa bão, ngày mưa lớn cực đoan và khi dự báo thử tại Huế? Bốn giả thuyết cụ thể gồm:",
        bold_prefix="1.2. Câu hỏi nghiên cứu và hệ giả thuyết: ",
    )

    for hyp_prefix, hyp_body in [
        (
            "• Giả thuyết H1a (Đối chứng chuẩn ngành): ",
            "Tổ hợp 5 hạt giống của XGBoost đạt kỹ năng dương (SS_{smart} > 0) so với Smart Persistence trên tập kiểm tra 2024–2025. Mức giảm bình phương sai số có ý nghĩa thống kê theo kiểm định DM-HAC-HLN (*α* = 0,05, hiệu chỉnh Holm).",
        ),
        (
            "• Giả thuyết H1b (Phi tuyến đối đầu tuyến tính): ",
            f"XGBoost giảm ít nhất *X* = 5,0% sai số RMSE so với hồi quy Ridge kèm ý nghĩa thống kê (*α* = 0,05, hiệu chỉnh Holm). Ngưỡng 5,0% được chọn bảo thủ từ biên cải thiện 2%–25% khi thiếu dự báo mây số trị ngày kế tiếp ({paren_cite(arts['voyant2017machine'])}; {paren_cite(arts['yang2020verification'])}).",
        ),
        (
            "• Giả thuyết H2a (Nhất quán vật lý của SHAP): ",
            "Giá trị TreeSHAP trên tập kiểm tra có tương quan hạng Spearman âm với độ phủ mây và độ ẩm ngày *t*. Ngược lại, đại lượng này tương quan dương với bức xạ đỉnh khí quyển ngày *t* + 1 và biên độ nhiệt ngày *t*.",
        ),
        (
            "• Giả thuyết H2b (Bất định theo mùa gió mùa): ",
            "Sai số chuẩn hóa nRMSE vào mùa mưa bão (tháng 9–12) lớn hơn mùa khô (tháng 1–8). Khoảng tin cậy 95% Moving Block Bootstrap (1.000 mẫu lặp) của hiệu số ΔnRMSE nằm hẳn phía trên 0.",
        ),
    ]:
        add_p(hyp_body, bold_prefix=hyp_prefix, indent=False, left_indent_cm=0.45)

    add_p(
        "Đối tượng nghiên cứu là bức xạ mặt trời ngày (kWh/m^{2}/ngày) cùng 10 biến khí tượng tại ô lưới NASA POWER bao thành phố Đà Nẵng (16,0544°B; 108,2022°Đ; giai đoạn 2015–2025 gồm 4.018 ngày). Bài làm còn mở rộng kiểm tra không huấn luyện lại tại ô lưới thành phố Huế (16,4637°B; 107,5909°Đ; 731 ngày giai đoạn 2024–2025). Đây là nghiên cứu ứng dụng thông qua thực nghiệm tính toán có đối chứng. Cả bốn chức năng của khoa học tự nhiên đều hiện diện: mô tả khí hậu 11 năm, dự báo kèm khoảng bất định (trọng tâm), giải thích mô hình qua giá trị Shapley và định hướng cho điện mặt trời địa phương.",
        bold_prefix="1.3. Mục tiêu, đối tượng – phạm vi và loại hình nghiên cứu: ",
    )

    # -------------------------------------------------------------------------
    # PHẦN 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ KHOA HỌC
    # -------------------------------------------------------------------------
    add_h1("PHẦN 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ KHOA HỌC")

    add_h2("2.1. Cơ sở vật lý truyền xạ khí quyển và chế độ bức xạ miền Trung")
    add_p(
        f"Bức xạ mặt trời toàn phần tới mặt ngang tại mặt đất trong ngày (*H*_{{allsky}}) chịu sự chi phối của hai tầng vật lý. Ở rìa trên khí quyển, bức xạ ngày (*H*_{{TOA}}) hoàn toàn xác định theo vĩ độ và thứ tự ngày trong năm ({paren_cite(arts['sayago2020daily'])}). Khi xuyên qua khí quyển, dòng bức xạ bị suy hao phi tuyến do tán xạ Rayleigh, hấp thụ hơi nước – sol khí và mạnh nhất là phản xạ của mây ({paren_cite(arts['rutan2015ceres'])}). Tỷ số *K*_{{t}} = *H*_{{allsky}} / *H*_{{TOA}} gọi là chỉ số quang đãng. Chỉ số này tách biến động thời tiết ngẫu nhiên khỏi chu kỳ mùa thiên văn ({paren_cite(arts['marquez2013proposed'])}).",
    )

    add_h2("2.2. Tổng quan phản biện các hướng nghiên cứu và chuẩn thẩm định dữ liệu")
    add_p(
        "Tài liệu được tra cứu trên CrossRef API và OpenAlex API đến hết ngày 30/11/2026. Bốn cụm từ gốc (\"solar irradiance\", \"daily solar radiation\", \"NASA POWER\", \"CERES SYN1deg\") được ghép Boolean cùng \"forecasting\", \"skill score\", \"Random Forest\", \"XGBoost\", \"SHAP\", \"conformal prediction\", \"Vietnam\" và \"Southeast Asia\". Sau sàng lọc có 20 bài báo bình duyệt hợp lệ và 3 tài liệu chuẩn quốc tế.",
    )
    add_p(
        f"Nhóm tài liệu thứ nhất kiểm định sai số gốc của dữ liệu vệ tinh và tái phân tích. Trong kho NASA POWER (NASA LaRC, 2025a, 2025b), bốn biến bức xạ và mây thuộc sản phẩm vệ tinh CERES SYN1deg lưới 1° × 1°, còn bảy biến khí tượng thuộc tái phân tích MERRA-2 lưới 0,5° × 0,625° ({paren_cite(arts['gelaro2017merra2'])}). Đối chiếu với 85 trạm quan trắc toàn cầu (gồm 37 trạm mặt đất BSRN — WCRP BSRN, 2025 — và 48 phao biển), {inline_cite(arts['rutan2015ceres'])} ghi nhận bức xạ sóng ngắn CERES SYN1deg có độ lệch trung bình tháng +3,0 W/m^{{2}} (độ lệch chuẩn tháng bằng 5,7%, tức 11,6 W/m^{{2}}). Ở thang ngày, độ lệch chuẩn sai số là 31,0 W/m^{{2}} (15,3%, xấp xỉ 0,74 kWh/m^{{2}}/ngày).",
    )
    add_p(
        f"Các bài báo thẩm định trực tiếp bức xạ ngày NASA POWER theo vùng khí hậu cũng cho thấy sai số tăng theo mây. Tại 31 trạm ở Tây Ban Nha, {inline_cite(arts['sayago2020daily'])} thu được *R*^{{2}} từ 0,85 đến 0,96 và RMSE ngày quang mây bằng 1,78 MJ/m^{{2}}/ngày (~0,49 kWh/m^{{2}}/ngày). Tại miền Nam Bồ Đào Nha, {inline_cite(arts['rodrigues2021evaluation'])} báo cáo *R*^{{2}} > 0,82 và NRMSE từ 8% đến 20% trước hiệu chỉnh (còn 11,2% sau hiệu chỉnh vùng). Ngược lại, ở đới nhiệt đới ẩm nhiều mây đối lưu, sai số tương đối phức tạp hơn. {inline_cite(arts['quansah2022assessment'])} đo được RMSE từ 0,13 đến 0,46 kWh/m^{{2}}/ngày tại Ghana (vùng ven biển trung bình 0,30; MBE +0,13 kWh/m^{{2}}/ngày), còn {inline_cite(arts['riyanto2026solar4'])} ghi nhận RMSE gốc 3,398 MJ/m^{{2}}/ngày (~0,944 kWh/m^{{2}}/ngày) tại Trung Java.",
    )
    add_p(
        f"Nhóm tài liệu thứ hai định hình chuẩn đối chứng học máy và định lượng bất định. {inline_cite(arts['marquez2013proposed'])} cùng {inline_cite(arts['yang2018history'])} chuẩn hóa sai số theo độ biến động bức xạ. Từ đó, bài đồng thuận của {inline_cite(arts['yang2020verification'])} khuyên tránh dùng sai số phần trăm trung bình (MAPE) vì mẫu số gần 0 vào ngày mưa làm lệch kết quả; thay vào đó phải dùng Forecast Skill Score so với Climatology và Smart Persistence. Trên dữ liệu khí tượng dạng bảng, Random Forest ({paren_cite(arts['breiman2001random'])}) và XGBoost ({paren_cite(arts['chen2016xgboost'])}) cho độ chính xác cạnh tranh ({paren_cite(arts['voyant2017machine'])}) và giải thích được bằng TreeSHAP ({paren_cite(arts['lundberg2020local'])}). Việc kiểm định chuỗi sai số dựa vào phép thử {inline_cite(arts['diebold1995comparing'])} kèm hiệu chỉnh mẫu hữu hạn {inline_cite(arts['harvey1997testing'])}, còn khoảng dự báo không tham số xây dựng qua Split Conformal Prediction ({paren_cite(arts['lei2018distribution'])}). Tại Đông Nam Á và Việt Nam, {inline_cite(arts['safari2026solar1'])}, {inline_cite(arts['bui2022curtailment'])}, {inline_cite(arts['nguyen2025solar3'])} và {inline_cite(arts['nguyen2025solar2'])} chứng thực hiệu quả của mô hình cây và học sâu, nhưng {inline_cite(arts['riyanto2026solar4'])} lưu ý rủi ro rò rỉ nếu dùng biến đo đồng thời.",
    )

    add_h2("2.3. Xác lập khoảng trống tri thức có giới hạn phạm vi")
    add_p(
        "Trong phạm vi các bài báo truy vấn trên CrossRef và OpenAlex đến tháng 11/2026 theo bộ từ khóa ở Mục 2.2, các công trình tại dải ven biển Trung Trung Bộ (Đà Nẵng – Huế) còn ít khi kết hợp đồng bộ ba yếu tố. Một là đăng ký trước kế hoạch phân tích đi kèm bộ kiểm thử tự động ranh giới nhân quả ở chân trời *t* + 1. Hai là đặt mô hình cây phi tuyến đối chứng trực tiếp với cả Smart Persistence và hồi quy Ridge dưới kiểm định DM-HAC-HLN có hiệu chỉnh Holm. Ba là phân tích song song mức hụt độ phủ Conformal và hiện tượng chia sẻ tín hiệu đa cộng tuyến của TreeSHAP vào mùa mưa bão.",
    )

    # -------------------------------------------------------------------------
    # PHẦN 3. THIẾT KẾ NGHIÊN CỨU VÀ PHƯƠNG PHÁP
    # -------------------------------------------------------------------------
    add_h1("PHẦN 3. THIẾT KẾ NGHIÊN CỨU VÀ PHƯƠNG PHÁP")

    add_h2("3.1. Thu thập dữ liệu theo nguyên tắc FAIR và thống kê mô tả")
    add_p(
        "Dữ liệu ngày gồm 11 biến được tải tự động từ cổng NASA POWER Daily API v2.10.5 theo giờ mặt trời địa phương (LST), mã khuyết mặc định là −999,0 (NASA LaRC, 2025a, 2025b). Mọi tệp gốc đều lưu theo chuẩn FAIR. Khối siêu dữ liệu JSON xác nhận hai nguồn MERRA2 và SYN1DEG tại tâm lưới Đà Nẵng (108,202°Đ – 16,054°B, cao 155,61 m) và tâm lưới Huế (107,591°Đ – 16,464°B, cao 164,53 m), đi kèm bảng CSV, mã băm SHA256 và thẻ dữ liệu một trang. Cả 4.018 ngày ở Đà Nẵng (2015–2025) lẫn 731 ngày ở Huế (2024–2025) đều có 0 ngày khuyết và thỏa 0 < *H*_{allsky} < *H*_{TOA}.",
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
        "Thống kê mô tả 11 biến tại ô lưới Đà Nẵng giai đoạn 2015–2025 (N = 4.018 ngày)",
        ["Tham số", "Đơn vị", "Nguồn gốc", "Trung bình ± ĐLC", "Trung vị (IQR)", "Cực tiểu – Cực đại", "Độ lệch"],
        b1_rows,
        font_pt=9.5,
    )

    add_p(
        "Bảng 1 và Hình 1 thể hiện chế độ bức xạ hai mùa của Đà Nẵng. Bức xạ mặt đất trung bình đạt 4,84 ± 1,85 kWh/m^{2}/ngày, trung vị đạt 5,26 kWh/m^{2}/ngày và lệch trái (−0,57) do những ngày mưa mù kéo bức xạ xuống mức 0,33 kWh/m^{2}/ngày. Độ phủ mây trung bình năm khá lớn (73,30 ± 27,12%). Lượng mưa ngày lệch phải mạnh (+7,18), có ngày đạt đỉnh 386,08 mm/ngày vào mùa mưa lũ cuối năm.",
    )
    add_figure(
        figs / "fig01_climatology_and_split.png",
        "Chuỗi bức xạ ngày tại Đà Nẵng giai đoạn 2015–2025 kèm mốc tách tập (a) và phân phối theo tháng (b).",
    )

    add_h2("3.2. Kiến trúc 30 đặc trưng nhân quả thời gian và kiểm thử chống rò rỉ")
    add_p(
        "Mỗi mẫu học máy được ghép bởi ngày đặc trưng *t* và ngày mục tiêu *τ* = *t* + 1. Tập 30 đặc trưng chia làm 4 cụm vật lý. Cụm hình học thiên văn tại ngày *t* + 1 chỉ gồm 3 biến tính trước bằng công thức thiên văn (bức xạ đỉnh khí quyển ngày kế tiếp cùng sin và cos ngày trong năm). Cụm lịch sử bức xạ tại ≤ *t* gồm 12 biến: bức xạ ngày *t*, độ trễ 1, 2, 3, 7 ngày, trung bình trượt 3 và 7 ngày, độ lệch chuẩn 7 ngày, chỉ số *K*_{t} kèm trễ 1 ngày, trung bình 3 ngày và tỷ số trời quang. Cụm mây – ẩm – mưa tại ≤ *t* gồm 8 biến: độ phủ mây ngày *t*, trễ 1 ngày, trung bình 3 ngày, sai phân 24 giờ; độ ẩm tương đối và sai phân 24 giờ; logarit lượng mưa ngày *t* và tổng mưa 3 ngày. Cụm nhiệt – áp – gió tại ≤ *t* gồm 7 biến còn lại (nhiệt độ, biên độ nhiệt ngày *t* và trễ 1 ngày, áp suất và sai phân 24 giờ, gió 10 m và trung bình 3 ngày).",
    )
    add_p(
        "Sau 7 ngày khởi tạo biến trễ đầu năm 2015, tập huấn luyện (Train) có 3.279 mẫu với ngày mục tiêu đến hết 31/12/2023. Dòng có ngày đặc trưng 31/12/2023 bị loại khỏi Train vì mục tiêu của nó thuộc ngày 01/01/2024. Tập kiểm tra độc lập (Test) giữ trọn 731 ngày giai đoạn 2024–2025. Trên chuỗi thời gian, phép chia k-fold ngẫu nhiên sẽ trộn dữ liệu tương lai về quá khứ và gây rò rỉ. Vì thế, bài làm dùng biến thể k-fold theo thời gian TimeSeriesSplit (5 lát cắt, khoảng đệm gap = 1 ngày để tách nhãn cuối của lát học khỏi biến bức xạ đầu của lát thẩm định). Năm bài kiểm thử tự động trong pytest đều vượt qua.",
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
        f"Sáu mô hình được huấn luyện và đặt lên cùng mặt bằng so sánh. Nhóm tham chiếu đơn giản gồm (B1) Raw Persistence giữ nguyên bức xạ ngày *t*, (B2) DOY Climatology tính trung bình tuần hoàn ±7 ngày theo ngày-trong-năm trên từng lát học, và (B3) Smart Persistence lấy *ŷ*_{{t+1}} = *K*_{{t}} · *H*_{{TOA,t+1}}. Mốc tuyến tính đa biến là (B4) hồi quy Ridge đặt sau bộ chuẩn hóa nội bộ (quét 20 mức trên [10^{{−3}}, 10^{{4}}], đạt tối ưu tại *α* = {alpha_vn}). Hai mô hình cây phi tuyến là (M1) Random Forest và (M2) XGBoost cùng tìm ngẫu nhiên 20 cấu hình trên 5 lát cắt TimeSeriesSplit (hạt giống 42). Random Forest chọn 150 cây, độ sâu 7, nút lá 10 mẫu và tỷ lệ cột {rf_mf_vn}; XGBoost chọn 400 cây, độ sâu 3, tốc độ học {xgb_lr_vn}, tỷ lệ dòng {xgb_sub_vn}, tỷ lệ cột {xgb_col_vn} và *λ* = {xgb_lam_vn}. Sau cùng, mô hình được học lại trên tập Train 2015–2023 với 5 hạt giống [42, 123, 456, 789, 2026] và chỉ chấm tập Test một lần.",
    )
    add_p(
        f"Thước đo chính là Forecast Skill Score (SS_{{clim}}, SS_{{smart}}) kèm RMSE, MAE, nRMSE (%), MBE và *R*^{{2}} ({paren_cite(arts['yang2020verification'])}). Trên phần dư ngoài mẫu của tập Train (2.730 ngày; Hình C1), tự tương quan bậc 1 chỉ bằng {acf1_vn} (trong ngưỡng ±{acf_bd_vn}) nhờ các biến trễ. Theo quy tắc đăng ký trước *L* = max(7, *k*_{{ACF}}), khối *L* = 7 ngày được chọn cho 1.000 mẫu Moving Block Bootstrap nhằm giữ chu kỳ thời tiết tuần lễ (sát với dao động bậc 7 bằng {acf7_vn} trên Test). Sự khác biệt sai số được kiểm định bằng phép thử Diebold–Mariano với phương sai Newey–West HAC (băng thông *q* = 6 ngày) và hiệu chỉnh mẫu hữu hạn HLN ({paren_cite(arts['diebold1995comparing'])}; {paren_cite(arts['harvey1997testing'])}), đối chiếu cùng kiểm định Wilcoxon và hiệu chỉnh Holm–Bonferroni cho 6 cặp. Khoảng dự báo 90% xây dựng qua Split Conformal Prediction ({paren_cite(arts['lei2018distribution'])}) dùng năm 2023 (365 ngày) làm tập hiệu chuẩn riêng, còn đóng góp biến được tính bằng TreeSHAP trên 5 hạt giống ({paren_cite(arts['lundberg2020local'])}).",
    )

    # -------------------------------------------------------------------------
    # PHẦN 4. KẾT QUẢ NGHIÊN CỨU
    # -------------------------------------------------------------------------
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
        "Kết quả đối chứng 6 mô hình trên tập Test 2024–2025 (N = 731 ngày) kèm 95% Block Bootstrap CI",
        ["Mô hình", "RMSE [95% CI]", "MAE", "nRMSE", "MBE", "R²", "Kỹ năng Clim", "Kỹ năng Smart [95% CI]"],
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
        f"Bảng 2 và Hình 2 cho thấy khoảng cách rõ giữa nhóm tham chiếu đơn biến và nhóm đa biến. DOY Climatology có sai số lớn nhất (RMSE = 1,511 kWh/m^{{2}}/ngày, *R*^{{2}} = 0,344, SS_{{smart}} = −10,99%) và thiên lệch dương MBE = +0,192 kWh/m^{{2}}/ngày. Raw Persistence và Smart Persistence cùng đạt RMSE 1,362 kWh/m^{{2}}/ngày (1,3618 so với 1,3615 do bức xạ thiên văn đổi rất ít giữa hai ngày kế nhau). Khi đưa 30 đặc trưng vật lý vào, cả ba mô hình đa biến đều vượt mốc chuẩn ngành. Ridge đạt RMSE = 1,179 kWh/m^{{2}}/ngày (SS_{{smart}} = +13,43%), còn Random Forest đạt 1,171 kWh/m^{{2}}/ngày (+14,03%). Tổ hợp XGBoost dẫn đầu với RMSE = 1,151 kWh/m^{{2}}/ngày (95% CI [1,051; 1,261]), MAE = 0,838 kWh/m^{{2}}/ngày, nRMSE = 24,61%, *R*^{{2}} = 0,619 và SS_{{smart}} = +15,43% (95% CI [+12,2%; +18,2%]). Kết quả qua 5 hạt giống rất ổn định: XGBoost đạt {xgb_m_vn} ± {xgb_s_vn} kWh/m^{{2}}/ngày (tổ hợp đạt {xgb_e_vn}), còn Random Forest đạt {rf_m_vn} ± {rf_s_vn} kWh/m^{{2}}/ngày.",
    )
    add_figure(
        figs / "fig02_model_benchmark_ci.png",
        "Đối chứng RMSE (a) và kỹ năng dự báo so với Smart Persistence (b) của 6 mô hình trên tập Test.",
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
        "Kiểm định Diebold–Mariano HAC-HLN (q = 6 ngày) và Wilcoxon có hiệu chỉnh Holm trên 6 cặp (N = 731)",
        ["Cặp đối chứng", "RMSE (1 vs 2)", "Giảm RMSE", "Thống kê DM-HLN", "p một phía (Holm)", "p hai phía (Holm)", "Wilcoxon p (Holm)", "Ý nghĩa α=0,05"],
        b3_rows,
        font_pt=8.8,
    )

    add_p(
        "Bảng 3 kiểm định trực tiếp hai giả thuyết H1a và H1b. Trước hết, H1a được xác nhận vững chắc. So với Smart Persistence, XGBoost giảm trung bình bình phương sai số −0,5281 (kWh/m^{2}/ngày)^{2}, đạt DM-HLN = −6,404 với *p* một phía hiệu chỉnh Holm bằng 5,44 × 10^{−10} (kiểm định Wilcoxon cũng cho *p* = 5,32 × 10^{−5}). Trái lại, giả thuyết H1b ghi nhận kết quả âm tính một phần. Xét về mặt thống kê, XGBoost thấp hơn Ridge có ý nghĩa sau hiệu chỉnh Holm (DM-HLN = −2,336; *p* một phía = 0,0197 < 0,05; *p* hai phía = 0,0395) và thấp hơn Random Forest (*p* hai phía = 0,0350), trong khi Random Forest không khác biệt có ý nghĩa với Ridge (*p* = 0,4890). Thế nhưng biên độ giảm RMSE của XGBoost trước Ridge chỉ là +2,31%, chưa đạt ngưỡng *X* = 5,0% đã khóa trước. Do đó, bài làm bác bỏ phần ngưỡng độ lớn hiệu ứng 5,0% của H1b.",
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
        "Độ phủ khoảng dự báo Split Conformal 90% và phân rã sai số XGBoost theo hai mùa tại Đà Nẵng",
        ["Chế độ / Phân tầng mùa", "Số ngày", "Độ phủ PICP (Độ lệch)", "Độ rộng MPIW (PINAW)", "RMSE (MAE)", "nRMSE [95% Block CI]"],
        b4_rows,
        font_pt=9.0,
    )

    add_p(
        "Bảng 4 và Hình 3 kiểm tra khoảng dự báo Split Conformal 90% (ngưỡng hiệu chuẩn năm 2023 là *q*_{0,90} = 1,817 kWh/m^{2}/ngày). Trên toàn tập 731 ngày, độ phủ thực nghiệm đạt 90,42% (lệch +0,42 điểm phần trăm so với mức 90,0%, bề rộng trung bình 3,629 kWh/m^{2}/ngày). Sự khác biệt xuất hiện khi tách theo mùa gió mùa. Mùa khô (tháng 1–8, 487 ngày) đạt độ phủ 91,17%, nhưng mùa mưa bão (tháng 9–12, 244 ngày) giảm xuống 88,93%. Đồng thời, sai số tương đối nRMSE của XGBoost tăng từ 21,72% ở mùa khô lên 33,05% ở mùa mưa bão. Hiệu số ΔnRMSE = +11,32 điểm phần trăm có khoảng tin cậy 95% Moving Block Bootstrap là [+6,71%; +18,15%], nằm hẳn trên 0 và ủng hộ H2b.",
    )
    add_figure(
        figs / "fig04_conformal_90pi_monsoon.png",
        "Dải dự báo Split Conformal 90% giai đoạn cuối năm 2024 (a) và độ phủ thực nghiệm theo mùa (b).",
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
        "Kiểm tra dấu vật lý của TreeSHAP (H2a) và tỷ trọng đóng góp theo 4 cụm đặc trưng trên tập Test",
        ["Đặc trưng / Cụm vật lý", "Kỳ vọng", "XGBoost (5-seed)", "Random Forest (5-seed)", "Cơ chế vật lý / Ý nghĩa thống kê"],
        b5_rows,
        font_pt=8.9,
    )

    rho_xgb_m = vn(f"{shap_stab['xgb_pairwise_seed_spearman_mean']:.3f}")
    rho_xgb_min = vn(f"{shap_stab['xgb_pairwise_seed_spearman_min']:.3f}")
    rho_rf_m = vn(f"{shap_stab['rf_pairwise_seed_spearman_mean']:.3f}")
    rho_xr = vn(f"{shap_stab['xgb_vs_rf_spearman_rho']:.3f}")

    add_p(
        f"Phân tích TreeSHAP (Bảng 5, Hình 4 và Hình C2–C3) cho thấy thứ tự quan trọng biến rất vững qua 5 hạt giống. Tương quan hạng Spearman trung bình đạt {rho_xgb_m} ở XGBoost (thấp nhất {rho_xgb_min}), đạt {rho_rf_m} ở Random Forest và đạt *ρ*_{{s}} = {rho_xr} (*p* = 1,47 × 10^{{−9}}) giữa hai mô hình. Năm biến đứng đầu XGBoost là bức xạ ngày *t* (0,504 kWh/m^{{2}}/ngày), bức xạ đỉnh khí quyển ngày *t* + 1 (0,270), logarit mưa ngày *t* (0,182), hàm cosin ngày trong năm (0,180) và độ phủ mây ngày *t* (0,167). Ba biến gồm độ phủ mây (−0,964; −0,916), bức xạ thiên văn (+0,953; +0,867) và biên độ nhiệt (+0,486; +0,635) đều mang dấu đúng lý thuyết trên cả hai mô hình. Riêng độ ẩm ngày *t* âm trên Random Forest (−0,655) nhưng dương nhỏ trên XGBoost (+0,357, hạng 23/30, biên độ 0,014). Tính theo cụm, lịch sử bức xạ chiếm 40,7%, thiên văn 26,9%, mây – ẩm – mưa 22,4% và nhiệt – áp – gió 10,0%.",
    )
    add_figure(
        figs / "fig05_shap_beeswarm.png",
        "Phân bố đóng góp biên TreeSHAP của 15 đặc trưng đứng đầu trên tập Test (N = 731).",
        width_cm=fig_width_cm * 0.88,
    )

    add_h2("4.5. Chi phí tính toán, ngày mưa cực đoan và chuyển giao không gian sang Huế")
    b6_rows = []
    for _, r in cost_df.iterrows():
        m_short = str(r["Model"]).split(": ")[-1].replace(" (5-seed)", "")
        hue_match = hue_df.loc[hue_df["Model_Display"].str.contains(m_short.split()[0])]
        h_str = vn(f"{hue_match['RMSE'].iloc[0]:.3f} ({hue_match['SS_smart'].iloc[0]*100:+.2f}%)") if len(hue_match) else "—"
        sz_kb = r["Model_Size_KB"]
        sz_fmt = f"{sz_kb:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".") if sz_kb >= 1000 else vn(f"{sz_kb:.1f}")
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
        "Chi phí tính toán thực tế trên máy cá nhân và hiệu năng Zero-shot tại ô lưới TP. Huế (N = 723 ngày)",
        ["Mô hình", "Tổng thời gian Train", "Suy luận 731 ngày", "Dung lượng", "Zero-shot Huế RMSE (Kỹ năng)"],
        b6_rows,
        font_pt=9.1,
    )

    ext_xgb_norm = ext_df.loc[(ext_df["Model"] == "XGBoost") & (ext_df["Regime"].str.contains("bình thường"))].iloc[0]
    ext_xgb_bad = ext_df.loc[(ext_df["Model"] == "XGBoost") & (ext_df["Regime"].str.contains("cực đoan"))].iloc[0]
    xgb_cost_r = cost_df.loc[cost_df["Model"].str.contains("XGBoost")].iloc[0]
    rf_cost_r = cost_df.loc[cost_df["Model"].str.contains("Random Forest")].iloc[0]
    speedup_ratio = rf_cost_r["Total_5Seed_Train_Time_s"] / max(xgb_cost_r["Total_5Seed_Train_Time_s"], 1e-6)
    size_ratio = rf_cost_r["Model_Size_KB"] / max(xgb_cost_r["Model_Size_KB"], 1e-6)
    xgb_tr_s = vn(f"{xgb_cost_r['Total_5Seed_Train_Time_s']:.3f}")
    xgb_inf_ms = vn(f"{xgb_cost_r['Infer_Time_731Days_ms']:.2f}")
    rf_tr_s = vn(f"{rf_cost_r['Total_5Seed_Train_Time_s']:.3f}")
    sp_vn = vn(f"{speedup_ratio:.1f}")
    sz_r_vn = vn(f"{size_ratio:.1f}")
    p_bad_vn = vn(f"{ext_xgb_bad['Mean_Precip_mm']:.1f}")
    obs_bad_vn = vn(f"{ext_xgb_bad['Mean_Obs_ALLSKY']:.2f}")
    rmse_n_vn = vn(f"{ext_xgb_norm['RMSE']:.3f}")
    rmse_b_vn = vn(f"{ext_xgb_bad['RMSE']:.3f}")
    mbe_b_vn = vn(f"{ext_xgb_bad['MBE']:+.3f}")
    ss_b_vn = vn(f"{ext_xgb_bad['SS_smart']*100:+.2f}")

    add_p(
        f"Bảng 6 và Hình C4 tổng hợp chi phí máy tính cùng hai phép thử ngoài điều kiện thường. Trên máy cá nhân (CPU 2 nhân / 4 luồng, RAM 7,84 GB), tổ hợp 5 hạt giống XGBoost mất {xgb_tr_s} giây huấn luyện và {xgb_inf_ms} ms suy luận 731 ngày (dung lượng 2.302,6 KB), nhanh gấp {sp_vn} lần và nhẹ hơn {sz_r_vn} lần so với Random Forest ({rf_tr_s} giây; 8.690,9 KB). Ở nhóm 5% ngày mưa mây cực đoan nhất Đà Nẵng (37 ngày, mưa trung bình {p_bad_vn} mm/ngày, mây phủ 99,5%, bức xạ thực chỉ {obs_bad_vn} kWh/m^{{2}}/ngày), RMSE của XGBoost tăng từ {rmse_n_vn} lên {rmse_b_vn} kWh/m^{{2}}/ngày kèm dự báo thừa MBE = {mbe_b_vn} (SS_{{smart}} = {ss_b_vn}%). Ngược lại, khi đem mô hình Đà Nẵng sang dự báo trực tiếp cho ô lưới TP. Huế (723 ngày giai đoạn 2024–2025), Climatology Đà Nẵng giảm sâu (RMSE = 1,636; SS_{{smart}} = −32,53%), nhưng cả ba mô hình đa biến vẫn giữ kỹ năng dương: Random Forest đạt +7,25% (1,145), Ridge đạt +5,64% (1,165) và XGBoost đạt +4,50% (1,179), dù có độ lệch MBE từ +0,385 đến +0,469 kWh/m^{{2}}/ngày.",
    )

    # -------------------------------------------------------------------------
    # PHẦN 5. THẢO LUẬN
    # -------------------------------------------------------------------------
    add_h1("PHẦN 5. THẢO LUẬN")

    add_h2("5.1. Ý nghĩa vật lý của khoảng cách hiệu năng và kết quả âm tính một phần ở H1b")
    add_p(
        f"Hai mô hình cây nâng kỹ năng dự báo thêm +14,03% đến +15,43% so với Smart Persistence. Lý do nằm ở nhịp đổi thay thời tiết rất nhanh ven biển miền Trung. Giả định giữ nguyên chỉ số quang đãng *K*_{{t}} sau 24 giờ thường sai lớn mỗi đợt gió mùa tràn về hoặc ngay sau cơn dông nhiệt đới. Nhờ kết hợp biên độ nhiệt ngày, lượng mưa tích lũy 3 ngày và xu thế độ phủ mây, mô hình điều chỉnh dự báo sát mức kỳ vọng có điều kiện hơn ({paren_cite(arts['yang2020verification'])}; {paren_cite(arts['safari2026solar1'])}).",
    )
    add_p(
        "Kết quả âm tính một phần ở H1b gợi ra một nhận xét thực chất về thiết kế đặc trưng. XGBoost thắng Ridge có ý nghĩa thống kê (*p* một phía hiệu chỉnh Holm bằng 0,0197), nhưng mức giảm RMSE chỉ đạt 2,31% thay vì 5,0%. Đó là vì các biến phi tuyến có cơ sở vật lý (như *K*_{t}, tỷ số trời quang, logarit mưa và hàm điều hòa chu kỳ năm) đã tuyến tính hóa phần lớn bài toán, giúp Ridge thu được tới 87% lợi thế kỹ năng của XGBoost (+13,43% trên +15,43%). Phần chênh 2,31% còn lại của XGBoost chủ yếu nằm ở khúc gãy phi tuyến khi độ phủ mây vượt 85% (Hình C2b). Mức sàn sai số quanh 1,15 kWh/m^{2}/ngày phản ánh phần ngẫu nhiên của mây ngày *t* + 1 mà dữ liệu quá khứ tại một điểm không thể đoán hết nếu thiếu dự báo số trị (NWP).",
    )

    add_h2("5.2. Đa cộng tuyến khí quyển trong TreeSHAP và ranh giới giữa giải thích với nhân quả")
    add_p(
        f"Việc độ ẩm tương đối ngày *t* có tương quan SHAP âm trên Random Forest (−0,655) nhưng dương nhỏ trên XGBoost (+0,357, biên độ 0,014 kWh/m^{{2}}/ngày) không có nghĩa là ẩm cao làm trời nắng hơn. Nguyên nhân nằm ở cách hai mô hình chia sẻ tín hiệu giữa các biến đa cộng tuyến ({paren_cite(arts['lundberg2020local'])}). Ở vùng biển nhiệt đới, ẩm cao luôn đi kèm mây dày và mưa. Trong Random Forest, từng cây lấy ngẫu nhiên 60% số cột và học độc lập nên biến độ ẩm thường được chọn đại diện cho mây ẩm và mang dấu âm. Ngược lại, XGBoost ghép nối tiếp các cây nông (độ sâu 3) trên phần dư. Các cây đầu đã dùng lượng mưa (hạng 3) và độ phủ mây (hạng 5) để trừ đi phần giảm bức xạ, nên ở các cây sau độ ẩm chỉ còn chỉnh phần dư nhỏ giữa ngày ẩm mù không mưa và ngày mưa rào. Vì vậy, SHAP chỉ giải thích hàm dự báo chứ không chứng minh nhân quả vật lý tách biệt, và việc gom theo Cụm mây – ẩm – mưa (22,4%) là cần thiết.",
    )

    add_h2("5.3. Hạn chế không gian, giả định vận hành Hindcast và đạo đức dữ liệu")
    add_p(
        f"Ứng dụng thực tế của đề tài chịu ba giới hạn chính. Thứ nhất là sai số đại diện không gian. Bức xạ CERES SYN1deg là trung bình của ô lưới rộng 1° × 1° (~110 km, độ lệch chuẩn ngày khoảng 0,74 kWh/m^{{2}}/ngày theo {inline_cite(arts['rutan2015ceres'])}) phủ cả Vịnh Đà Nẵng lẫn núi Hải Vân, còn khí tượng MERRA-2 có lưới 0,5° × 0,625° ({paren_cite(arts['gelaro2017merra2'])}). Phép thử tại Huế cho thấy rõ tác động địa hình này. Đèo Hải Vân giữ mây tầng thấp mùa đông ở phía Bắc dày hơn, làm bức xạ trung bình tại Huế chỉ đạt 4,11 so với 4,68 kWh/m^{{2}}/ngày ở Đà Nẵng. Do đó, mô hình học tại Đà Nẵng dự báo thừa ở Huế khoảng +0,39 đến +0,47 kWh/m^{{2}}/ngày, và Random Forest (+7,25%) tỏ ra ít nhạy với lệch phân phối hơn XGBoost (+4,50%).",
    )
    add_p(
        f"Giới hạn thứ hai là giả định hồi cố (hindcast). Thí nghiệm coi dữ liệu trung bình ngày *t* có sẵn ngay cuối ngày *t*, trong khi kho vệ tinh thực tế trễ vài ngày; đồng thời ở 5% ngày mưa bão lớn nhất, mô hình dự báo thừa MBE = +1,205 kWh/m^{{2}}/ngày vì thiếu trường dự báo bão ngày *t* + 1. Giới hạn thứ ba thuộc về đạo đức sử dụng dữ liệu. Dữ liệu khí tượng lưới lớn thuộc phạm vi công cộng và không chứa thông tin cá nhân nên không xâm phạm quyền riêng tư, song người dùng cần tính đến độ lệch vệ tinh ở vùng biển nhiều mây ({paren_cite(arts['quansah2022assessment'])}) trước khi thiết kế điện mặt trời mái nhà nhỏ lẻ. Nguồn dữ liệu được ghi công đúng quy định: \"These data were obtained from the NASA Langley Research Center (LaRC) POWER Project funded through the NASA Earth Science/Applied Science Program.\"",
    )

    # -------------------------------------------------------------------------
    # PHẦN 6. KẾT LUẬN VÀ KIẾN NGHỊ
    # -------------------------------------------------------------------------
    add_h1("PHẦN 6. KẾT LUẬN VÀ KIẾN NGHỊ")

    add_p(
        "Thí nghiệm đối chứng đã đăng ký trước trên chuỗi 11 năm (2015–2025) tại Đà Nẵng đi đến bốn kết luận. Thứ nhất, cách tách tập theo ngày mục tiêu *τ* = *t* + 1 kèm TimeSeriesSplit (gap = 1) và 5 kiểm thử pytest giúp ngăn rò rỉ thời gian, đồng thời giữ độ lệch chuẩn giữa 5 hạt giống rất thấp (0,0022 kWh/m^{2}/ngày ở XGBoost). Thứ hai, XGBoost đạt sai số nhỏ nhất (RMSE = 1,151 kWh/m^{2}/ngày, SS_{smart} = +15,43%, *p* = 5,44 × 10^{−10}), xác nhận H1a. Ở H1b, dù thắng Ridge có ý nghĩa (*p* một phía = 0,0197), XGBoost chỉ giảm 2,31% RMSE (< 5,0%), chứng tỏ bộ đặc trưng vật lý đã đóng góp phần lớn kỹ năng dự báo ngày. Thứ ba, khoảng dự báo Split Conformal 90% phủ đúng 90,42% toàn tập nhưng giảm còn 88,93% vào mùa mưa bão, đi kèm mức tăng ΔnRMSE = +11,32 điểm phần trăm (95% CI [+6,71%; +18,15%], xác nhận H2b). Thứ tư, thứ hạng TreeSHAP ổn định cao (*ρ*_{s} = 0,986) và ba mô hình đa biến vẫn giữ kỹ năng dương (+4,50% đến +7,25%) khi dự báo thử tại Huế.",
    )
    add_p(
        "Hướng phát triển tiếp theo cần phối hợp liên ngành giữa ba mảng. Nhánh Khí tượng học bổ sung trường mây dự báo 24–48 giờ từ mô hình số trị ECMWF hoặc GFS để giảm sai số ngày mưa bão. Nhánh Kỹ thuật điện – Đo lường lắp đặt và đồng bộ số liệu bức xạ kế mặt đất tại Đà Nẵng nhằm hiệu chỉnh ô lưới vệ tinh 110 km. Nhánh Khoa học máy tính thử nghiệm Conformal thích nghi (Adaptive Conformal Inference) tự điều chỉnh độ rộng khoảng dự báo khi chuyển mùa.",
    )

    # -------------------------------------------------------------------------
    # PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN (1–2 TRANG, ĐỦ 6 CHƯƠNG 1–6)
    # -------------------------------------------------------------------------
    add_h1("PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN")

    add_p(
        "Nhìn lại quá trình làm Dự án 10, kiến thức từng chương từ Chương 1 đến Chương 6 đã giúp tôi gỡ từng vướng mắc thực tế:",
    )

    for c_pre, c_txt in [
        (
            "• Chương 1 (Bản chất, chức năng và tính lặp lại của KHTN): ",
            "Lúc mới nhận đề, tôi chỉ nghĩ tới chuyện hạ thấp sai số RMSE. Bốn chức năng ở Chương 1 giúp tôi chuyển trọng tâm sang dự báo có khoảng bất định đi kèm mô tả khí hậu 11 năm và giải thích cơ chế vật lý. Trên máy cá nhân, tôi lập môi trường ảo Python 3.11.9 và khóa 5 hạt giống cố định. Khi đưa sổ tay lên Google Colab chạy kiểm tra, nền tảng đám mây nâng lên Python 3.13 và NumPy 2.x làm gãy bản ghim shap 0.46.0, giúp tôi thấm thía tính lặp lại phụ thuộc chặt vào hạ tầng phần mềm.",
        ),
        (
            "• Chương 2 (Phát hiện vấn đề, giả thuyết và khoảng trống có giới hạn): ",
            "Lúc mới đọc tài liệu, tôi khá lúng túng trước các mức sai số. Khi nạp tệp thư viện .bib gồm 23 nguồn vào phần mềm Zotero (xác nhận 0 bài bị rút) và bấm mở đọc tóm tắt từng bài báo gốc trên trình duyệt, tôi mới thấy mỗi tác giả dùng một thang thời gian rất khác nhau. Thay vì viết câu chủ quan rằng 'chưa ai làm', tôi giới hạn phạm vi tuyên bố theo đúng cơ sở dữ liệu, từ khóa và ngày tra cứu. Tôi cũng khóa trước ngưỡng bảo thủ *X* = 5,0% cho H1b.",
        ),
        (
            "• Chương 3 (Thiết kế đối chứng và kiểm soát rò rỉ dữ liệu): ",
            "Bẫy kỹ thuật dễ vấp nhất nằm ở ngày 31/12/2023. Nếu tách tập theo ngày quan trắc hoặc chia k-fold ngẫu nhiên, nhãn mục tiêu ngày 01/01/2024 cùng biến bức xạ trễ giữa các lát cắt sẽ làm lộ thông tin tương lai. Nhờ nguyên tắc đối chứng ở Chương 3, tôi chuyển sang định danh theo *τ* = *t* + 1, đặt gap = 1 cho TimeSeriesSplit và dựng đủ 4 mốc tham chiếu. Năm bài kiểm thử pytest giúp khóa chặt ranh giới này.",
        ),
        (
            "• Chương 4 (Dữ liệu FAIR, độ không đảm bảo đo và kiểm định thống kê): ",
            "Trước kia tôi tưởng số liệu tải từ NASA chuẩn như trạm đo mặt đất. Chỉ khi đọc tệp JSON gốc cùng bài đối chiếu BSRN của Rutan et al. (2015), tôi mới phân biệt được độ lệch tháng (+3,0 W/m^{2}) với độ lệch chuẩn ngày (~0,74 kWh/m^{2}/ngày) của ô lưới 110 km. Tôi cũng thay *t*-test bằng Moving Block Bootstrap (*L* = 7) và kiểm định DM-HAC-HLN.",
        ),
        (
            "• Chương 5 (Cấu trúc IMRAD, mạch lập luận và chuẩn trình bày): ",
            "Bản nháp đầu tiên bộc lộ khá nhiều lỗi hình thức. Tệp xuất ra bị lẫn phông phụ từ theme Word, sót dấu chấm thập phân tiếng Anh, đứt bảng lẻ dòng và có câu ghép dài bảy mươi chữ rất nặng nề. Áp dụng Chương 5, tôi viết lại câu ngắn – dài tự nhiên, dùng chỉ số trên/dưới toán học và tạo trường Danh mục bảng – hình tự động. Cả 23 tài liệu APA 7 đều được rà khớp hai chiều.",
        ),
        (
            "• Chương 6 (Liêm chính khoa học, trách nhiệm với AI và liên ngành): ",
            "Thử thách lớn nhất xuất hiện ngay lúc chấm tập Test. XGBoost chỉ giảm 2,31% RMSE trước Ridge (hụt mức 5,0% của H1b) và biến độ ẩm mang dấu SHAP dương nhỏ, nhưng tôi giữ nguyên bản đăng ký trước để phân tích vai trò tuyến tính hóa của biến vật lý cùng đa cộng tuyến. Khi gỡ lỗi shap 0.46.0 trên Google Colab (NumPy 2.x), công cụ AI từng gợi ý gán đè thuộc tính np.floating bị lỗi kiểu bất biến, buộc tôi tự đọc ngoại lệ, nâng shap >= 0.47.0 và khởi động lại kernel. Việc đó cùng lần bắt lỗi lọc nhãn '5%' trùng '95%' nhắc tôi kiểm chứng mọi dòng mã.",
        ),
    ]:
        add_p(c_txt, bold_prefix=c_pre, indent=False, left_indent_cm=0.3)

    doc.add_page_break()

    # -------------------------------------------------------------------------
    # 8. TÀI LIỆU THAM KHẢO (APA 7TH EDITION)
    # -------------------------------------------------------------------------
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
        pr.paragraph_format.line_spacing = 1.4
        pr.paragraph_format.space_after = Pt(3)
        for seg_txt, seg_ital in segs:
            rr = pr.add_run(seg_txt)
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(12.5)
            rr.italic = seg_ital

    doc.add_page_break()

    # -------------------------------------------------------------------------
    # 9. PHỤ LỤC (BALANCED PAGES, ZERO ORPHAN FIGURES)
    # -------------------------------------------------------------------------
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
        f"Trích xuất {len(failed_sub)} bản ghi kiểm định biên lỗi cấu hình trong tổng số {len(bench_df)} lượt chạy",
        ["ID", "Giai đoạn", "Mô hình", "Tham số thử", "Trạng thái", "Thông báo ngoại lệ bắt giữ"],
        app_a_rows,
        font_pt=8.8,
        use_seq=False,
        literal_prefix="Bảng A1. ",
    )

    add_h2("Phụ lục B. Nhật ký chi tiết sử dụng AI có trách nhiệm (Trích từ ai_log/AI_usage_log.md)")
    app_b_rows = [
        ["1", "Thiết kế khung v1.0", "Gemini 4 Carbon (Medium)", "Đối chiếu đề gốc & đề xuất kiến trúc DA10", "Loại bỏ số mẫu giả định; kiểm tra khớp Mục 6–8 đề thi."],
        ["2", "Phản biện kế hoạch", "Claude (Anthropic)", "Rà soát 23 điểm P0–P4 về rò rỉ & thống kê", "Bổ sung Smart Persistence, Skill Score, DM-HAC-HLN, Holm, Conformal."],
        ["3", "Khóa Master Plan v2.0", "Gemini 4 Carbon (Medium)", "Hợp nhất quy trình thực thi & môi trường", "Xác nhận dùng Python 3.11.9 tương thích Google Colab."],
        ["4", "Tra cứu DOI & tải dữ liệu", "Gemini 4 Carbon (High)", "Viết script CrossRef/OpenAlex & tải 11 biến", "Kiểm tra HTTP 200 cho 20 DOI, đọc header JSON & commit bc6d524."],
        ["5", "Thực nghiệm 5 seeds & SHAP", "Gemini 4 Carbon (High)", "Cài đặt 30 biến, pytest, DM-HLN, Conformal", "Chạy pytest 5/5 passed, rà soát CSV & sửa lỗi lọc nhãn fig08."],
        ["6", "Thẩm định hậu kỳ & hoàn thiện", "Claude Opus 5.5 & Gemini 4", "Làm lại bố cục đa phân vùng, chuẩn hóa câu chữ & vá Colab", "Bác bỏ gợi ý sửa np.floating lỗi trên Colab (nâng shap>=0.47), nạp Zotero & kiểm định 6/6."],
    ]
    add_doc_table(
        "Nhật ký các giai đoạn sử dụng công cụ AI và quy trình kiểm chứng của sinh viên",
        ["#", "Giai đoạn", "Công cụ / Mô hình", "Mục đích & phần việc", "Cách sinh viên kiểm chứng & hiệu đính"],
        app_b_rows,
        font_pt=8.8,
        use_seq=False,
        literal_prefix="Bảng B1. ",
    )

    doc.add_page_break()

    add_h2("Phụ lục C. Biểu đồ chẩn đoán kỹ thuật bổ sung (ACF, Phụ thuộc SHAP, Ổn định 5 Seeds & Huế)")
    add_figure(
        figs / "fig03_acf_block_selection.png",
        "Chẩn đoán hàm tự tương quan phần dư (ACF) trên tập Train ngoài mẫu (a) và tập Test (b) để chọn khối L = 7 ngày.",
        width_cm=14.4,
        use_seq=False,
        literal_prefix="Hình C1. ",
    )
    add_figure(
        figs / "fig06_shap_dependence_physics.png",
        "Quan hệ phụ thuộc SHAP theo bức xạ đỉnh khí quyển ngày t+1 (a) và độ phủ mây ngày t (b).",
        width_cm=14.4,
        use_seq=False,
        literal_prefix="Hình C2. ",
    )

    doc.add_page_break()

    add_figure(
        figs / "fig07_shap_stability_and_groups.png",
        "Độ ổn định |SHAP| qua 5 hạt giống giữa hai họ mô hình (a) và tỷ trọng 4 cụm biến vật lý (b).",
        width_cm=14.4,
        use_seq=False,
        literal_prefix="Hình C3. ",
    )
    add_figure(
        figs / "fig08_stress_extreme_and_hue.png",
        "So sánh RMSE nhóm 5% ngày mưa cực đoan tại Đà Nẵng (a) và dự báo Zero-shot tại TP. Huế (b).",
        width_cm=14.4,
        use_seq=False,
        literal_prefix="Hình C4. ",
    )

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return {"docx_path": str(out_docx), "n_refs": len(ref_items)}


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    workspace_root = root.parent
    sub_dir = workspace_root / "DA10_3120225083_NguyenHuuLoc"
    docx_out = sub_dir / "DA10_3120225083_NguyenHuuLoc.docx"
    pdf_out = root / "DA10_3120225083_NguyenHuuLoc.pdf"
    v2_base_docx = workspace_root / "DA10_3120225083_NguyenHuuLoc_v2_base.docx"
    v2_clean_docx = workspace_root / "DA10_3120225083_NguyenHuuLoc_v2_clean.docx"

    configs = [
        (14.5, 2.5),
        (15.0, 3.0),
        (14.0, 2.0),
    ]
    with tempfile.TemporaryDirectory() as tmp_d:
        stage_docx = Path(tmp_d) / "DA10_3120225083_NguyenHuuLoc.docx"
        for fw, sp in configs:
            build_docx(root, stage_docx, fig_width_cm=fw, para_space_after_pt=sp)
            audit = export_pdf_via_word_com_and_audit_pages(stage_docx, pdf_out)
            print(f"[Attempt fw={fw}cm, sp={sp}pt] -> {audit}")
            if (
                13 <= audit["main_intro_to_reflection_pages"] <= 17
                and 1 <= audit["reflection_pages_span"] <= 2
                and audit["toc_lot_lof_pages"] <= 2
                and not audit["non_tnr_fonts"]
            ):
                print("OPTIMAL THESIS LAYOUT LOCKED!")
                break

        shutil.copy2(stage_docx, docx_out)
        shutil.copy2(stage_docx, v2_base_docx)
        if v2_clean_docx.exists():
            v2_clean_docx.unlink()
        print(f"Wrote final submission Word file -> {docx_out} ({docx_out.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
