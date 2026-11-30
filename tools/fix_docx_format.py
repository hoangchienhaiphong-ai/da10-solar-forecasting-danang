"""Post-process `.docx` thesis files to enforce 100% Times New Roman (including OpenXML docDefaults & theme1.xml),
clean TOC / List of Tables / List of Figures formatting, non-splitting tables, updated Word COM fields,
and export a verified `.pdf` while auditing page counts and embedded PDF fonts.
"""

from __future__ import annotations

import argparse
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

THEME_FONT_ATTRS = [
    qn("w:asciiTheme"),
    qn("w:hAnsiTheme"),
    qn("w:eastAsiaTheme"),
    qn("w:cstheme"),
]


def _force_rfonts_tnr(rpr_elem) -> None:
    rfonts = rpr_elem.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr_elem.insert(0, rfonts)
    for attr in THEME_FONT_ATTRS:
        if attr in rfonts.attrib:
            del rfonts.attrib[attr]
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")


def _patch_theme_xml_to_tnr(docx_path: Path) -> None:
    """Replace Calibri/Cambria inside word/theme/theme1.xml so Word never falls back to Calibri/Cambria."""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp_path = Path(tmp.name)
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename.startswith("word/theme/") and item.filename.endswith(".xml"):
                    txt = raw.decode("utf-8")
                    txt = re.sub(r'typeface="(?:Calibri|Calibri Light|Cambria)"', 'typeface="Times New Roman"', txt)
                    raw = txt.encode("utf-8")
                zout.writestr(item, raw)
        shutil.move(str(tmp_path), str(docx_path))
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def enforce_docx_xml_standards(docx_path: Path, clean_tof_runs: bool = False) -> None:
    doc = Document(str(docx_path))

    styles_root = doc.styles.element
    for rpr in styles_root.iter(qn("w:rPr")):
        _force_rfonts_tnr(rpr)
        color_el = rpr.find(qn("w:color"))
        if color_el is not None:
            for k in (qn("w:themeColor"), qn("w:themeShade")):
                if k in color_el.attrib:
                    del color_el.attrib[k]
            color_el.set(qn("w:val"), "000000")

    for style_name, pt_size, is_bold, is_italic in [
        ("Normal", 13.0, False, False),
        ("Heading 1", 14.0, True, False),
        ("Heading 2", 13.0, True, False),
        ("Heading 3", 13.0, True, True),
        ("Caption", 11.5, False, False),
        ("Title", 15.0, True, False),
    ]:
        if style_name in doc.styles:
            st = doc.styles[style_name]
            st.font.name = "Times New Roman"
            st.font.size = Pt(pt_size)
            st.font.bold = is_bold
            st.font.italic = is_italic
            st.font.color.rgb = RGBColor(0, 0, 0)
            _force_rfonts_tnr(st._element.get_or_add_rPr())

    for s in doc.styles:
        sname = (s.name or "").lower()
        if sname.startswith("toc") or "figure" in sname or "caption" in sname:
            if hasattr(s, "font") and s.font is not None:
                s.font.name = "Times New Roman"
                s.font.size = Pt(12.0)
                s.font.bold = sname == "toc 1"
                s.font.italic = False
                s.font.color.rgb = RGBColor(0, 0, 0)
                _force_rfonts_tnr(s._element.get_or_add_rPr())
            if hasattr(s, "paragraph_format") and s.paragraph_format is not None:
                s.paragraph_format.line_spacing = 1.22
                s.paragraph_format.space_before = Pt(1.0)
                s.paragraph_format.space_after = Pt(1.5)

    # Normalize generated TOC / Table of Figures paragraphs after Word COM updates fields
    if clean_tof_runs:
        for p in doc.paragraphs:
            sname = (p.style.name or "").lower()
            if sname.startswith("toc") or "figure" in sname:
                p.paragraph_format.line_spacing = 1.22
                p.paragraph_format.space_before = Pt(1.0)
                p.paragraph_format.space_after = Pt(1.5)
                is_toc1 = sname == "toc 1"
                for r in p.runs:
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(12.0)
                    r.font.italic = False
                    r.font.bold = is_toc1
                    r.font.color.rgb = RGBColor(0, 0, 0)

    roots = [doc.element.body]
    for sec in doc.sections:
        roots.extend([sec.header._element, sec.footer._element, sec.first_page_header._element, sec.first_page_footer._element])
    for root in roots:
        for rpr in root.iter(qn("w:rPr")):
            _force_rfonts_tnr(rpr)

    # Keep short/medium tables intact on a single page & repeat header rows if a huge table ever wraps
    for tbl in doc.tables:
        n_rows = len(tbl.rows)
        keep_whole_table = n_rows <= 13
        for row_idx, row in enumerate(tbl.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            if row_idx == 0 and trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))
            if keep_whole_table and row_idx < n_rows - 1:
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        cp.paragraph_format.keep_with_next = True

    doc.save(str(docx_path))
    _patch_theme_xml_to_tnr(docx_path)


def export_pdf_via_word_com_and_audit_pages(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    """Enforce XML standards, update Word fields via COM, clean TOC/TOF styling, export PDF, and audit pages/fonts."""
    import fitz
    import pythoncom
    import win32com.client

    enforce_docx_xml_standards(docx_path, clean_tof_runs=False)

    # Pass 1: Update TOC, LOT, LOF, SEQ, PAGE fields in Word COM
    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc_com = word.Documents.Open(str(docx_path.resolve()))
        doc_com.Fields.Update()
        for toc in doc_com.TablesOfContents:
            toc.Update()
        for tof in doc_com.TablesOfFigures:
            tof.Update()
        doc_com.Repaginate()
        doc_com.Save()
        doc_com.Close(0)
    finally:
        try:
            word.Quit(0)
        except Exception:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    # Clean bold/italic inheritance on generated LOT/LOF entries so front-matter fits cleanly on 2 pages
    enforce_docx_xml_standards(docx_path, clean_tof_runs=True)

    # Pass 2: Repaginate (refresh page numbers if front-matter shrank) and export final PDF
    pythoncom.CoInitialize()
    word2 = win32com.client.DispatchEx("Word.Application")
    word2.Visible = False
    word2.DisplayAlerts = 0
    try:
        doc_com2 = word2.Documents.Open(str(docx_path.resolve()))
        for toc in doc_com2.TablesOfContents:
            toc.UpdatePageNumbers()
        for tof in doc_com2.TablesOfFigures:
            tof.UpdatePageNumbers()
        doc_com2.Repaginate()
        doc_com2.Save()
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        doc_com2.SaveAs(str(pdf_path.resolve()), FileFormat=17)
        doc_com2.Close(0)
    finally:
        try:
            word2.Quit(0)
        except Exception:
            try:
                word2.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    pdf_doc = fitz.open(str(pdf_path))
    total_pages = len(pdf_doc)
    page_markers: dict[str, int] = {}
    pdf_fonts: set[str] = set()
    for pno in range(total_pages):
        for f in pdf_doc[pno].get_fonts():
            pdf_fonts.add(f[3])
        txt = pdf_doc[pno].get_text("text")
        if "LỜI CAM ĐOAN LIÊM CHÍNH KHOA HỌC" in txt and "decl_start" not in page_markers:
            page_markers["decl_start"] = pno + 1
        if "MỤC LỤC" in txt and "toc_start" not in page_markers and pno >= 1:
            page_markers["toc_start"] = pno + 1
        if "PHẦN 1. MỞ ĐẦU" in txt and "1.1." in txt and "main_start" not in page_markers:
            page_markers["main_start"] = pno + 1
        if "PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN" in txt and "refl_start" not in page_markers and pno >= 3:
            page_markers["refl_start"] = pno + 1
        if "TÀI LIỆU THAM KHẢO" in txt and "Breiman, L. (2001)" in txt and "ref_start" not in page_markers:
            page_markers["ref_start"] = pno + 1
        if "ref_start" in page_markers and (pno + 1) > page_markers["ref_start"] and "Phụ lục A." in txt and "app_start" not in page_markers:
            page_markers["app_start"] = pno + 1
    pdf_doc.close()

    decl_pages = page_markers["toc_start"] - page_markers["decl_start"]
    toc_pages = page_markers["main_start"] - page_markers["toc_start"]
    main_pages = page_markers["ref_start"] - page_markers["main_start"]
    refl_pages = page_markers["ref_start"] - page_markers.get("refl_start", page_markers["ref_start"] - 1)
    main_plus_decl = main_pages + decl_pages
    non_tnr_fonts = sorted(
        f for f in pdf_fonts if "TimesNewRoman" not in f.replace(" ", "") and "Times New Roman" not in f and "Symbol" not in f
    )
    return {
        "total_pdf_pages": total_pages,
        "markers": page_markers,
        "decl_pages": decl_pages,
        "toc_lot_lof_pages": toc_pages,
        "reflection_pages_span": refl_pages,
        "main_intro_to_reflection_pages": main_pages,
        "main_plus_decl_pages": main_plus_decl,
        "pdf_fonts": sorted(pdf_fonts),
        "non_tnr_fonts": non_tnr_fonts,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Fix Word formatting & export COM-verified PDF.")
    parser.add_argument("--docx", type=Path, required=True, help="Path to target .docx file")
    parser.add_argument("--pdf", type=Path, default=None, help="Optional output .pdf path")
    args = parser.parse_args()

    docx_p = args.docx.resolve()
    pdf_p = args.pdf.resolve() if args.pdf else docx_p.with_suffix(".pdf")
    audit = export_pdf_via_word_com_and_audit_pages(docx_p, pdf_p)
    print(audit)


if __name__ == "__main__":
    main()
