"""Post-process any `.docx` thesis file to enforce 100% Times New Roman (including OpenXML docDefaults & theme1.xml),
repeating table headers, non-splitting table rows, updated Word COM fields (TOC, List of Tables/Figures, SEQ, PAGE),
and export a verified `.pdf` while auditing page counts and embedded PDF fonts.

Usage:
    ..\.venv_da10\Scripts\python.exe tools/fix_docx_format.py --docx <path_to.docx> [--pdf <path_to.pdf>]
"""

from __future__ import annotations

import argparse
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import docx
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
    """Replace Calibri/Cambria inside word/theme/theme1.xml so Word never falls back to theme Calibri/Cambria."""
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


def enforce_docx_xml_standards(docx_path: Path) -> None:
    doc = Document(str(docx_path))

    # 1. Strip theme font bindings in styles.xml (including docDefaults!) and enforce black color on headings/captions
    styles_root = doc.styles.element
    for rpr in styles_root.iter(qn("w:rPr")):
        _force_rfonts_tnr(rpr)
        color_el = rpr.find(qn("w:color"))
        if color_el is not None:
            if qn("w:themeColor") in color_el.attrib:
                del color_el.attrib[qn("w:themeColor")]
            if qn("w:themeShade") in color_el.attrib:
                del color_el.attrib[qn("w:themeShade")]
            color_el.set(qn("w:val"), "000000")

    for style_name, pt_size, is_bold, is_italic in [
        ("Normal", 13.0, False, False),
        ("Heading 1", 14.0, True, False),
        ("Heading 2", 13.0, True, False),
        ("Heading 3", 13.0, True, True),
        ("Caption", 12.0, False, False),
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

    # Ensure TOC / Table of Figures styles use Times New Roman when Word regenerates them
    for s in doc.styles:
        if s.name and (s.name.lower().startswith("toc") or "figure" in s.name.lower() or "caption" in s.name.lower()):
            if hasattr(s, "font") and s.font is not None:
                s.font.name = "Times New Roman"
                s.font.color.rgb = RGBColor(0, 0, 0)
                _force_rfonts_tnr(s._element.get_or_add_rPr())

    # 2. Enforce Times New Roman on all body, table, header, and footer runs/paragraph properties
    roots = [doc.element.body]
    for sec in doc.sections:
        roots.extend([sec.header._element, sec.footer._element, sec.first_page_header._element, sec.first_page_footer._element])
    for root in roots:
        for rpr in root.iter(qn("w:rPr")):
            _force_rfonts_tnr(rpr)

    # 3. Enforce repeating header row (<w:tblHeader/>) and row cantSplit (<w:cantSplit/>) on all tables
    for tbl in doc.tables:
        for row_idx, row in enumerate(tbl.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            if row_idx == 0 and trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))

    doc.save(str(docx_path))
    _patch_theme_xml_to_tnr(docx_path)


def export_pdf_via_word_com_and_audit_pages(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    """Enforce XML standards, update all Word fields via COM, re-clean generated TOC runs, export PDF, and audit pages/fonts."""
    import fitz
    import pythoncom
    import win32com.client

    enforce_docx_xml_standards(docx_path)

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
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        doc_com.SaveAs(str(pdf_path.resolve()), FileFormat=17)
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
        if "PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN" in txt and "refl_start" not in page_markers and pno >= 4:
            page_markers["refl_start"] = pno + 1
        if "TÀI LIỆU THAM KHẢO" in txt and "Breiman, L. (2001)" in txt and "ref_start" not in page_markers:
            page_markers["ref_start"] = pno + 1
        if "ref_start" in page_markers and (pno + 1) > page_markers["ref_start"] and "Phụ lục A." in txt and "app_start" not in page_markers:
            page_markers["app_start"] = pno + 1
    pdf_doc.close()

    decl_pages = page_markers["toc_start"] - page_markers["decl_start"]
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
