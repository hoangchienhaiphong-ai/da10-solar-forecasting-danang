"""Comprehensive Automated 6-Test Verification Suite (`verify_submission.py` — Target: PASS 6/6).

Self-contained (zero imports from `tools/` so it runs identically inside `_FileNguon.zip`):
- TEST 1: Clean Python 3.11 Venv, Leakage Pytest (5/5) & Full Clean-Room Notebook Execution + 300 DPI + Error Logging
- TEST 2: Dual-Track Reference Verification (20 CrossRef HTTP 200 DOIs, 0 Retracted + 3 Live Technical URLs w/ Access Dates)
- TEST 3: Strict Bidirectional APA Citation & Vietnamese Comma-Decimal CSV-to-DOCX/PPTX Traceability
- TEST 4: Exact Word A4/Margins/TNR Formatting, Dynamic TOC/LOT/LOF Fields, 0 Non-TNR Fonts in COM PDF & Valid Page Budget ([12, 18] main, [1, 2] reflection)
- TEST 5: Pre-Registration Git Timestamp Integrity, 1-Page Data/Model Cards, AI Usage Log & 10-Q Viva Cheatsheet
- TEST 6: Final 3-File Submission Folder Structure, 13 Slides (1 Cover + 6 Concise Main + 6 Backup), Clean Zip (no `tools/`) & Git Tag Match
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import docx
import fitz
import numpy as np
import pandas as pd
from PIL import Image
from pptx import Presentation
import requests

PROJECT_ROOT = Path(__file__).resolve().parent
WORKSPACE_ROOT = PROJECT_ROOT.parent
SUBMISSION_DIR = WORKSPACE_ROOT / "DA10_3120225083_NguyenHuuLoc"
DOCX_SUB_PATH = SUBMISSION_DIR / "DA10_3120225083_NguyenHuuLoc.docx"
DOCX_CLEAN_FALLBACK = WORKSPACE_ROOT / "DA10_3120225083_NguyenHuuLoc_v2_clean.docx"
PPTX_PATH = SUBMISSION_DIR / "DA10_3120225083_NguyenHuuLoc_Slide.pptx"
ZIP_PATH = SUBMISSION_DIR / "DA10_3120225083_NguyenHuuLoc_FileNguon.zip"

USER_AGENT = "DA10-VerifySubmission-UED/1.1 (mailto:3120225083@ued.udn.vn)"


def _vn(val_str: str) -> str:
    chars = list(val_str)
    for i in range(1, len(chars) - 1):
        if chars[i] == "." and chars[i - 1].isdigit() and chars[i + 1].isdigit():
            chars[i] = ","
    return "".join(chars)


def _resolve_active_docx() -> tuple[Path, str]:
    lock_exists = any(p.name.startswith("~$") and p.name.endswith(".docx") for p in SUBMISSION_DIR.iterdir()) if SUBMISSION_DIR.exists() else False
    if lock_exists and DOCX_CLEAN_FALLBACK.exists() and DOCX_CLEAN_FALLBACK.stat().st_mtime > DOCX_SUB_PATH.stat().st_mtime:
        return DOCX_CLEAN_FALLBACK, " (verified _v2_clean.docx while Word holds lock on submission .docx)"
    return DOCX_SUB_PATH, ""


def _export_pdf_via_word_com_and_audit(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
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
    markers: dict[str, int] = {}
    pdf_fonts: set[str] = set()
    for pno in range(total_pages):
        for f in pdf_doc[pno].get_fonts():
            pdf_fonts.add(f[3])
        txt = pdf_doc[pno].get_text("text")
        if "LỜI CAM ĐOAN LIÊM CHÍNH KHOA HỌC" in txt and "decl_start" not in markers:
            markers["decl_start"] = pno + 1
        if "MỤC LỤC" in txt and "toc_start" not in markers and pno >= 1:
            markers["toc_start"] = pno + 1
        if "PHẦN 1. MỞ ĐẦU" in txt and "1.1." in txt and "main_start" not in markers:
            markers["main_start"] = pno + 1
        if "PHẦN 7. PHẢN TƯ PHƯƠNG PHÁP LUẬN" in txt and "refl_start" not in markers and pno >= 4:
            markers["refl_start"] = pno + 1
        if "TÀI LIỆU THAM KHẢO" in txt and "Breiman, L. (2001)" in txt and "ref_start" not in markers:
            markers["ref_start"] = pno + 1
    pdf_doc.close()

    decl_pages = markers["toc_start"] - markers["decl_start"]
    main_pages = markers["ref_start"] - markers["main_start"]
    refl_pages = markers["ref_start"] - markers["refl_start"]
    non_tnr = sorted(
        f for f in pdf_fonts if "TimesNewRoman" not in f.replace(" ", "") and "Times New Roman" not in f and "Symbol" not in f
    )
    return {
        "total_pdf_pages": total_pages,
        "decl_pages": decl_pages,
        "reflection_pages_span": refl_pages,
        "main_intro_to_reflection_pages": main_pages,
        "main_plus_decl_pages": main_pages + decl_pages,
        "non_tnr_fonts": non_tnr,
    }


def test_1_venv_leakage_and_notebook() -> str:
    py_ver = f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"
    assert sys.version_info[:2] == (3, 11), f"Expected Python 3.11, got {py_ver}"

    env = os.environ.copy()
    venv_scripts = str(Path(sys.executable).parent)
    env["PATH"] = f"{venv_scripts};{env.get('PATH', '')}"

    res_pytest = subprocess.run(
        [sys.executable, "-m", "pytest", str(PROJECT_ROOT / "tests" / "test_no_leakage.py"), "-v"],
        cwd=str(PROJECT_ROOT),
        env=env,
        capture_output=True,
        text=True,
    )
    assert res_pytest.returncode == 0, f"Pytest failed:\n{res_pytest.stdout}\n{res_pytest.stderr}"
    assert "5 passed" in res_pytest.stdout, f"Expected 5 passed tests, got:\n{res_pytest.stdout}"

    with tempfile.TemporaryDirectory() as tmp_dir:
        clean_ws = Path(tmp_dir) / "da10_clean_room"
        shutil.copytree(PROJECT_ROOT / "src", clean_ws / "src")
        shutil.copytree(PROJECT_ROOT / "tests", clean_ws / "tests")
        shutil.copytree(PROJECT_ROOT / "data" / "raw", clean_ws / "data" / "raw")
        (clean_ws / "notebooks").mkdir(parents=True, exist_ok=True)
        shutil.copy2(PROJECT_ROOT / "pytest.ini", clean_ws / "pytest.ini")
        nb_clean = clean_ws / "notebooks" / "DA10_Solar_Forecasting_DaNang.ipynb"
        shutil.copy2(PROJECT_ROOT / "notebooks" / "DA10_Solar_Forecasting_DaNang.ipynb", nb_clean)

        res_nb = subprocess.run(
            [
                sys.executable,
                "-m",
                "nbconvert",
                "--to",
                "notebook",
                "--execute",
                "--inplace",
                "--ExecutePreprocessor.timeout=600",
                str(nb_clean),
            ],
            cwd=str(clean_ws / "notebooks"),
            env=env,
            capture_output=True,
            text=True,
        )
        assert res_nb.returncode == 0, f"Notebook clean-room execution failed:\n{res_nb.stdout}\n{res_nb.stderr}"

        clean_main = pd.read_csv(clean_ws / "results" / "test_main_metrics.csv")
        repo_main = pd.read_csv(PROJECT_ROOT / "results" / "test_main_metrics.csv")
        np.testing.assert_allclose(clean_main["RMSE"].to_numpy(), repo_main["RMSE"].to_numpy(), rtol=0.0, atol=1e-10)
        np.testing.assert_allclose(clean_main["SS_smart"].to_numpy(), repo_main["SS_smart"].to_numpy(), rtol=0.0, atol=1e-10)

    expected_csvs = [
        "descriptive_stats.csv",
        "benchmark_all_runs.csv",
        "test_main_metrics.csv",
        "statistical_tests_dm_holm.csv",
        "seed_stability_metrics.csv",
        "conformal_90pi_results.csv",
        "seasonal_monsoon_analysis.csv",
        "shap_feature_importance.csv",
        "shap_group_importance.csv",
        "shap_physical_consistency.csv",
        "computational_cost.csv",
        "extreme_5pct_analysis.csv",
        "zeroshot_hue_transfer.csv",
        "claim_audit.csv",
    ]
    for cname in expected_csvs:
        cpath = PROJECT_ROOT / "results" / cname
        assert cpath.exists() and cpath.stat().st_size > 50, f"Missing or empty CSV: {cpath}"

    fig_files = sorted((PROJECT_ROOT / "results" / "figures").glob("fig0*.png"))
    assert len(fig_files) == 8, f"Expected 8 figures, found {len(fig_files)}"
    for fp in fig_files:
        with Image.open(fp) as im:
            dpi = im.info.get("dpi", (0, 0))
            assert dpi[0] >= 299 and dpi[1] >= 299, f"Figure {fp.name} DPI {dpi} < 300"

    bench_df = pd.read_csv(PROJECT_ROOT / "results" / "benchmark_all_runs.csv")
    assert {"status", "error"}.issubset(set(bench_df.columns)), "Missing status/error columns"
    failed_rows = bench_df.loc[bench_df["status"] == "failed"]
    succ_rows = bench_df.loc[bench_df["status"] == "success"]
    assert len(failed_rows) >= 3 and failed_rows["error"].notna().all(), "Missing logged failed runs"
    assert len(succ_rows) >= 60, f"Expected >=60 success runs, got {len(succ_rows)}"

    return f"Python {py_ver}, pytest 5/5 PASS, clean-room Notebook reproduced exact metrics, 8 figs @ 300 DPI, {len(bench_df)} logged runs ({len(failed_rows)} failed boundary checks)."


def test_2_dual_track_references() -> str:
    docx_p, note = _resolve_active_docx()
    bib_txt = (PROJECT_ROOT / "references" / "zotero_library.bib").read_text(encoding="utf-8")
    doc = docx.Document(str(docx_p))
    full_docx_text = "\n".join(p.text for p in doc.paragraphs)

    raw_entries = re.findall(r"@(\w+)\{([^,]+),(.*?)\n\}", bib_txt, flags=re.S)
    peer_entries = []
    tech_entries = []
    for etype, key, body in raw_entries:
        fields = dict(re.findall(r"(\w+)\s*=\s*\{(.*?)\},?\s*$", body, flags=re.M))
        fields["etype"] = etype.lower()
        fields["key"] = key.strip()
        if etype.lower() in ("article", "inproceedings"):
            peer_entries.append(fields)
        else:
            tech_entries.append(fields)

    assert len(peer_entries) >= 12, f"Expected >= 12 peer-reviewed papers, found {len(peer_entries)}"

    vn_sea_count = 0
    for pe in peer_entries:
        doi = pe["doi"].strip()
        resp = requests.get(f"https://api.crossref.org/works/{doi}", headers={"User-Agent": USER_AGENT}, timeout=25)
        assert resp.status_code == 200, f"CrossRef HTTP {resp.status_code} for DOI {doi}"
        msg = resp.json()["message"]
        for upd in msg.get("update-to", []):
            assert "retract" not in str(upd.get("type", "")).lower(), f"Retracted DOI {doi}"
        cr_fam = msg["author"][0]["family"].strip()
        cr_yr = (
            msg.get("issued", {}).get("date-parts", [[None]])[0][0]
            or msg.get("published-print", {}).get("date-parts", [[None]])[0][0]
            or msg.get("published-online", {}).get("date-parts", [[None]])[0][0]
        )
        assert cr_fam.lower() in pe["author"].lower(), f"Author mismatch for {doi}: {cr_fam}"
        assert str(cr_yr) == pe["year"].strip(), f"Year mismatch for {doi}: {cr_yr} vs {pe['year']}"
        assert doi.lower() in full_docx_text.lower(), f"DOI {doi} missing from .docx reference list"
        if any(w in pe["title"].lower() or w in pe.get("journal", "").lower() for w in ["vietnam", "danang", "hanoi", "thailand", "indonesia"]):
            vn_sea_count += 1

    assert vn_sea_count >= 2, f"Expected >= 2 Vietnam/SEA regional studies, found {vn_sea_count}"

    assert len(tech_entries) >= 3, "Expected >= 3 technical/standard docs"
    for te in tech_entries:
        url = te["url"].strip()
        r_u = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=20, allow_redirects=True)
        assert r_u.status_code == 200, f"Technical URL {url} returned HTTP {r_u.status_code}"
        assert url in full_docx_text, f"Technical URL {url} missing from .docx"
    assert full_docx_text.count("Truy cập ngày 30/11/2026") >= 3, "Missing explicit access dates in .docx"

    return f"Verified {len(peer_entries)} peer-reviewed DOIs via CrossRef HTTP 200 (0 retracted, {vn_sea_count} VN/SEA studies) + {len(tech_entries)} live URLs{note}."


def test_3_number_and_citation_traceability() -> str:
    docx_p, note = _resolve_active_docx()
    doc = docx.Document(str(docx_p))
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    idx_main = next(i for i, t in enumerate(paragraphs) if t == "PHẦN 1. MỞ ĐẦU")
    idx_ref = next(i for i, t in enumerate(paragraphs) if t == "TÀI LIỆU THAM KHẢO")
    idx_app = next(i for i, t in enumerate(paragraphs) if t == "PHỤ LỤC")

    body_text = "\n".join(paragraphs[idx_main:idx_ref])
    ref_lines = paragraphs[idx_ref + 1 : idx_app]
    assert len(ref_lines) == 23, f"Expected 23 reference items in .docx, found {len(ref_lines)}"

    lit_json = json.loads((PROJECT_ROOT / "references" / "verified_literature.json").read_text(encoding="utf-8"))
    expected_cite_tokens: set[tuple[str, str]] = set()
    for art in lit_json["articles"]:
        expected_cite_tokens.add((art["first_author_family"], str(art["year"])))
    expected_cite_tokens.update({("NASA LaRC", "2025a"), ("NASA LaRC", "2025b"), ("WCRP BSRN", "2025")})

    uncited = []
    for fam, yr in sorted(expected_cite_tokens):
        pattern = rf"\b{re.escape(fam)}\b[^\n]{{0,40}}?\b{re.escape(yr)}\b"
        if not re.search(pattern, body_text):
            uncited.append(f"{fam} ({yr})")
    assert not uncited, f"Uncited references in .docx: {uncited}"

    known_fams = {f for f, _ in expected_cite_tokens}
    found_cites = re.findall(r"([A-Z][A-Za-zÀ-ỹ’'-]+)(?:\s+(?:et al\.|&\s+[A-Z][A-Za-zÀ-ỹ’'-]+))?[,\s]+\(((?:19|20)\d{2}[ab]?)\)", body_text)
    found_paren = re.findall(r"\(([A-Z][A-Za-zÀ-ỹ’'\s&.;,0-9-]+?(?:19|20)\d{2}[ab]?)\)", body_text)
    orphan_cites = []
    for fam, yr in found_cites:
        if fam not in known_fams and f"NASA {fam}" not in known_fams and f"WCRP {fam}" not in known_fams:
            orphan_cites.append(f"{fam} ({yr})")
    for chunk in found_paren:
        for part in chunk.split(";"):
            m = re.search(r"([A-Z][A-Za-zÀ-ỹ’'\s]+?)(?:\s+et al\.|\s+&\s+[A-Z][A-Za-zÀ-ỹ’'-]+)?,\s*((?:19|20)\d{2}[ab]?)", part.strip())
            if m:
                raw_au, yr = m.group(1).strip(), m.group(2).strip()
                if (raw_au, yr) not in expected_cite_tokens:
                    orphan_cites.append(f"{raw_au} ({yr})")
    assert not orphan_cites, f"In-text citations missing from reference list: {orphan_cites}"

    # Verify Vietnamese comma-decimal traceability across DOCX tables & PPTX tables
    main_csv = pd.read_csv(PROJECT_ROOT / "results" / "test_main_metrics.csv")
    stat_csv = pd.read_csv(PROJECT_ROOT / "results" / "statistical_tests_dm_holm.csv")
    conf_csv = pd.read_csv(PROJECT_ROOT / "results" / "conformal_90pi_results.csv")
    hue_csv = pd.read_csv(PROJECT_ROOT / "results" / "zeroshot_hue_transfer.csv")

    docx_table_blob = "\n".join(cell.text.strip() for tbl in doc.tables for row in tbl.rows for cell in row.cells)
    prs = Presentation(str(PPTX_PATH))
    pptx_table_blob = "\n".join(
        cell.text.strip()
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_table
        for row in shape.table.rows
        for cell in row.cells
    )

    # Also verify statistical tables Bảng 1..6 in DOCX contain ZERO English decimal dots like 1.151 or 4.84
    stat_tbls = [
        tbl
        for tbl in doc.tables
        if len(tbl.rows[0].cells) >= 5
        and tbl.rows[0].cells[0].text.strip() in {"Tham số", "Mô hình", "Cặp đối chứng", "Chế độ / Phân tầng mùa", "Đặc trưng / Cụm vật lý"}
    ]
    assert len(stat_tbls) == 6, f"Expected 6 main statistical tables, found {len(stat_tbls)}"
    main_tables_blob = "\n".join(cell.text.strip() for tbl in stat_tbls for row in tbl.rows[1:] for cell in row.cells[1:])
    english_dec = re.findall(r"\b\d+\.\d{2,3}\b(?!,\d)", main_tables_blob)
    assert not english_dec, f"Found unformatted English decimal dots in main DOCX tables: {english_dec[:8]}"

    checked_numbers = 0
    for _, r in main_csv.iterrows():
        for raw_tok in [
            f"{r['RMSE']:.3f}",
            f"{r['MAE']:.3f}",
            f"{r['nRMSE_pct']:.2f}",
            f"{r['MBE']:+.3f}",
            f"{r['R2']:.3f}",
            f"{r['SS_clim']*100:+.2f}",
            f"{r['SS_smart']*100:+.2f}",
        ]:
            tok = _vn(raw_tok)
            assert tok in docx_table_blob, f"Metric {tok} for {r['Model_Key']} missing in DOCX tables"
            assert tok in pptx_table_blob, f"Metric {tok} for {r['Model_Key']} missing in PPTX tables"
            checked_numbers += 2

    for _, r in stat_csv.iterrows():
        t_dm = _vn(f"{r['dm_hln_stat']:.3f}")
        t_red = _vn(f"{r['RMSE_Reduction_pct']:+.2f}%")
        assert t_dm in docx_table_blob and t_dm in pptx_table_blob, f"DM stat {t_dm} mismatch"
        assert t_red in docx_table_blob and t_red in pptx_table_blob, f"Reduction {t_red} mismatch"
        checked_numbers += 4

    for _, r in conf_csv.iterrows():
        t_cov = _vn(f"{r['Empirical_Coverage_pct']:.2f}%")
        t_mpiw = _vn(f"{r['MPIW_kWh_m2_day']:.3f}")
        assert t_cov in docx_table_blob and t_cov in pptx_table_blob, f"Conformal coverage {t_cov} mismatch"
        assert t_mpiw in docx_table_blob and t_mpiw in pptx_table_blob, f"MPIW {t_mpiw} mismatch"
        checked_numbers += 4

    for _, r in hue_csv.loc[hue_csv["Model_Key"].isin(["Ridge", "Random Forest", "XGBoost"])].iterrows():
        t_h = _vn(f"{r['RMSE']:.3f}")
        assert t_h in docx_table_blob and t_h in pptx_table_blob, f"Hue RMSE {t_h} mismatch"
        checked_numbers += 2

    return f"23/23 APA references matched bidirectionally; {checked_numbers} Vietnamese comma-decimal values matched CSVs in DOCX & PPTX{note}."


def test_4_word_formatting_and_com_page_count() -> str:
    docx_p, note = _resolve_active_docx()
    doc = docx.Document(str(docx_p))
    for sec in doc.sections:
        assert abs(sec.page_width.cm - 21.0) < 0.05
        assert abs(sec.page_height.cm - 29.7) < 0.05
        assert abs(sec.left_margin.cm - 3.0) < 0.05
        assert abs(sec.right_margin.cm - 2.0) < 0.05
        assert abs(sec.top_margin.cm - 2.0) < 0.05
        assert abs(sec.bottom_margin.cm - 2.0) < 0.05

    from docx.oxml.ns import qn

    normal = doc.styles["Normal"]
    dd_rf = doc.styles.element.find(".//" + qn("w:docDefaults") + "//" + qn("w:rFonts"))
    eff_font = normal.font.name or (dd_rf.get(qn("w:ascii")) if dd_rf is not None else None)
    assert eff_font == "Times New Roman", f"Expected Times New Roman, got {eff_font}"
    assert abs(normal.font.size.pt - 13.0) < 0.01, f"Expected 13pt, got {normal.font.size.pt}"
    assert abs(normal.paragraph_format.line_spacing - 1.5) < 0.01, f"Expected 1.5 spacing, got {normal.paragraph_format.line_spacing}"

    xml_body = doc.element.body.xml
    assert 'TOC \\h \\z \\c "Bang"' in xml_body, "Missing dynamic List of Tables field"
    assert 'TOC \\h \\z \\c "Hinh"' in xml_body, "Missing dynamic List of Figures field"

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_docx = Path(tmp_dir) / docx_p.name
        tmp_docx.write_bytes(docx_p.read_bytes())
        tmp_pdf = Path(tmp_dir) / "com_verified.pdf"
        audit = _export_pdf_via_word_com_and_audit(tmp_docx, tmp_pdf)

    main_p = audit["main_intro_to_reflection_pages"]
    refl_p = audit["reflection_pages_span"]
    total_with_decl = audit["main_plus_decl_pages"]
    assert 12 <= main_p <= 18, f"Main body pages {main_p} outside mandatory [12, 18] range! ({audit})"
    assert 1 <= refl_p <= 2, f"Reflection pages {refl_p} outside mandatory [1, 2] range! ({audit})"
    assert total_with_decl <= 18, f"Main + Declaration/AI pages {total_with_decl} > 18! ({audit})"
    assert not audit["non_tnr_fonts"], f"Non-Times-New-Roman fonts leaked into PDF: {audit['non_tnr_fonts']}"

    return f"A4 (3-2-2-2 cm), 100% Times New Roman (0 non-TNR fonts in PDF), dynamic TOC/LOT/LOF; main = {main_p} pages, reflection = {refl_p} pages{note}."


def test_5_prereg_git_and_cards() -> str:
    res_git = subprocess.run(
        ["git", "log", "-1", "--format=%ct|%H", "--", "prereg/PreRegistration_DA10.md"],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        check=True,
    )
    prereg_ts_str, prereg_hash = res_git.stdout.strip().split("|")
    prereg_ts = float(prereg_ts_str)

    test_metrics_path = PROJECT_ROOT / "results" / "test_main_metrics.csv"
    test_preds_path = PROJECT_ROOT / "results" / "test_daily_predictions.csv"
    assert prereg_ts < test_metrics_path.stat().st_mtime, "Pre-registration commit is NOT earlier than test_main_metrics.csv!"
    assert prereg_ts < test_preds_path.stat().st_mtime, "Pre-registration commit is NOT earlier than test_daily_predictions.csv!"

    ai_log = (PROJECT_ROOT / "ai_log" / "AI_usage_log.md").read_text(encoding="utf-8")
    for model_tag in ["Gemini 4 Carbon (Medium)", "Claude", "Gemini 4 Carbon (High)"]:
        assert model_tag in ai_log, f"Missing AI model '{model_tag}' in AI_usage_log.md"

    for card_name in ("Data_Card.pdf", "Model_Card.pdf"):
        cpath = PROJECT_ROOT / "cards" / card_name
        assert cpath.exists(), f"Missing {cpath}"
        with fitz.open(str(cpath)) as pdf_c:
            assert len(pdf_c) == 1, f"{card_name} must be strictly 1 page, got {len(pdf_c)}"

    cheat_txt = (PROJECT_ROOT / "VAN_DAP_CHEATSHEET.md").read_text(encoding="utf-8")
    q_rows = re.findall(r"^\|\s*\*\*\d+\*\*\s*\|", cheat_txt, flags=re.M)
    assert len(q_rows) == 10, f"Expected 10 viva questions in VAN_DAP_CHEATSHEET.md, got {len(q_rows)}"

    return f"Pre-reg commit {prereg_hash[:8]} precedes Test evaluation; 1-page Data/Model Cards, transparent AI Log & 10-Q Cheatsheet verified."


def test_6_final_submission_folder() -> str:
    assert SUBMISSION_DIR.exists(), f"Missing submission folder {SUBMISSION_DIR}"
    items = sorted(p.name for p in SUBMISSION_DIR.iterdir() if not p.name.startswith("~$"))
    expected = sorted([DOCX_SUB_PATH.name, ZIP_PATH.name, PPTX_PATH.name])
    assert items == expected, f"Expected exact 3 top-level files {expected}, found {items}"

    prs = Presentation(str(PPTX_PATH))
    assert len(prs.slides) == 13, f"Expected 13 slides (1 Cover + 6 Main + 6 Backup), got {len(prs.slides)}"
    for idx, sl in enumerate(prs.slides, start=1):
        note_txt = sl.notes_slide.notes_text_frame.text.strip()
        assert len(note_txt) >= 25, f"Slide {idx} missing Speaker Notes outline"

    head_tag = subprocess.run(
        ["git", "describe", "--tags", "--exact-match", "HEAD"],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        check=True,
    ).stdout.strip()
    parent_hash = subprocess.run(
        ["git", "rev-parse", "HEAD~1"],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        check=True,
    ).stdout.strip()

    with zipfile.ZipFile(ZIP_PATH, "r") as zf:
        bad_file = zf.testzip()
        assert bad_file is None, f"Corrupted entry in zip: {bad_file}"
        names = set(zf.namelist())
        leaked_tools = [n for n in names if n.startswith("tools/") or "build_thesis_docx" in n]
        assert not leaked_tools, f"Authoring scripts leaked into _FileNguon.zip: {leaked_tools}"

        required_root_files = {
            "README.md",
            "DA10_3120225083_NguyenHuuLoc.pdf",
            "VAN_DAP_CHEATSHEET.md",
            "requirements.txt",
            "verify_submission.py",
            "prereg/PreRegistration_DA10.md",
            "prereg/deviations.md",
            "ai_log/AI_usage_log.md",
            "cards/Data_Card.pdf",
            "cards/Model_Card.pdf",
            "references/zotero_library.bib",
            "results/claim_audit.csv",
            "notebooks/DA10_Solar_Forecasting_DaNang.ipynb",
            "demo/VIDEO_DEMO_SCRIPT_3MIN.md",
        }
        missing = required_root_files - names
        assert not missing, f"Missing required files inside _FileNguon.zip: {missing}"

        readme_in_zip = zf.read("README.md").decode("utf-8")
        assert head_tag in readme_in_zip, f"Git tag {head_tag} missing in zipped README.md"
        assert parent_hash in readme_in_zip, f"Frozen commit hash {parent_hash} missing in zipped README.md"

    return f"Exact 3 top-level files verified; 13/13 slides (1+6+6); Zip clean ({ZIP_PATH.stat().st_size / (1024*1024):.2f} MB, 0 authoring scripts) matching tag {head_tag}."


def main() -> None:
    tests = [
        ("TEST 1 — Clean Venv & Leakage Pytest + Clean-Room Notebook", test_1_venv_leakage_and_notebook),
        ("TEST 2 — Dual-Track Reference & Retraction Audit", test_2_dual_track_references),
        ("TEST 3 — Bidirectional APA & Comma-Decimal CSV Traceability", test_3_number_and_citation_traceability),
        ("TEST 4 — Exact Word Formatting, 0 Non-TNR Fonts & COM Page Count", test_4_word_formatting_and_com_page_count),
        ("TEST 5 — Pre-Registration Timestamp, 1-Page Cards & AI Log", test_5_prereg_git_and_cards),
        ("TEST 6 — Final 3-File Folder, 1+6+6 Slides & Clean Zip", test_6_final_submission_folder),
    ]

    passed = 0
    print("=" * 78)
    print("RUNNING AUTOMATED SUBMISSION VERIFICATION SUITE v1.1 (DA10 - NGUYEN HUU LOC)")
    print("=" * 78)
    for title, fn in tests:
        print(f"\n>>> {title} ...")
        try:
            detail = fn()
            print(f"[PASS] {title}\n       {detail}")
            passed += 1
        except Exception as exc:
            print(f"[FAIL] {title}\n       {type(exc).__name__}: {exc}")
            raise

    print("\n" + "=" * 78)
    print(f"FINAL VERDICT: PASS {passed}/{len(tests)} — ALL MANDATORY CHECKS SUCCEEDED!")
    print("=" * 78)


if __name__ == "__main__":
    main()
