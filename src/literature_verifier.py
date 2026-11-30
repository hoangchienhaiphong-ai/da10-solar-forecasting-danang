"""Fetch, verify, and export peer-reviewed literature (CrossRef/OpenAlex) and technical docs."""

from __future__ import annotations

import html
import json
import re
import time
from pathlib import Path
from typing import Any
import requests

USER_AGENT = "DA10-SolarForecasting-UED/1.0 (mailto:3120225083@ued.udn.vn)"
HEADERS = {"User-Agent": USER_AGENT}

# Curated candidate DOIs covering all methodological, physical validation, ML, XAI, UQ, and regional pillars
CANDIDATE_ARTICLES: list[dict[str, str]] = [
    # 1. Solar Forecasting Verification & Skill Score Standards
    {
        "cite_key": "yang2020verification",
        "doi": "10.1016/j.solener.2020.04.019",
        "category": "Solar Forecasting Verification & Skill Score",
        "role_note": "Standard deterministic solar forecast verification framework & Skill Score definition.",
    },
    {
        "cite_key": "yang2018history",
        "doi": "10.1016/j.solener.2017.11.023",
        "category": "Solar Forecasting Review & Benchmarks",
        "role_note": "Comprehensive review of solar irradiance and PV forecasting methods and baselines.",
    },
    {
        "cite_key": "marquez2013proposed",
        "doi": "10.1115/1.4007496",
        "category": "Solar Forecasting Skill Metric",
        "role_note": "Foundational formulation of solar forecast skill score relative to persistence/smart persistence.",
    },
    # 2. NASA POWER, CERES SYN1deg & MERRA-2 Validation against BSRN / Ground Stations
    {
        "cite_key": "rutan2015ceres",
        "doi": "10.1175/JTECH-D-14-00165.1",
        "category": "CERES SYN1deg Validation (BSRN)",
        "role_note": "Official CERES SYN1deg surface radiative flux validation against 37 BSRN/land sites & 48 ocean buoys.",
    },
    {
        "cite_key": "gelaro2017merra2",
        "doi": "10.1175/JCLI-D-16-0758.1",
        "category": "MERRA-2 Reanalysis Foundation",
        "role_note": "Canonical paper for NASA GMAO MERRA-2 meteorological reanalysis (0.5 x 0.625 deg).",
    },
    {
        "cite_key": "quansah2022assessment",
        "doi": "10.1038/s41598-022-14126-9",
        "category": "NASA POWER Validation in Tropical Climate",
        "role_note": "Validation of daily NASA POWER solar radiation in tropical & coastal monsoon climates (MBE & RMSE).",
    },
    {
        "cite_key": "rodrigues2021evaluation",
        "doi": "10.3390/agronomy11061207",
        "category": "NASA POWER Daily Weather & Radiation Validation",
        "role_note": "Quantitative MBE and RMSE evaluation of daily NASA POWER solar radiation against ground stations.",
    },
    {
        "cite_key": "sayago2020daily",
        "doi": "10.1080/01431161.2019.1650986",
        "category": "NASA POWER Daily Solar Radiation Accuracy by Clearness Index",
        "role_note": "Evaluates NASA POWER daily solar radiation accuracy across clearness index Kt regimes.",
    },
    # 3. ML Solar Radiation Forecasting, Tree Ensembles, Statistical Tests, Conformal & SHAP
    {
        "cite_key": "voyant2017machine",
        "doi": "10.1016/j.renene.2016.12.095",
        "category": "ML Solar Radiation Forecasting Review",
        "role_note": "Canonical review of machine learning models for solar radiation forecasting & relative RMSE gains.",
    },
    {
        "cite_key": "breiman2001random",
        "doi": "10.1023/A:1010933404324",
        "category": "Random Forest Algorithm",
        "role_note": "Foundational Random Forest bagging tree ensemble paper.",
    },
    {
        "cite_key": "chen2016xgboost",
        "doi": "10.1145/2939672.2939785",
        "category": "XGBoost Algorithm",
        "role_note": "Foundational regularized Gradient Boosted Decision Trees (XGBoost) paper.",
    },
    {
        "cite_key": "lundberg2020local",
        "doi": "10.1038/s42256-019-0138-9",
        "category": "SHAP TreeExplainer",
        "role_note": "Exact polynomial-time TreeSHAP algorithm for tree ensemble explainability.",
    },
    {
        "cite_key": "diebold1995comparing",
        "doi": "10.1080/07350015.1995.10524599",
        "category": "Forecast Comparison Statistical Test",
        "role_note": "Foundational Diebold-Mariano predictive accuracy test under serial correlation.",
    },
    {
        "cite_key": "harvey1997testing",
        "doi": "10.1016/S0169-2070(96)00719-4",
        "category": "HLN Finite-Sample Modification of DM Test",
        "role_note": "Harvey-Leybourne-Newbold finite-sample correction for Diebold-Mariano test.",
    },
    {
        "cite_key": "lei2018distribution",
        "doi": "10.1080/01621459.2017.1307116",
        "category": "Split Conformal Prediction for Regression",
        "role_note": "Foundational distribution-free Split Conformal Prediction intervals for regression.",
    },
    # 4. Vietnam & Southeast Asia Solar Irradiance / PV Forecasting & Resource Studies
    {
        "cite_key": "bui2022curtailment",
        "doi": "10.1016/j.epsr.2022.108706",
        "category": "Vietnam Solar Forecasting Empirical Study",
        "role_note": "Peer-reviewed study on GHI-based solar power forecasting in Vietnam.",
    },
]

# Additional OpenAlex search queries to discover more peer-reviewed Vietnam / Southeast Asia solar radiation ML papers
OPENALEX_QUERIES = [
    "solar irradiance forecasting Vietnam machine learning",
    "solar radiation forecasting Southeast Asia Random Forest XGBoost",
    "daily solar radiation forecasting gradient boosting Random Forest",
]

TECHNICAL_DOCS = [
    {
        "cite_key": "nasapower_methodology_2026",
        "title": "NASA POWER Project Methodology and Validation Documentation (API v2.10.5)",
        "author": "{NASA Langley Research Center (LaRC)}",
        "year": "2025",
        "url": "https://power.larc.nasa.gov/docs/methodology/",
        "accessed": "2026-11-30",
        "note": "Official documentation of CERES SYN1deg and MERRA-2 data sources in NASA POWER.",
    },
    {
        "cite_key": "nasapower_sources_2026",
        "title": "NASA POWER Project Data Sources and CERES SYN1deg / MERRA-2 Specifications",
        "author": "{NASA Langley Research Center (LaRC)}",
        "year": "2025",
        "url": "https://power.larc.nasa.gov/docs/methodology/data/sources/",
        "accessed": "2026-11-30",
        "note": "Official NASA POWER data source specifications for CERES SYN1deg (1x1 deg) and GMAO MERRA-2 (0.5x0.625 deg).",
    },
    {
        "cite_key": "bsrn_network_2026",
        "title": "Baseline Surface Radiation Network (BSRN): Global Reference Radiation Observations",
        "author": "{World Climate Research Programme (WCRP) BSRN}",
        "year": "2025",
        "url": "https://bsrn.awi.de/",
        "accessed": "2026-11-30",
        "note": "Global ground-truth pyranometer benchmark network for satellite solar validation.",
    },
]


def reconstruct_openalex_abstract(inv_idx: dict[str, list[int]] | None) -> str:
    if not inv_idx:
        return ""
    words_by_pos: dict[int, str] = {}
    for word, positions in inv_idx.items():
        for pos in positions:
            words_by_pos[pos] = word
    return " ".join(words_by_pos[i] for i in sorted(words_by_pos))


def verify_crossref_doi(doi: str) -> dict[str, Any] | None:
    url = f"https://api.crossref.org/works/{doi}"
    resp = requests.get(url, headers=HEADERS, timeout=25)
    if resp.status_code != 200:
        return None
    msg = resp.json().get("message", {})
    authors = []
    for a in msg.get("author", []):
        family = a.get("family", "").strip()
        given = a.get("given", "").strip()
        if family:
            authors.append({"family": family, "given": given})
    issued = msg.get("issued", {}).get("date-parts", [[None]])[0][0]
    if not issued:
        issued = msg.get("published-print", {}).get("date-parts", [[None]])[0][0]
    if not issued:
        issued = msg.get("published-online", {}).get("date-parts", [[None]])[0][0]
    title_list = msg.get("title", [])
    subtitle_list = msg.get("subtitle", [])
    raw_title = title_list[0] if title_list else ""
    if subtitle_list and subtitle_list[0] and subtitle_list[0].lower() not in raw_title.lower():
        raw_title = f"{raw_title}: {subtitle_list[0]}"
    title = html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", raw_title))).strip()
    container_list = msg.get("container-title", [])
    journal = html.unescape(container_list[0]).strip() if container_list else ""
    volume = msg.get("volume", "")
    issue = msg.get("issue", "")
    page = msg.get("page", "") or msg.get("article-number", "")
    doc_type = msg.get("type", "")

    # Try fetching abstract from OpenAlex if CrossRef doesn't include it
    abstract = re.sub(r"<[^>]+>", " ", msg.get("abstract", "")).strip()
    if not abstract:
        try:
            oa_resp = requests.get(
                f"https://api.openalex.org/works/https://doi.org/{doi}",
                headers=HEADERS,
                timeout=15,
            )
            if oa_resp.status_code == 200:
                abstract = reconstruct_openalex_abstract(oa_resp.json().get("abstract_inverted_index"))
        except Exception:
            pass

    return {
        "doi": msg.get("DOI", doi),
        "http_status": 200,
        "title": title,
        "authors": authors,
        "first_author_family": authors[0]["family"] if authors else "",
        "year": int(issued) if issued else None,
        "journal": journal,
        "volume": volume,
        "issue": issue,
        "page": page,
        "type": doc_type,
        "abstract": abstract[:1500],
    }


def search_extra_regional_papers() -> list[dict[str, Any]]:
    discovered: list[dict[str, Any]] = []
    seen_dois = {c["doi"].lower() for c in CANDIDATE_ARTICLES}
    for query in OPENALEX_QUERIES:
        try:
            resp = requests.get(
                "https://api.openalex.org/works",
                params={"search": query, "per-page": 10, "filter": "has_doi:true,type:article"},
                headers=HEADERS,
                timeout=20,
            )
            if resp.status_code != 200:
                continue
            for item in resp.json().get("results", []):
                raw_doi = item.get("doi", "")
                if not raw_doi:
                    continue
                clean_doi = raw_doi.replace("https://doi.org/", "").strip()
                if clean_doi.lower() in seen_dois:
                    continue
                title = (item.get("title") or "").lower()
                abstract = reconstruct_openalex_abstract(item.get("abstract_inverted_index")).lower()
                text_blob = title + " " + abstract
                is_solar = ("solar" in text_blob) and (
                    "irradiance" in text_blob or "radiation" in text_blob or "photovoltaic" in text_blob
                )
                is_vn_sea = any(
                    kw in text_blob
                    for kw in ["vietnam", "viet nam", "da nang", "ho chi minh", "hanoi", "tropical", "southeast asia", "malaysia", "thailand", "singapore"]
                )
                if is_solar and is_vn_sea:
                    cr = verify_crossref_doi(clean_doi)
                    if cr and cr["authors"] and cr["year"] and cr["journal"]:
                        seen_dois.add(clean_doi.lower())
                        discovered.append(cr)
                        if len(discovered) >= 4:
                            return discovered
        except Exception:
            continue
    return discovered


def verify_technical_urls(docs: list[dict[str, str]]) -> list[dict[str, Any]]:
    verified = []
    for d in docs:
        try:
            resp = requests.get(d["url"], headers=HEADERS, timeout=20, allow_redirects=True)
            status = resp.status_code
        except Exception as exc:
            status = -1
        entry = dict(d)
        entry["http_status"] = status
        verified.append(entry)
    return verified


def format_bibtex_authors(authors: list[dict[str, str]]) -> str:
    parts = []
    for a in authors:
        if a.get("given"):
            parts.append(f"{a['family']}, {a['given']}")
        else:
            parts.append(a["family"])
    return " and ".join(parts)


def export_bibtex(articles: list[dict[str, Any]], tech_docs: list[dict[str, Any]], out_path: Path) -> None:
    lines: list[str] = [
        "% BibTeX Library for DA10 - Verified via CrossRef API & HTTP Check",
        "% Generated reproducibly by src/literature_verifier.py",
        "",
    ]
    for art in articles:
        entry_type = "inproceedings" if "proceedings" in art.get("type", "") else "article"
        lines.append(f"@{entry_type}{{{art['cite_key']},")
        lines.append(f"  author = {{{format_bibtex_authors(art['authors'])}}},")
        lines.append(f"  title = {{{{{art['title']}}}}},")
        if entry_type == "inproceedings":
            lines.append(f"  booktitle = {{{art['journal']}}},")
        else:
            lines.append(f"  journal = {{{art['journal']}}},")
        lines.append(f"  year = {{{art['year']}}},")
        if art.get("volume"):
            lines.append(f"  volume = {{{art['volume']}}},")
        if art.get("issue"):
            lines.append(f"  number = {{{art['issue']}}},")
        if art.get("page"):
            lines.append(f"  pages = {{{art['page']}}},")
        lines.append(f"  doi = {{{art['doi']}}},")
        lines.append(f"  url = {{https://doi.org/{art['doi']}}}")
        lines.append("}")
        lines.append("")

    for doc in tech_docs:
        lines.append(f"@misc{{{doc['cite_key']},")
        lines.append(f"  author = {{{doc['author']}}},")
        lines.append(f"  title = {{{{{doc['title']}}}}},")
        lines.append(f"  year = {{{doc['year']}}},")
        lines.append(f"  url = {{{doc['url']}}},")
        lines.append(f"  note = {{Truy cập ngày {doc['accessed']}}}")
        lines.append("}")
        lines.append("")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(lines), encoding="utf-8")


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    verified_articles: list[dict[str, Any]] = []

    print("=== Verifying Curated Candidate DOIs via CrossRef API ===")
    for item in CANDIDATE_ARTICLES:
        meta = verify_crossref_doi(item["doi"])
        if meta and meta["http_status"] == 200:
            meta["cite_key"] = item["cite_key"]
            meta["category"] = item["category"]
            meta["role_note"] = item["role_note"]
            verified_articles.append(meta)
            print(f"[OK] {meta['cite_key']}: {meta['first_author_family']} ({meta['year']}) - {meta['doi']}")
        else:
            print(f"[MISS] {item['doi']}")
        time.sleep(0.15)

    print("\n=== Searching OpenAlex & CrossRef for Regional Vietnam / SEA Solar ML Studies ===")
    extra = search_extra_regional_papers()
    for idx, meta in enumerate(extra, start=1):
        fam = re.sub(r"[^a-zA-Z]", "", meta["first_author_family"]).lower() or f"regional{idx}"
        cite_key = f"{fam}{meta['year']}solar{idx}"
        meta["cite_key"] = cite_key
        meta["category"] = "Vietnam / Southeast Asia Solar Forecasting"
        meta["role_note"] = "Regional tropical/monsoon solar radiation or PV forecasting study verified via CrossRef."
        verified_articles.append(meta)
        print(f"[EXTRA OK] {cite_key}: {meta['first_author_family']} ({meta['year']}) | {meta['title'][:70]}... | {meta['doi']}")

    print("\n=== Verifying Technical & Dataset Documentation URLs ===")
    verified_docs = verify_technical_urls(TECHNICAL_DOCS)
    for d in verified_docs:
        print(f"[URL {d['http_status']}] {d['cite_key']} -> {d['url']}")

    out_json = root / "references" / "verified_literature.json"
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(
        json.dumps({"articles": verified_articles, "technical_docs": verified_docs}, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )

    out_bib = root / "references" / "zotero_library.bib"
    export_bibtex(verified_articles, verified_docs, out_bib)
    print(f"\nSaved {len(verified_articles)} peer-reviewed articles and {len(verified_docs)} technical docs.")


if __name__ == "__main__":
    main()
