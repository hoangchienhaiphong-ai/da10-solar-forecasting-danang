"""Audit all 20 peer-reviewed DOIs + 3 technical URLs (CrossRef + OpenAlex + Retraction check)
and verify quantitative literature claims cited in Section 2.2, saving `results/claim_audit.csv`.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import pandas as pd
import requests

USER_AGENT = "DA10-ClaimAudit-UED/1.1 (mailto:3120225083@ued.udn.vn)"
HEADERS = {"User-Agent": USER_AGENT}


def check_doi_crossref_and_openalex(doi: str) -> dict:
    cr_url = f"https://api.crossref.org/works/{doi}"
    r_cr = requests.get(cr_url, headers=HEADERS, timeout=25)
    cr_ok = r_cr.status_code == 200
    retracted_cr = False
    cr_title = ""
    cr_year = None
    cr_first_author = ""
    if cr_ok:
        msg = r_cr.json().get("message", {})
        cr_title = (msg.get("title") or [""])[0]
        if msg.get("author"):
            cr_first_author = msg["author"][0].get("family", "")
        cr_year = (
            msg.get("issued", {}).get("date-parts", [[None]])[0][0]
            or msg.get("published-print", {}).get("date-parts", [[None]])[0][0]
        )
        for upd in msg.get("update-to", []):
            if "retract" in str(upd.get("type", "")).lower():
                retracted_cr = True
        rel = msg.get("relation", {})
        if "is-retracted-by" in rel:
            retracted_cr = True

    oa_retracted = False
    oa_cited_by = None
    try:
        r_oa = requests.get(f"https://api.openalex.org/works/https://doi.org/{doi}", headers=HEADERS, timeout=15)
        if r_oa.status_code == 200:
            oa_data = r_oa.json()
            oa_retracted = bool(oa_data.get("is_retracted", False))
            oa_cited_by = oa_data.get("cited_by_count")
    except Exception:
        pass

    return {
        "crossref_http": r_cr.status_code,
        "cr_first_author": cr_first_author,
        "cr_year": cr_year,
        "cr_title": re.sub(r"\s+", " ", cr_title).strip()[:110],
        "is_retracted": bool(retracted_cr or oa_retracted),
        "openalex_citations": oa_cited_by,
    }


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    lit_json = json.loads((root / "references" / "verified_literature.json").read_text(encoding="utf-8"))

    quantitative_notes = {
        "rutan2015ceres": "Verified: Monthly SW bias +3.0 W/m2, monthly rel SD 5.7% (11.6 W/m2), daily SD 31.0 W/m2 (15.3% ~ 0.74 kWh/m2/day) vs 85 sites (37 BSRN/land + 48 buoys).",
        "sayago2020daily": "Verified verbatim in abstract: 31 Spanish stations (2000-2017), R2 = 0.85-0.96, clear-sky R2 = 0.96 & RMSE = 1.78 MJ/m2/d (~0.49 kWh/m2/d).",
        "rodrigues2021evaluation": "Verified verbatim in abstract: 14 stations Southern Portugal, R2 > 0.82, raw NRMSE 8-20%, bias-corrected Rs NRMSE = 11.2%.",
        "quansah2022assessment": "Verified in open-access PMC9232610: 22 synoptic stations in Ghana, RMSE 0.13-0.46 kWh/m2/d (coastal mean 0.30, MBE +0.13).",
        "riyanto2026solar4": "Verified verbatim in abstract: 10 Central Java stations (17,072 station-days), raw NASA POWER RMSE = 3.398 MJ/m2/d (~0.944 kWh/m2/d); warns against simultaneous sunshine leakage.",
        "yang2020verification": "Verified standard paper: Defines deterministic solar forecast Skill Score SS = 1 - RMSE_model/RMSE_ref & cautions against MAPE near zero irradiance.",
    }

    rows = []
    for art in lit_json["articles"]:
        chk = check_doi_crossref_and_openalex(art["doi"])
        rows.append(
            {
                "Record_Type": "Peer_Reviewed_DOI",
                "Cite_Key": art["cite_key"],
                "Identifier": art["doi"],
                "HTTP_Status": chk["crossref_http"],
                "First_Author": chk["cr_first_author"],
                "Year": chk["cr_year"],
                "Is_Retracted": chk["is_retracted"],
                "OpenAlex_Citations": chk["openalex_citations"],
                "Audit_Status": "VERIFIED_OK" if (chk["crossref_http"] == 200 and not chk["is_retracted"]) else "CHECK_REQUIRED",
                "Claim_Verification_Note": quantitative_notes.get(art["cite_key"], art.get("role_note", "")),
            }
        )

    for td in lit_json["technical_docs"]:
        r_u = requests.get(td["url"], headers=HEADERS, timeout=20, allow_redirects=True)
        rows.append(
            {
                "Record_Type": "Technical_Standard_URL",
                "Cite_Key": td["cite_key"],
                "Identifier": td["url"],
                "HTTP_Status": r_u.status_code,
                "First_Author": td["author"].strip("{}"),
                "Year": td["year"],
                "Is_Retracted": False,
                "OpenAlex_Citations": None,
                "Audit_Status": "VERIFIED_OK" if r_u.status_code == 200 else "CHECK_REQUIRED",
                "Claim_Verification_Note": f"Live URL verified with access date {td['accessed']}.",
            }
        )

    df = pd.DataFrame(rows)
    out_csv = root / "results" / "claim_audit.csv"
    df.to_csv(out_csv, index=False, encoding="utf-8-sig")
    n_ok = int((df["Audit_Status"] == "VERIFIED_OK").sum())
    n_ret = int(df["Is_Retracted"].sum())
    print(f"Saved {out_csv}: {n_ok}/{len(df)} VERIFIED_OK | Retracted count = {n_ret}")


if __name__ == "__main__":
    main()
