"""Offline Vietnamese Academic Style & AI-Pattern Linter (`style_lint_vi.py`).

Purpose:
    Helps the student (and any reviewing model) pinpoint paragraphs in the `.docx` thesis that exhibit
    statistical or stylistic signatures typical of LLM-generated Vietnamese academic prose:
      1. Low sentence-length burstiness (CV = SD / Mean < 0.25 across >= 3 sentences) or overly long sentences (> 52 words).
      2. Overused Vietnamese LLM cliché / hyperbolic phrases ("triệt để", "sâu sắc", "rõ nét", "minh chứng", etc.).
      3. Dense inline code identifiers (`_t`, `_next`, `==`) inside narrative prose.
      4. Monolithic paragraphs (> 210 words) without natural rhythm breaks.

    Outputs an interactive color-coded HTML report (`ai_log/style_report.html`) and terminal summary.
    NOTE: This tool NEVER paraphrases or alters text automatically; it guides authentic human rewriting.

Usage:
    ..\.venv_da10\Scripts\python.exe tools/style_lint_vi.py [--docx <path.docx>]
"""

from __future__ import annotations

import argparse
import html
import json
import re
from pathlib import Path

import docx
import numpy as np

AI_CLICHES_VI = [
    "triệt để",
    "tuyệt đối",
    "khớp tuyệt đối",
    "minh chứng rõ ràng",
    "minh chứng thực nghiệm",
    "bài học khoa học sâu sắc",
    "sâu sắc",
    "đáng chú ý",
    "không chỉ",
    "đóng vai trò then chốt",
    "đóng vai trò cốt lõi",
    "rõ nét",
    "toàn diện",
    "vượt xa",
    "bước nhảy",
    "sức chịu đựng",
    "sụp đổ",
    "bức tường sai số",
    "chân lý tuyệt đối",
    "tường minh",
    "khẳng định mạnh mẽ",
    "trọn vẹn",
    "song hành với",
]

SENT_SPLIT_RE = re.compile(r"(?<=[.!?])\s+(?=[A-ZÀÁẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬĐÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÙÚỦŨỤƯỨỪỬỮỰỲÝỶỸỴ(•\"])")
CODE_TOKEN_RE = re.compile(r"\b[A-Za-z]+_[A-Za-z0-9_]+\b")


def split_sentences_vi(text: str) -> list[str]:
    # Protect common abbreviations like "TP.", "PGS.TS.", "et al.", "Mục 2.2."
    protected = (
        text.replace("et al.", "et_al")
        .replace("TP.", "TP")
        .replace("ThS.", "ThS")
        .replace("PGS.TS.", "PGSTS")
    )
    protected = re.sub(r"^(\d+\.\d+\.)", lambda m: m.group(1).replace(".", "_"), protected)
    parts = [s.strip() for s in SENT_SPLIT_RE.split(protected) if s.strip()]
    return parts if parts else [text.strip()]


def analyze_docx(docx_path: Path, out_html: Path, out_json: Path) -> dict:
    doc = docx.Document(str(docx_path))
    paras = [(i, p.style.name, p.text.strip()) for i, p in enumerate(doc.paragraphs) if p.text.strip()]

    # Focus on main content: PHẦN 1. MỞ ĐẦU -> before TÀI LIỆU THAM KHẢO
    start_idx = 0
    end_idx = len(paras)
    for idx, (_, _, txt) in enumerate(paras):
        if txt == "PHẦN 1. MỞ ĐẦU":
            start_idx = idx
        elif txt == "TÀI LIỆU THAM KHẢO" and idx > start_idx:
            end_idx = idx
            break

    current_section = "MỞ ĐẦU"
    records = []
    for p_no, st_name, txt in paras[start_idx:end_idx]:
        if st_name.startswith("Heading"):
            current_section = txt
            continue
        if st_name == "Caption" or txt.startswith(("Bảng ", "Hình ", "[GỢI Ý", "[QUAN TRỌNG")):
            continue

        words = txt.split()
        n_words = len(words)
        if n_words < 15:
            continue

        sents = split_sentences_vi(txt)
        sent_lens = [len(s.split()) for s in sents]
        mean_len = float(np.mean(sent_lens))
        sd_len = float(np.std(sent_lens))
        burstiness_cv = sd_len / mean_len if mean_len > 0 else 0.0
        max_sent_len = max(sent_lens)

        lower_txt = txt.lower()
        found_cliches = [c for c in AI_CLICHES_VI if c in lower_txt]
        code_tokens = sorted(set(CODE_TOKEN_RE.findall(txt)))

        flags = []
        risk_points = 0
        if max_sent_len > 55:
            flags.append(f"Câu rất dài ({max_sent_len} từ > 55 từ — nên tách thành 2–3 câu ngắn dài đan xen)")
            risk_points += 2
        elif mean_len > 42:
            flags.append(f"Độ dài câu TB cao ({mean_len:.1f} từ)")
            risk_points += 1

        if len(sents) >= 3 and burstiness_cv < 0.22:
            flags.append(f"Nhịp câu đều ({burstiness_cv:.2f} < 0,22 — văn AI thường đều nhịp, nên xen câu ngắn 12–18 từ)")
            risk_points += 2
        elif len(sents) == 1 and n_words > 50:
            flags.append("Cả đoạn chỉ có 1 câu dài duy nhất (nên tách câu)")
            risk_points += 2

        if found_cliches:
            flags.append(f"Cụm từ khuôn mẫu ({len(found_cliches)}): {', '.join(found_cliches)}")
            risk_points += len(found_cliches)

        if len(code_tokens) >= 4:
            flags.append(f"Nhiều tên biến lập trình trong lời văn ({len(code_tokens)}): {', '.join(code_tokens[:5])}")
            risk_points += 1

        if n_words > 220:
            flags.append(f"Đoạn khá dài ({n_words} từ — cân nhắc tách thành 2 đoạn)")
            risk_points += 1

        if risk_points >= 3:
            level = "HIGH"
            badge = "🔴 ƯU TIÊN VIẾT LẠI CAO"
            bg = "#fdecea"
        elif risk_points >= 1:
            level = "MEDIUM"
            badge = "🟠 NÊN CHỈNH NHỊP CÂU"
            bg = "#fff8e1"
        else:
            level = "LOW"
            badge = "🟢 NHỊP CÂU TỐT"
            bg = "#e8f5e9"

        records.append(
            {
                "para_index": p_no,
                "section": current_section,
                "n_words": n_words,
                "n_sentences": len(sents),
                "mean_sent_words": round(mean_len, 1),
                "max_sent_words": max_sent_len,
                "burstiness_cv": round(burstiness_cv, 2),
                "cliches": found_cliches,
                "code_tokens": code_tokens,
                "risk_points": risk_points,
                "level": level,
                "badge": badge,
                "bg": bg,
                "flags": flags,
                "preview": txt[:220] + ("..." if len(txt) > 220 else ""),
                "full_text": txt,
            }
        )

    summary = {
        "docx_analyzed": str(docx_path),
        "total_body_paragraphs": len(records),
        "high_priority_count": sum(1 for r in records if r["level"] == "HIGH"),
        "medium_priority_count": sum(1 for r in records if r["level"] == "MEDIUM"),
        "low_priority_count": sum(1 for r in records if r["level"] == "LOW"),
        "avg_sentence_words": round(float(np.mean([r["mean_sent_words"] for r in records])), 1) if records else 0.0,
        "avg_burstiness_cv": round(float(np.mean([r["burstiness_cv"] for r in records])), 2) if records else 0.0,
    }

    rows_html = []
    for r in records:
        flag_html = "<br/>".join(f"• {html.escape(fl)}" for fl in r["flags"]) if r["flags"] else "Không có cảnh báo."
        rows_html.append(
            f"""
            <tr style="background:{r['bg']}">
                <td><b>P{r['para_index']}</b><br/><small>{html.escape(r['section'])}</small></td>
                <td><b>{r['badge']}</b></td>
                <td style="text-align:center">{r['n_words']} từ / {r['n_sentences']} câu<br/>TB: {r['mean_sent_words']} | Max: {r['max_sent_words']}<br/>Burstiness CV: <b>{r['burstiness_cv']}</b></td>
                <td>{flag_html}</td>
                <td><small>{html.escape(r['preview'])}</small></td>
            </tr>
            """
        )

    html_doc = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8"/>
<title>Báo cáo Soát Văn phong & Nhịp câu Tiếng Việt — DA10</title>
<style>
body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 24px; color: #1f2937; }}
h1 {{ color: #0b3c5d; margin-bottom: 6px; }}
.summary {{ background: #f1f5f9; padding: 14px 18px; border-radius: 8px; margin-bottom: 18px; }}
table {{ width: 100%; border-collapse: collapse; font-size: 13.5px; }}
th, td {{ border: 1px solid #cbd5e1; padding: 8px 10px; vertical-align: top; }}
th {{ background: #1d4e89; color: white; text-align: left; }}
</style>
</head>
<body>
<h1>Báo cáo Soát Văn phong Học thuật & Nhịp câu Tiếng Việt (Hỗ trợ Tự viết lại)</h1>
<div class="summary">
  <b>Tệp phân tích:</b> <code>{html.escape(docx_path.name)}</code> &nbsp;|&nbsp;
  <b>Tổng số đoạn nội dung chính:</b> {summary['total_body_paragraphs']} &nbsp;|&nbsp;
  <b>🔴 Ưu tiên viết lại cao:</b> {summary['high_priority_count']} &nbsp;|&nbsp;
  <b>🟠 Nên chỉnh nhịp câu:</b> {summary['medium_priority_count']} &nbsp;|&nbsp;
  <b>🟢 Nhịp câu tốt:</b> {summary['low_priority_count']} &nbsp;|&nbsp;
  <b>Độ dài câu TB:</b> {summary['avg_sentence_words']} từ &nbsp;|&nbsp;
  <b>Burstiness CV TB:</b> {summary['avg_burstiness_cv']} (mục tiêu ≥ 0,32)
</div>
<table>
  <thead>
    <tr>
      <th style="width:13%">Đoạn / Phần</th>
      <th style="width:14%">Mức ưu tiên</th>
      <th style="width:15%">Thống kê câu</th>
      <th style="width:28%">Chẩn đoán cụ thể để bạn tự sửa</th>
      <th style="width:30%">Trích đoạn mở đầu</th>
    </tr>
  </thead>
  <tbody>
    {''.join(rows_html)}
  </tbody>
</table>
</body>
</html>
"""
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(html_doc, encoding="utf-8")
    out_json.write_text(json.dumps({"summary": summary, "paragraphs": records}, indent=2, ensure_ascii=False), encoding="utf-8")
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Vietnamese Academic Style & Burstiness Linter for DA10.")
    root = Path(__file__).resolve().parents[1]
    default_docx = root.parent / "DA10_3120225083_NguyenHuuLoc_v2_base.docx"
    if not default_docx.exists():
        default_docx = root.parent / "DA10_3120225083_NguyenHuuLoc" / "DA10_3120225083_NguyenHuuLoc.docx"
    parser.add_argument("--docx", type=Path, default=default_docx)
    args = parser.parse_args()

    out_html = root / "ai_log" / "style_report.html"
    out_json = root / "ai_log" / "style_report.json"
    summary = analyze_docx(args.docx.resolve(), out_html, out_json)
    print("Style Lint Summary:", json.dumps(summary, ensure_ascii=False))
    print(f"Saved HTML report to {out_html}")


if __name__ == "__main__":
    main()
