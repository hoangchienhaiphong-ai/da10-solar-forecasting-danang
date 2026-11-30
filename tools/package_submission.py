"""Freeze Git commit/tag, update README.md hash traceability, and build final 3-file submission folder."""

from __future__ import annotations

import re
import shutil
import subprocess
import zipfile
from pathlib import Path

SKIP_DIRS = {"tools", "__pycache__", ".pytest_cache", ".ipynb_checkpoints"}
SKIP_SUFFIXES = {".pyc", ".pyo"}
RELEASE_TAG = "v1.1.0"


def run_git(cwd: Path, args: list[str]) -> str:
    res = subprocess.run(["git"] + args, cwd=str(cwd), capture_output=True, text=True, check=True)
    return res.stdout.strip()


def package_all(project_root: Path, commit_msg: str | None = None) -> None:
    workspace_root = project_root.parent
    sub_dir = workspace_root / "DA10_3120225083_NguyenHuuLoc"
    sub_dir.mkdir(parents=True, exist_ok=True)

    docx_file = sub_dir / "DA10_3120225083_NguyenHuuLoc.docx"
    clean_docx_copy = workspace_root / "DA10_3120225083_NguyenHuuLoc_v2_clean.docx"
    pptx_file = sub_dir / "DA10_3120225083_NguyenHuuLoc_Slide.pptx"
    zip_file = sub_dir / "DA10_3120225083_NguyenHuuLoc_FileNguon.zip"
    pdf_file = project_root / "DA10_3120225083_NguyenHuuLoc.pdf"

    if clean_docx_copy.exists():
        try:
            shutil.copy2(clean_docx_copy, docx_file)
            print(f"Synced clean v2 Word file -> {docx_file}")
        except PermissionError:
            print(f"[NOTE] {docx_file.name} is currently open in Microsoft Word; close Word and re-run package_submission.py to overwrite it with {clean_docx_copy.name}.")

    assert docx_file.exists(), f"Missing {docx_file}"
    assert pptx_file.exists(), f"Missing {pptx_file}"
    assert pdf_file.exists(), f"Missing {pdf_file}"

    prereg_status = run_git(project_root, ["status", "--porcelain", "prereg/PreRegistration_DA10.md"])
    if prereg_status:
        raise RuntimeError("prereg/PreRegistration_DA10.md has uncommitted modifications — forbidden!")

    run_git(project_root, ["add", "-A"])
    status_all = run_git(project_root, ["status", "--porcelain"])
    if status_all:
        msg = commit_msg or "Audit Phase A: Clean Word/Slide formatting, comma decimals, verified claims & packaging"
        run_git(project_root, ["commit", "-m", msg])

    code_hash = run_git(project_root, ["rev-parse", "HEAD"])
    readme_path = project_root / "README.md"
    readme_txt = readme_path.read_text(encoding="utf-8")
    new_line = f"- **Commit đóng băng mã nguồn & kết quả:** `{code_hash}`"
    if re.search(r"- \*\*(?:Pipeline & Results Frozen Commit Hash|Commit đóng băng mã nguồn & kết quả):\*\* .*", readme_txt):
        readme_txt = re.sub(
            r"- \*\*(?:Pipeline & Results Frozen Commit Hash|Commit đóng băng mã nguồn & kết quả):\*\* .*",
            new_line,
            readme_txt,
        )
        readme_path.write_text(readme_txt, encoding="utf-8")

    if run_git(project_root, ["status", "--porcelain", "README.md"]):
        run_git(project_root, ["add", "README.md"])
        run_git(project_root, ["commit", "-m", f"Docs: Update frozen commit {code_hash[:10]} in README.md"])

    run_git(project_root, ["tag", "-f", "-a", RELEASE_TAG, "-m", f"DA10 reproducible submission {RELEASE_TAG}"])
    head_hash = run_git(project_root, ["rev-parse", "HEAD"])
    print(f"Git tag {RELEASE_TAG} -> HEAD {head_hash} (code commit {code_hash})")

    allowed_names = {docx_file.name, pptx_file.name, zip_file.name}
    for item in sub_dir.iterdir():
        if item.name not in allowed_names and not item.name.startswith("~$"):
            if item.is_file():
                try:
                    item.unlink()
                except PermissionError:
                    pass

    if zip_file.exists():
        zip_file.unlink()

    with zipfile.ZipFile(zip_file, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for path in sorted(project_root.rglob("*")):
            rel = path.relative_to(project_root)
            if any(part in SKIP_DIRS for part in rel.parts):
                continue
            if path.name.startswith("~$") or path.name.startswith("_tmp_"):
                continue
            if path.suffix.lower() in SKIP_SUFFIXES:
                continue
            if path.is_file():
                zf.write(path, arcname=rel.as_posix())

    final_items = sorted(p.name for p in sub_dir.iterdir() if not p.name.startswith("~$"))
    assert final_items == sorted(allowed_names), f"Submission folder must have exact 3 files, found: {final_items}"
    print(f"Created {zip_file} ({zip_file.stat().st_size / (1024*1024):.2f} MB) | Top-level files: {final_items}")


if __name__ == "__main__":
    package_all(Path(__file__).resolve().parents[1])
