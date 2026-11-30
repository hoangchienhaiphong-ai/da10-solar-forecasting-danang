"""Freeze Git commit/tag, update README.md hash traceability, and build final 3-file submission folder."""

from __future__ import annotations

import re
import subprocess
import zipfile
from pathlib import Path

SKIP_DIRS = {"__pycache__", ".pytest_cache", ".ipynb_checkpoints"}
SKIP_SUFFIXES = {".pyc", ".pyo"}


def run_git(cwd: Path, args: list[str]) -> str:
    res = subprocess.run(["git"] + args, cwd=str(cwd), capture_output=True, text=True, check=True)
    return res.stdout.strip()


def package_all(project_root: Path) -> None:
    sub_dir = project_root.parent / "DA10_3120225083_NguyenHuuLoc"
    sub_dir.mkdir(parents=True, exist_ok=True)

    # Ensure only the 3 allowed top-level artifacts exist in sub_dir
    docx_file = sub_dir / "DA10_3120225083_NguyenHuuLoc.docx"
    pptx_file = sub_dir / "DA10_3120225083_NguyenHuuLoc_Slide.pptx"
    zip_file = sub_dir / "DA10_3120225083_NguyenHuuLoc_FileNguon.zip"
    pdf_file = project_root / "DA10_3120225083_NguyenHuuLoc.pdf"

    assert docx_file.exists(), f"Missing {docx_file}"
    assert pptx_file.exists(), f"Missing {pptx_file}"
    assert pdf_file.exists(), f"Missing {pdf_file}"

    # Stage all source/results/docs EXCEPT prereg/PreRegistration_DA10.md (which must preserve root commit timestamp!)
    prereg_status = run_git(project_root, ["status", "--porcelain", "prereg/PreRegistration_DA10.md"])
    if prereg_status:
        raise RuntimeError("prereg/PreRegistration_DA10.md has uncommitted modifications — forbidden!")

    run_git(project_root, ["add", "-A"])
    status_all = run_git(project_root, ["status", "--porcelain"])
    if status_all:
        run_git(
            project_root,
            ["commit", "-m", "Phase 2 & 3: Complete leakage-free benchmark, cards, thesis PDF & verification suite"],
        )

    code_hash = run_git(project_root, ["rev-parse", "HEAD"])
    readme_path = project_root / "README.md"
    readme_txt = readme_path.read_text(encoding="utf-8")
    new_line = f"- **Pipeline & Results Frozen Commit Hash:** `{code_hash}`"
    readme_txt = re.sub(
        r"- \*\*Pipeline & Results Frozen Commit Hash:\*\* .*",
        new_line,
        readme_txt,
    )
    readme_path.write_text(readme_txt, encoding="utf-8")

    if run_git(project_root, ["status", "--porcelain", "README.md"]):
        run_git(project_root, ["add", "README.md"])
        run_git(project_root, ["commit", "-m", f"Docs: Record frozen pipeline commit {code_hash[:10]} in README.md"])

    run_git(project_root, ["tag", "-f", "-a", "v1.0.0", "-m", "Final DA10 reproducible submission v1.0.0"])
    head_hash = run_git(project_root, ["rev-parse", "HEAD"])
    print(f"Git tag v1.0.0 -> HEAD {head_hash} (frozen code commit {code_hash})")

    # Clean any stray files in sub_dir so strictly 3 files remain
    allowed_names = {docx_file.name, pptx_file.name, zip_file.name}
    for item in sub_dir.iterdir():
        if item.name not in allowed_names:
            if item.is_file():
                item.unlink()

    # Build _FileNguon.zip with clean root structure (including .git for full timestamp auditability!)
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

    print(f"Created {zip_file} ({zip_file.stat().st_size / (1024*1024):.2f} MB)")


if __name__ == "__main__":
    package_all(Path(__file__).resolve().parents[1])
