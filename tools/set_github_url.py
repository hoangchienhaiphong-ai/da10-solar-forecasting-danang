"""Helper utility for the student to set their real GitHub repository URL and demo video link in README.md,
then re-package `_FileNguon.zip` cleanly before final upload.

Usage:
    ..\.venv_da10\Scripts\python.exe tools/set_github_url.py --github https://github.com/<user>/<repo> [--video https://youtu.be/...]
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from package_submission import package_all


def main() -> None:
    parser = argparse.ArgumentParser(description="Update real GitHub repo URL and/or demo video link in README.md.")
    parser.add_argument("--github", type=str, default="", help="Public GitHub repository URL (https://github.com/...)")
    parser.add_argument("--video", type=str, default="", help="3-minute demo video link or relative path in demo/")
    args = parser.parse_args()

    project_root = Path(__file__).resolve().parents[1]
    readme_path = project_root / "README.md"
    txt = readme_path.read_text(encoding="utf-8")

    if args.github:
        if not args.github.startswith("https://github.com/"):
            raise ValueError("GitHub URL must start with 'https://github.com/'")
        txt = re.sub(
            r"(- \*\*Kho mã GitHub công khai:\*\* ).*",
            rf"\1`{args.github}`",
            txt,
        )

    if args.video:
        txt = re.sub(
            r"(- \*\*Video demo 3 phút:\*\* ).*",
            rf"\1`{args.video}`",
            txt,
        )

    readme_path.write_text(txt, encoding="utf-8")
    package_all(project_root, commit_msg="Docs: Set verified student GitHub repo and/or demo video link")
    print("Updated README.md and rebuilt _FileNguon.zip.")


if __name__ == "__main__":
    main()
