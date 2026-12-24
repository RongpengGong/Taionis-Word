"""Install a private copy for Codex, Claude Code or DeepSeek Harness, without replacing an existing skill."""

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "agent", nargs="?", choices=("codex", "claude", "dsh"), default="codex"
    )
    parser.add_argument(
        "--preview",
        action="store_true",
        help="Also install pypdfium2 and Pillow. Install LibreOffice separately.",
    )
    a = parser.parse_args()
    if sys.version_info < (3, 9):
        sys.exit("Python 3.9+ required")
    here = Path(__file__).resolve().parent
    target = (
        {
            "codex": Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex"),
            "claude": Path.home() / ".claude",
            "dsh": Path.home() / ".agents",
        }[a.agent]
        / "skills"
        / "taionis-word"
    )
    if target.exists() and target.resolve() != here:
        sys.exit(f"Already exists. No changes made: {target}")
    try:
        from lxml import etree  # noqa: F401
    except ImportError:
        subprocess.run(
            [
                sys.executable,
                "-m",
                "pip",
                "install",
                "-r",
                str(here / "requirements.txt"),
            ],
            check=True,
        )
    if a.preview:
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "pypdfium2>=4.20", "Pillow>=9"],
            check=True,
        )
    if here != target.resolve():
        shutil.copytree(
            here,
            target,
            ignore=shutil.ignore_patterns(
                "__pycache__", ".git", ".DS_Store", ".ruff_cache", "*.pyc", ".venv"
            ),
        )
    subprocess.run(
        [sys.executable, str(target / "scripts" / "word_session.py"), "doctor"],
        check=True,
    )
    print(f"Installed {target}. Start a new chat and invoke taionis-word.")


if __name__ == "__main__":
    main()
