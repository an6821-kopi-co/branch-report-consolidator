"""
packaging/build_app.py - turn the project into a double-click app for people without Python.

    python packaging/build_app.py build --version v1.0.0     # PyInstaller -> dist/BranchReportConsolidator/
    python packaging/build_app.py zip   --version v1.0.0     # -> dist/BranchReportConsolidator-v1.0.0-windows.zip

GitHub Actions runs both on a Windows machine when a Release is published (.github/workflows/release.yml),
checks the packaged app with --selftest in between, and attaches the zip to the Release.

The .exe holds Python and the code. The rules (config.yaml, setups/) and the examples stay as ordinary
files next to it, so HQ can still open and edit config.yaml: the app looks for them beside the .exe.
"""

from __future__ import annotations

import argparse
import importlib.util
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
NAME = "BranchReportConsolidator"
DIST = ROOT / "dist"
APP_DIR = DIST / NAME

README_TXT = """Branch Report Consolidator {version}

1. Double-click {exe}.
   Windows may say "Windows protected your PC" because the app isn't code-signed (signing costs money).
   Click "More info", then "Run anyway". It only happens the first time.
2. The app opens on an example week. Press Validate, look through the tabs, then press "Build all three".
3. "Open an example" switches between the cafe chain (Kopi & Co) and the mini-mart chain (GreenBasket).
4. To use your own data, press Browse next to "Input folder". USER_GUIDE.md explains the folder layout.

Keep the files in this folder together: config.yaml holds the rules, setups/ the mini-mart rules,
examples/ the example data. The app writes its log to the logs folder here.

Source code, tests and documentation: https://github.com/an6821-kopi-co/branch-report-consolidator
"""


def build(version: str) -> None:
    if APP_DIR.exists():
        shutil.rmtree(APP_DIR)
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
           "--name", NAME,
           "--collect-data", "docx", "--collect-data", "pptx",    # their built-in Word/PowerPoint templates
           "--distpath", str(APP_DIR), "--workpath", str(DIST / "build"), "--specpath", str(DIST)]
    # python-docx and python-pptx find those templates via paths like pptx/oxml/../templates. Inside a one-file
    # app the code folders don't exist (the code is in an archive), so '..' fails on Mac and Linux. Shipping one
    # small file into each such folder makes the folder exist. (Found by --selftest on the first build.)
    for pkg, sub in (("pptx", "oxml"), ("pptx", "shapes"), ("docx", "parts")):
        src = Path(importlib.util.find_spec(pkg).origin).parent / sub / "__init__.py"
        cmd += ["--add-data", f"{src}{os.pathsep}{pkg}/{sub}"]
    if sys.platform.startswith("win"):            # mailer imports Outlook's library only when it is used, so
        cmd += ["--hidden-import", "win32com.client"]  # PyInstaller can't see it: name it
    cmd.append(str(ROOT / "app.py"))
    print(" ".join(cmd))
    subprocess.run(cmd, check=True, cwd=ROOT)
    # Files that stay editable beside the .exe
    shutil.copy(ROOT / "config.yaml", APP_DIR / "config.yaml")
    shutil.copytree(ROOT / "setups", APP_DIR / "setups")
    shutil.copytree(ROOT / "examples", APP_DIR / "examples",
                    ignore=shutil.ignore_patterns("reports", "_facilitator_only", "*.bak"))
    for doc in ("USER_GUIDE.md", "LICENSE"):
        if (ROOT / doc).exists():
            shutil.copy(ROOT / doc, APP_DIR / doc)
    exe = NAME + (".exe" if sys.platform.startswith("win") else "")
    (APP_DIR / "README.txt").write_text(README_TXT.format(version=version, exe=exe), encoding="utf-8")
    print(f"Built {APP_DIR / exe}")


def make_zip(version: str) -> Path:
    for leftover in ("selftest.txt", "logs"):
        p = APP_DIR / leftover
        if p.is_dir():
            shutil.rmtree(p)
        elif p.exists():
            p.unlink()
    plat = {"Windows": "windows", "Darwin": "mac", "Linux": "linux"}[platform.system()]
    base = DIST / f"{NAME}-{version}-{plat}"
    path = shutil.make_archive(str(base), "zip", root_dir=DIST, base_dir=NAME)
    print(f"Zipped {path}")
    return Path(path)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("step", choices=["build", "zip"])
    ap.add_argument("--version", default="dev")
    a = ap.parse_args()
    build(a.version) if a.step == "build" else make_zip(a.version)
