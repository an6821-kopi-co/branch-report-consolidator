"""
packaging/build_app.py - turn the project into a double-click app for people without Python.

    python packaging/build_app.py build --version v1.0.0     # PyInstaller -> dist/BranchReportConsolidator/
    python packaging/build_app.py zip   --version v1.0.0     # -> dist/BranchReportConsolidator-v1.0.0-windows.zip
                                                              #    + dist/SHA256SUMS.txt (zip and .exe)

GitHub Actions runs both on a Windows machine when a Release is published (.github/workflows/release.yml),
checks the packaged app with --selftest in between, and attaches the zip to the Release.

The .exe holds Python and the code. The rules (config.yaml, setups/) and the examples stay as ordinary
files next to it, so HQ can still open and edit config.yaml: the app looks for them beside the .exe.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
# Repository layout: code and examples/ at ROOT. Course submission layout: this file is in lib/packaging/, the
# code in src/ and the examples in data/examples/.
SRC = ROOT if (ROOT / "app.py").exists() else ROOT.parent / "src"
EXAMPLES_SRC = SRC / "examples" if (SRC / "examples").is_dir() else SRC.parent / "data" / "examples"
NAME = "BranchReportConsolidator"
DIST = ROOT / "dist"
APP_DIR = DIST / NAME

README_TXT = """Branch Report Consolidator {version}

1. Double-click {exe}.
   Windows may say "Windows protected your PC" because the app isn't code-signed (signing costs money).
   Click "More info", then "Run anyway". It only happens the first time.
2. The app opens on an example week. Press Validate, look through the tabs, then "Open workbook", "Open outlet notes" and "Open flash deck" (Validate builds them all).
3. "Open an example" switches between the cafe chain (Kopi & Co) and the mini-mart chain (GreenBasket).
4. To use your own data, press Browse next to "Input folder". USER_GUIDE.md explains the folder layout.

Keep the files in this folder together: config.yaml holds the rules, setups/ the mini-mart rules,
examples/ the example data. The app writes its log to the logs folder here.

Check that your copy is genuine (it takes a minute; see "Verify your download" in the README):
   In PowerShell, in this folder:   Get-FileHash .\\{exe}
   The result must match the {exe} line in SHA256SUMS.txt on the release page:
   https://github.com/an6821-kopi-co/branch-report-consolidator/releases/tag/{version}
   This build's SHA-256: {exe_hash}
   (Matching this line only proves the file matches this README. Compare with the release page, which
   GitHub serves, to know nobody has swapped both.)

Source code, tests and documentation: https://github.com/an6821-kopi-co/branch-report-consolidator
"""


def sha256(path: Path) -> str:
    """SHA-256 of a file, read in 1 MB chunks so a large .exe or zip is never loaded into memory at once. These
    hashes go in README.txt and SHA256SUMS.txt so anyone can check their download is the one CI built.
    """
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def build(version: str) -> None:
    """Build the one-file app with PyInstaller and lay out the folder that ships with it. One file was chosen so
    users can't break the app by moving parts of it. config.yaml, the setups and the examples stay as ordinary
    files beside the .exe, so HQ can still change rules and thresholds without a rebuild. README.txt records
    the .exe's hash.
    """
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
    cmd.append(str(SRC / "app.py"))
    print(" ".join(cmd))
    subprocess.run(cmd, check=True, cwd=ROOT)
    # Files that stay editable beside the .exe
    shutil.copy(SRC / "config.yaml", APP_DIR / "config.yaml")
    shutil.copytree(SRC / "setups", APP_DIR / "setups")
    shutil.copytree(EXAMPLES_SRC, APP_DIR / "examples",
                    ignore=shutil.ignore_patterns("reports", "_facilitator_only", "*.bak"))
    for doc in ("USER_GUIDE.md", "LICENSE"):
        if (ROOT / doc).exists():
            shutil.copy(ROOT / doc, APP_DIR / doc)
    exe = NAME + (".exe" if sys.platform.startswith("win") else "")
    (APP_DIR / "README.txt").write_text(README_TXT.format(version=version, exe=exe, exe_hash=sha256(APP_DIR / exe)),
                                        encoding="utf-8")
    print(f"Built {APP_DIR / exe}")


def make_zip(version: str) -> Path:
    """Zip the built app folder for the release, named with the version and platform. Leftovers from the
    self-test (its log and result file) are removed first, so every download starts clean and contains nothing
    from the build machine. SHA256SUMS.txt is then written beside the zip.
    """
    for leftover in ("selftest.txt", "logs"):
        p = APP_DIR / leftover
        if p.is_dir():
            shutil.rmtree(p)
        elif p.exists():
            p.unlink()
    plat = {"Windows": "windows", "Darwin": "mac", "Linux": "linux"}[platform.system()]
    base = DIST / f"{NAME}-{version}-{plat}"
    path = Path(shutil.make_archive(str(base), "zip", root_dir=DIST, base_dir=NAME))
    print(f"Zipped {path}")
    write_checksums(path, version)
    return path


def write_checksums(zip_path: Path, version: str) -> Path:
    """SHA256SUMS.txt (the sha256sum format, so `sha256sum -c` works) for the zip and the .exe inside it, plus
    the same lines as Markdown for the release notes. Both are published with the Release."""
    exe = next(p for p in APP_DIR.iterdir() if p.is_file() and p.name.startswith(NAME) and p.suffix in (".exe", ""))
    lines = [(sha256(zip_path), zip_path.name), (sha256(exe), exe.name)]
    out = DIST / "SHA256SUMS.txt"
    out.write_text("".join(f"{h}  {n}\n" for h, n in lines), encoding="utf-8")
    (DIST / "release_hashes.md").write_text(
        "\n\n### Verify your download\n\nSHA-256 fingerprints of this release (also in SHA256SUMS.txt):\n\n"
        "| File | SHA-256 |\n|---|---|\n" + "".join(f"| {n} | `{h}` |\n" for h, n in lines) +
        f"\nIn PowerShell: `Get-FileHash .\\{exe.name}` (or `Get-FileHash .\\{zip_path.name}`), and compare with the "
        "table. The build is also signed by GitHub with a build attestation, which proves it was built by this "
        "repository's release workflow from the tagged commit: `gh attestation verify "
        f"{zip_path.name} -R an6821-kopi-co/branch-report-consolidator`.\n", encoding="utf-8")
    for h, n in lines:
        print(f"SHA-256 {h}  {n}")
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("step", choices=["build", "zip"])
    ap.add_argument("--version", default="dev")
    a = ap.parse_args()
    build(a.version) if a.step == "build" else make_zip(a.version)
