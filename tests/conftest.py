"""Make the app's code importable for every test, whichever layout the tests run from.

In the repository the code sits one level above tests/. In the course submission layout (src/, test/, data/,
...) it sits in src/ beside this folder. Every test also adds this folder itself, for helpers.py and
evaluate.py, so shared test helpers are found in both layouts.
"""
import sys
from pathlib import Path

_HERE = Path(__file__).resolve().parent
for _code in (_HERE.parent / "src", _HERE.parent):
    if (_code / "validate.py").exists():
        sys.path.insert(0, str(_code))
        break
sys.path.insert(0, str(_HERE))
