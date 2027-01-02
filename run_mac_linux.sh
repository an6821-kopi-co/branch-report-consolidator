#!/usr/bin/env bash
# Start the Branch Report Consolidator: ./run_mac_linux.sh  (or: bash run_mac_linux.sh)
# First run: sets up a private Python environment in .venv (about a minute). Later runs start at once.
set -e
cd "$(dirname "$0")"
PY="$(command -v python3 || command -v python || true)"
if [ -z "$PY" ] || ! "$PY" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)'; then
  echo "Python 3.11 or later is needed: https://www.python.org/downloads/"
  exit 1
fi
if ! "$PY" -c 'import tkinter' 2>/dev/null; then
  echo "This Python has no tkinter (the window toolkit). macOS: install Python from python.org."
  echo "Linux: install your distribution's python3-tk package, e.g. sudo apt install python3-tk"
  exit 1
fi
if [ ! -f .venv/installed.ok ]; then
  echo "First run: setting up, this takes about a minute..."
  "$PY" -m venv .venv
  .venv/bin/python -m pip install --quiet --upgrade pip
  REQ=requirements.txt; [ -f "$REQ" ] || REQ=../lib/requirements.txt   # course submission: requirements in lib/
  .venv/bin/python -m pip install --quiet -r "$REQ"
  touch .venv/installed.ok
fi
exec .venv/bin/python app.py "$@"
