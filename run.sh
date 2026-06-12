#!/usr/bin/env bash
# Portable launcher for macOS / Linux. Run:  ./run.sh
set -e
cd "$(dirname "$0")"

echo
echo "  ==================================================="
echo "    Divar House Scraper  -  any Iranian city"
echo "  ==================================================="
echo

# 1) Locate Python 3
PY=""
for c in python3 python; do
  if command -v "$c" >/dev/null 2>&1; then PY="$c"; break; fi
done
if [ -z "$PY" ]; then
  echo "Python 3 was not found."
  echo "  - macOS:  brew install python      (or install from python.org)"
  echo "  - Linux:  sudo apt install python3 python3-venv   (Debian/Ubuntu)"
  exit 1
fi
echo "Using Python: $PY"

# 2) Virtual environment (first run only)
if [ ! -x ".venv/bin/python" ]; then
  echo "Setting up a local environment (first run only)..."
  "$PY" -m venv .venv
fi
VPY=".venv/bin/python"

# 3) Dependencies (first run only)
if [ ! -f ".venv/.deps_ok" ]; then
  echo "Installing dependencies (first run only, needs internet)..."
  "$VPY" -m pip install --upgrade pip >/dev/null
  "$VPY" -m pip install -r requirements.txt
  touch ".venv/.deps_ok"
fi

# 4) Run (it asks which city, then scrapes)
export PYTHONIOENCODING=utf-8
export PYTHONUTF8=1
echo
"$VPY" divar_scraper.py
echo
echo "Finished. Your Excel file ( <City> - <date>.xlsx ) is in: $(pwd)"
