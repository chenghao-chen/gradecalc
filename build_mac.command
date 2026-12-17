#!/bin/bash
# Builds dist/GradeCalculator for macOS. Double-click this file in Finder (or run it in Terminal).
cd "$(dirname "$0")" || exit 1
set -e
if ! command -v python3 >/dev/null; then
  echo "Python 3 was not found. Install Python 3.10-3.13 from python.org and try again."; read -r -p "Press Enter to close"; exit 1
fi
if [ ! -d .build-venv ]; then
  echo "Creating a build environment..."
  python3 -m venv .build-venv
fi
source .build-venv/bin/activate
echo "Installing packages (first run takes a few minutes)..."
python -m pip install --upgrade pip >/dev/null
python -m pip install -r requirements.txt pyinstaller pytest
echo "Running the tests..."
python -m pytest -q tests || { echo "Tests failed; not building."; read -r -p "Press Enter to close"; exit 1; }
echo "Building..."
pyinstaller --noconfirm --clean gradecalc.spec
echo
echo "Done: $(pwd)/dist/GradeCalculator  (double-click it to start the app)"
read -r -p "Press Enter to close"
