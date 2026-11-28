#!/bin/bash
set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$PROJECT_DIR"

# Locate Python 3 across standard macOS & Homebrew paths
PYTHON_BIN=""
for candidate in python3 /opt/homebrew/bin/python3 /usr/local/bin/python3 /Library/Frameworks/Python.framework/Versions/Current/bin/python3; do
  if command -v "$candidate" >/dev/null 2>&1; then
    PYTHON_BIN="$(command -v "$candidate")"
    break
  fi
done

if [ -z "$PYTHON_BIN" ]; then
  osascript -e 'display alert "Python 3 not found" message "Please download RTL-Fixer-macOS.zip from GitHub Releases (no Python needed), or install Python 3 from python.org / Homebrew."'
  exit 1
fi

if [ ! -x ".venv/bin/python" ]; then
  echo "Setting up local virtual environment (first run only)..."
  "$PYTHON_BIN" -m venv .venv
  .venv/bin/pip install --upgrade pip -q
  .venv/bin/pip install -r requirements.txt -q
fi

exec .venv/bin/python app.py
