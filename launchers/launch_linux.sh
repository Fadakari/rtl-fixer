#!/usr/bin/env bash
set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$PROJECT_DIR"

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 is not installed. Please install python3 or download RTL-Fixer-Linux from GitHub Releases."
  read -r -p "Press Enter to exit..."
  exit 1
fi

if [ ! -x ".venv/bin/python" ]; then
  echo "Setting up local virtual environment (first run only)..."
  python3 -m venv .venv
  .venv/bin/pip install --upgrade pip -q
  .venv/bin/pip install -r requirements.txt -q
fi

exec .venv/bin/python app.py
