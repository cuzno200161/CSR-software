#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

PYTHON="${PYTHON:-python3}"
VENV_DIR="${VENV_DIR:-.venv}"

if [[ ! -d "$VENV_DIR" ]]; then
  "$PYTHON" -m venv "$VENV_DIR"
fi

# shellcheck disable=SC1091
source "$VENV_DIR/bin/activate"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

rm -rf build dist
pyinstaller --noconfirm CSR-G-Opt.spec

echo
echo "Build complete: dist/CSR-G-Opt.app"
echo "Open with: open dist/CSR-G-Opt.app"
echo "If Gatekeeper blocks it: right-click the app -> Open"
