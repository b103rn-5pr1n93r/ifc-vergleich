#!/bin/bash
cd "$(dirname "$0")"
PY=python3
if ! $PY -c "import ifcopenshell, pandas, openpyxl" 2>/dev/null; then
  echo "Pakete werden installiert, das dauert beim ersten Start einige Minuten ..."
  $PY -m pip install --user -r requirements.txt || { echo "Installation fehlgeschlagen. Ist Python 3.10+ installiert?"; read -n1; exit 1; }
fi
$PY vergleich_app.py
