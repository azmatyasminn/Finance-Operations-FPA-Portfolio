#!/usr/bin/env bash
# Rebuild and test the Excel model end to end (run from WSL on the Windows PC that has Excel).
#   1. build_excel_model.py      -> workbook with live formulas (openpyxl)
#   2. excel_calculate_values.ps1 -> Microsoft Excel calculates every formula (read-only) and exports results
#   3. store_excel_values.py     -> Excel's results stored in the .xlsx as cached values
#   4. test_excel_model.py       -> independent Python recomputation vs Excel's values
# Needs: python3 with openpyxl (pip install openpyxl, or set PYTHONPATH), Windows Excel, powershell.exe.
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
XLSX="$HERE/../Finance_FPA_Model_FY2025-26.xlsx"
TSV_WIN="$(powershell.exe -NoProfile -Command '[IO.Path]::Combine($env:TEMP, "fpa_excel_values.tsv")' | tr -d '\r')"
TSV="$(wslpath "$TSV_WIN")"
python3 "$HERE/build_excel_model.py"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$(wslpath -w "$HERE/excel_calculate_values.ps1")" \
    -Path "$(wslpath -w "$XLSX")" -Out "$TSV_WIN" | tr -d '\r'
python3 "$HERE/store_excel_values.py" "$XLSX" "$TSV"
python3 "$HERE/test_excel_model.py"
