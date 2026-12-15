#!/bin/bash
# Usage (from WSL): run_validation.sh <PBIDesktop PID> [catalog]
# Runs validation_queries.dax against a Power BI Desktop instance that has FPA_Dashboard.pbip open and refreshed,
# saves the raw results to 08_Testing/PowerBI_DAX_Output.txt, then compares them with Excel (validate_powerbi.py).
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"; ROOT="$(cd "$HERE/../.." && pwd)"
T="$(wslpath -w "$HERE/pbi_tools.ps1")"; Q="$(wslpath -w "$HERE/validation_queries.dax")"
CAT=(); [ -n "$2" ] && CAT=(-Catalog "$2")
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$T" -Action queryfile -ProcId "$1" "${CAT[@]}" -File "$Q" | tr -d '\r' > "$ROOT/08_Testing/PowerBI_DAX_Output.txt"
python3 "$HERE/validate_powerbi.py"
