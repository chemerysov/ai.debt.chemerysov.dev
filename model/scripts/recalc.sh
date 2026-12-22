#!/usr/bin/env bash
# Rebuilds the workbook, has Excel calculate a copy in the background, and installs the rebuilt file with those results.
set -euo pipefail
cd "$(dirname "$0")"; W="$(mktemp -d)"
uv run -q --with openpyxl python build_model.py "$W/new.xlsx"
cp "$W/new.xlsx" "$W/calc.xlsx"; open -g -a "Microsoft Excel" "$W/calc.xlsx"; sleep 6
osascript -e 'with timeout of 90 seconds' -e 'tell application "Microsoft Excel"' -e 'calculate full' -e 'save workbook "calc.xlsx"' -e 'close workbook "calc.xlsx" saving no' -e 'end tell' -e 'end timeout'
uv run -q --with openpyxl python xlcalc.py test "$W/calc.xlsx"
uv run -q --with openpyxl python carry_results.py "$W/calc.xlsx" "$W/new.xlsx" "$W/out.xlsx"
cp "$W/out.xlsx" ../ai_data_center_debt.xlsx; cp "$W/refs.json" ../refs.json; rm -r "$W"
