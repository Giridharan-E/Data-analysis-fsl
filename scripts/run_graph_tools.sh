#!/bin/bash
# Run graphedexcel (stats only) on every output workbook. Slow: ~3 min each.
cd "$(dirname "$0")/.."
for f in data/output/*.xlsx; do
  n=$(basename "$f" .xlsx | tr " ,&'()" "______")
  echo "== $f" > "analysis/graphs/${n}_graphedexcel.txt"
  timeout 900 .venv/Scripts/graphedexcel.exe "$f" -d -n >> "analysis/graphs/${n}_graphedexcel.txt" 2>&1
  echo "done $n"
done
