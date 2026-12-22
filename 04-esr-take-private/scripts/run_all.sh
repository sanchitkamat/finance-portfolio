#!/usr/bin/env bash
# Rebuild every deliverable from the scripts. Usage: bash run_all.sh <outdir>
set -euo pipefail
S="$(cd "$(dirname "$0")" && pwd)"
OUT="${1:-$S/..}"
W="$(mktemp -d)"
RECALC="$S/../../tools/recalc.py"
python3 "$S/build_model.py" "$W/ESR_1821_TakePrivate_LBO.xlsx"
python3 "$RECALC" "$W/ESR_1821_TakePrivate_LBO.xlsx"
NO_DT=1 python3 "$S/build_model.py" "$W/nodt.xlsx" >/dev/null
python3 "$RECALC" "$W/nodt.xlsx" >/dev/null
NODT_COPY="$W/nodt.xlsx" python3 "$S/compute_grids.py" "$W/ESR_1821_TakePrivate_LBO.xlsx" "$W/ESR_1821_TakePrivate_LBO_meta.json" >/dev/null
python3 "$S/case_outputs.py" "$W/nodt.xlsx" "$W/ESR_1821_TakePrivate_LBO_meta.json" "$W/cases.json"
python3 "$S/build_charts.py" "$W/ESR_1821_TakePrivate_LBO.xlsx" "$W/ESR_1821_TakePrivate_LBO_meta.json" "$W/ESR_1821_TakePrivate_LBO_grids.json" "$W/cases.json" "$W"
python3 "$S/build_memo.py" "$W" "$W/ESR_IC_Memo.docx"
python3 "$S/formula_audit.py" "$W/ESR_1821_TakePrivate_LBO.xlsx" "$W/ESR_1821_TakePrivate_LBO_meta.json" > "$W/formula_audit.txt" || true
mkdir -p "$OUT/charts"
cp "$W/ESR_1821_TakePrivate_LBO.xlsx" "$W/ESR_IC_Memo.docx" "$OUT"/
cp "$W"/chart*.png "$OUT/charts"/
cat "$W/formula_audit.txt"
echo "work dir: $W"
