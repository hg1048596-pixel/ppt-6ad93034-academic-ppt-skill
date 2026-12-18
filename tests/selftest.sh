#!/usr/bin/env bash
set -euo pipefail

# Local self-test runner for weekly-skill (pptkit.py)
# Usage: bash tests/selftest.sh [PYTHON_BIN] [LOCALTEST_DIR]

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
ROOT_DIR="$(cd "$SKILL_DIR/.." && pwd)"

PY="${1:-$ROOT_DIR/.venv/bin/python}"
if [ ! -x "$PY" ]; then
  PY="$(command -v python3)"
fi
BASE="${2:-$ROOT_DIR/localtest}"

echo "[1/5] Generating synthetic fixtures in $BASE/input ..."
"$PY" "$SKILL_DIR/tests/make_fixtures.py" --out-input "$BASE/input"

if [ ! -f "$BASE/input/paper.pdf" ]; then
  echo "NOTE: $BASE/input/paper.pdf not found; skipping PDF-dependent checks."
  exit 0
fi

echo "[2/5] Running inspect (PyMuPDF) ..."
"$PY" "$SKILL_DIR/scripts/pptkit.py" inspect \
  --input "$BASE/input" --work "$BASE/work" --output "$BASE/output" >/dev/null

echo "[3/5] Running generate mode pipeline ..."
"$PY" "$SKILL_DIR/scripts/pptkit.py" run \
  --plan "$SKILL_DIR/examples/example-deck_plan.generate.json" \
  --input "$BASE/input" --work "$BASE/work" --output "$BASE/output_sh"

echo "[4/5] Running edit mode pipeline ..."
mkdir -p "$BASE/input_edit/artifacts"
cp "$BASE/input/paper.pdf" "$BASE/input_edit/paper.pdf"
cp "$BASE/input/material.json" "$BASE/input_edit/material.json"
cp "$BASE/input/artifacts/"* "$BASE/input_edit/artifacts/"
"$PY" -c '
import json, sys
in_dir, ed_dir = sys.argv[1], sys.argv[2]
c = json.load(open(f"{in_dir}/case.json")); c["mode"] = "edit"
json.dump(c, open(f"{ed_dir}/case.json", "w"), indent=2)
w = json.load(open(f"{in_dir}/artifacts/slide-workorder.json"))
w["mode"] = "edit"; w["target_slide_count"] = 4; w["duration_min"] = 5
json.dump(w, open(f"{ed_dir}/artifacts/slide-workorder.json", "w"), indent=2)
' "$BASE/input" "$BASE/input_edit"

"$PY" "$SKILL_DIR/scripts/pptkit.py" inspect \
  --input "$BASE/input_edit" --work "$BASE/work_edit_sh" --output "$BASE/output_edit_sh" >/dev/null
"$PY" "$SKILL_DIR/scripts/pptkit.py" run \
  --plan "$SKILL_DIR/examples/example-deck_plan.edit.json" \
  --input "$BASE/input_edit" --work "$BASE/work_edit_sh" --output "$BASE/output_edit_sh"

echo "[5/5] Running naive baseline contrast & PPTKIT_NO_FITZ fallback test ..."
"$PY" "$SKILL_DIR/tests/naive_baseline.py" \
  --fulltext "$BASE/work/source/paper/fulltext.txt" \
  --out "$BASE/output_baseline_sh/naive.pptx" --slides 8
"$PY" "$SKILL_DIR/scripts/pptkit.py" check \
  --pptx "$BASE/output_baseline_sh/naive.pptx" \
  --input "$BASE/input" --work "$BASE/work" --output "$BASE/output_baseline_sh"

PPTKIT_NO_FITZ=1 "$PY" "$SKILL_DIR/scripts/pptkit.py" inspect \
  --input "$BASE/input" --work "$BASE/work_nofitz" --output "$BASE/output_nofitz" >/dev/null

echo "selftest.sh finished cleanly."
