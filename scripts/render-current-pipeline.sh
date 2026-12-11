#!/usr/bin/env bash
set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(dirname "$SCRIPT_DIR")"

FILE="$1"
DOCUMENT_ID="$2"

if [ -z "$FILE" ]; then
  echo "使い方: bash scripts/render-current-pipeline.sh <file.qmd>"
  exit 1
fi

FILE="$(realpath "$FILE")"
DIR="$(dirname "$FILE")"
BASENAME="$(basename "$FILE")"
STEM="${BASENAME%.*}"

RENDER_QMD="$DIR/.${STEM}.render.qmd"
ASSETS_JSON="$DIR/${STEM}.assets.json"
RENDER_BASENAME="$(basename "$RENDER_QMD")"
RENDER_STEM="${RENDER_BASENAME%.*}"
RENDER_PPTX="$DIR/${RENDER_STEM}.pptx"
FINAL_PPTX="$DIR/${STEM}.pptx"
WORK_DIR="$(mktemp -d "$DIR/.${STEM}.m3-render.XXXXXX")"
trap 'rm -rf "$WORK_DIR"; rm -f "$RENDER_QMD" "$RENDER_PPTX"' EXIT
CANDIDATE_PPTX="$WORK_DIR/${STEM}.pptx"
CANDIDATE_ASSETS="$WORK_DIR/${STEM}.assets.json"

echo "Rendering: $FILE"

python3 "$REPO_ROOT/scripts/prepare-qmd-for-pptx.py" \
  --input "$FILE" \
  --output "$RENDER_QMD"

FREEFORM_FORMAT=0
if python3 -c 'import sys; from pathlib import Path; sys.path.insert(0, sys.argv[1]); from freeform_pptx import is_freeform_qmd; raise SystemExit(0 if is_freeform_qmd(Path(sys.argv[2])) else 1)' \
  "$REPO_ROOT/scripts" "$FILE"; then
  FREEFORM_FORMAT=1
fi

# prepare-qmd-for-pptx may append stable IDs outside FileTransaction. Use its
# resulting source as the render baseline, then reject edits made while Quarto
# and postprocessing build the candidate.
QMD_SHA256="$(python3 -c 'import hashlib,sys; print(hashlib.sha256(open(sys.argv[1], "rb").read()).hexdigest())' "$FILE")"

if [ "$FREEFORM_FORMAT" -eq 0 ] && grep -q "pptx" "$RENDER_QMD"; then
  TEMPLATE=$(grep -E "reference-doc:" "$RENDER_QMD" | head -1 | sed 's/.*reference-doc:[[:space:]]*//')
  if [ -n "$TEMPLATE" ]; then
    TEMPLATE_PATH="$DIR/$TEMPLATE"
    if [ -f "$TEMPLATE_PATH" ]; then
      echo "テンプレ検出: $TEMPLATE_PATH"
      node "$REPO_ROOT/scripts/normalize-pptx-template.js" "$TEMPLATE_PATH"
    fi
  fi
fi

if [ "$FREEFORM_FORMAT" -eq 1 ]; then
  echo "Freeform deck: preparing template for M7 direct generation"
  TEMPLATE_PATH="$(python3 "$REPO_ROOT/scripts/freeform_pptx.py" --qmd "$FILE" --print-template)"
  cp "$TEMPLATE_PATH" "$CANDIDATE_PPTX"
else
  cd "$DIR"
  quarto render "$RENDER_BASENAME"

  if [ -f "$RENDER_PPTX" ]; then
    cp "$RENDER_PPTX" "$CANDIDATE_PPTX"
  else
    echo "PPTXが見つかりません: $RENDER_PPTX"
    exit 1
  fi

fi
echo "画像後処理: $FINAL_PPTX"
python3 "$REPO_ROOT/scripts/m3_render_seed.py" \
  --qmd "$FILE" --output "$CANDIDATE_ASSETS" --document-id "$DOCUMENT_ID"
python3 "$REPO_ROOT/scripts/postprocess-pptx.py" \
  --pptx "$CANDIDATE_PPTX" \
  --assets "$CANDIDATE_ASSETS" \
  --qmd "$FILE"

python3 "$REPO_ROOT/scripts/m3_render_commit.py" \
  --qmd "$FILE" --pptx "$CANDIDATE_PPTX" --assets "$CANDIDATE_ASSETS" \
  --qmd-sha256 "$QMD_SHA256"

echo "cleanup..."
echo "完了: $FINAL_PPTX"
