#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
WORK="$(mktemp -d)"
trap 'rm -rf "$WORK"' EXIT

mkdir -p "$WORK/images"
cp "$ROOT/templates/pptx/template/template.pptx" "$WORK/template.pptx"
cp "$ROOT/templates/docx/template/template.docx" "$WORK/template.docx"

python3 - "$WORK/images/diagram.png" <<'PY'
from PIL import Image
import sys
Image.new("RGB", (640, 360), "navy").save(sys.argv[1])
PY

cat > "$WORK/presentation.qmd" <<'QMD'
---
title: M2 CI render
format:
  pptx:
    reference-doc: template.pptx
---

## Original title

Stable IDs and saved image layout.

![Diagram](images/diagram.png){place="right"}
QMD

node "$ROOT/cli/slidegen.js" render "$WORK/presentation.qmd" 2>&1 | tee "$WORK/initial-render.log"
if [[ -n "${M2_ARTIFACT_DIR:-}" ]]; then
  mkdir -p "$M2_ARTIFACT_DIR"
  cp "$WORK/presentation.qmd" "$M2_ARTIFACT_DIR/initial.qmd"
  cp "$WORK/presentation.assets.json" "$M2_ARTIFACT_DIR/initial.assets.json"
  cp "$WORK/presentation.pptx" "$M2_ARTIFACT_DIR/initial.pptx"
  cp "$WORK/initial-render.log" "$M2_ARTIFACT_DIR/initial-render.log"
fi

python3 - "$WORK/presentation.qmd" "$WORK/presentation.assets.json" "$WORK/presentation.pptx" "$ROOT" "$WORK/images/diagram.png" "$WORK/initial-render.log" <<'PY'
import hashlib
import json
import re
import sys
from pathlib import Path
sys.path.insert(0, str(Path(sys.argv[4]) / "scripts"))
from m3_core import qmd_body_sha256, read_custom_properties, valid_document_id
from pptx import Presentation

qmd = Path(sys.argv[1])
assets_path = Path(sys.argv[2])
pptx_path = Path(sys.argv[3])
fixture_image = Path(sys.argv[5])
render_log = Path(sys.argv[6]).read_text(encoding="utf-8")
assets = json.loads(assets_path.read_text(encoding="utf-8"))
assert assets["schemaVersion"] == 2
assert valid_document_id(assets["documentId"]), assets["documentId"]
assert assets["elements"] == []
slide_size = assets["slideSize"]
assert slide_size.get("unit") == "emu"
assert type(slide_size.get("width")) is int and slide_size["width"] > 0
assert type(slide_size.get("height")) is int and slide_size["height"] > 0

prs = Presentation(str(pptx_path))
assert slide_size["width"] == prs.slide_width
assert slide_size["height"] == prs.slide_height
props = read_custom_properties(pptx_path)
assert props["md-slide-tool.managed"] == "1"
assert props["md-slide-tool.format-version"] == "1"
assert props["md-slide-tool.document-id"] == assets["documentId"]
assert props["md-slide-tool.qmd-body-sha256"] == qmd_body_sha256(qmd.read_bytes())

slide_id_pattern = r"slide-[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}"
heading_ids = re.findall(
    rf"(?m)^#{{2,6}}[ \t]+[^\r\n]*?({slide_id_pattern})",
    qmd.read_text(encoding="utf-8"),
)
assert heading_ids and len(heading_ids) == len(set(heading_ids)), {
    "ids": heading_ids,
    "heading_lines": [line for line in qmd.read_text(encoding="utf-8").splitlines() if line.lstrip().startswith("#")],
}
assert [slide.name for slide in prs.slides if slide.name in heading_ids] == heading_ids
assert len([slide.name for slide in prs.slides if slide.name in heading_ids]) == len(heading_ids)
assert all(slide.name.startswith("mdst-title-") or slide.name in heading_ids for slide in prs.slides)

all_text = "\n".join(
    shape.text for slide in prs.slides for shape in slide.shapes if getattr(shape, "has_text_frame", False)
)
assert "M2 CI render" in all_text
assert "Original title" in all_text
assert "Stable IDs and saved image layout." in all_text

qmd_text = qmd.read_text(encoding="utf-8")
assert '![Diagram](images/diagram.png){place="right"}' in qmd_text
assert "画像記法は未対応です" in render_log and "images/diagram.png" in render_log, render_log
fixture_hash = hashlib.sha256(fixture_image.read_bytes()).hexdigest()
picture_hashes = [
    hashlib.sha256(shape.image.blob).hexdigest()
    for slide in prs.slides for shape in slide.shapes if shape.shape_type == 13
]
assert fixture_hash not in picture_hashes, {"fixture": fixture_hash, "pictures": picture_hashes}

snapshot = {"document_id": assets["documentId"], "slide_ids": heading_ids}
Path(qmd.parent, "m2-identities.json").write_text(json.dumps(snapshot), encoding="utf-8")
qmd.write_text(
    qmd_text.replace("## Original title", "## Renamed title")
    .replace("images/diagram.png", "images/replacement.png"),
    encoding="utf-8",
)
Path(qmd.parent, "images", "replacement.png").write_bytes(fixture_image.read_bytes())
PY

node "$ROOT/cli/slidegen.js" render "$WORK/presentation.qmd" 2>&1 | tee "$WORK/rerender.log"
if [[ -n "${M2_ARTIFACT_DIR:-}" ]]; then
  cp "$WORK/presentation.qmd" "$M2_ARTIFACT_DIR/rerender.qmd"
  cp "$WORK/presentation.assets.json" "$M2_ARTIFACT_DIR/rerender.assets.json"
  cp "$WORK/presentation.pptx" "$M2_ARTIFACT_DIR/rerender.pptx"
  cp "$WORK/rerender.log" "$M2_ARTIFACT_DIR/rerender.log"
fi

python3 - "$WORK/presentation.qmd" "$WORK/presentation.assets.json" "$WORK/presentation.pptx" "$WORK/m2-identities.json" "$ROOT" "$WORK/images/replacement.png" "$WORK/rerender.log" <<'PY'
import hashlib
import json
import re
import sys
from pathlib import Path
sys.path.insert(0, str(Path(sys.argv[5]) / "scripts"))
from m3_core import qmd_body_sha256, read_custom_properties, valid_document_id
from pptx import Presentation

qmd = Path(sys.argv[1])
assets_path = Path(sys.argv[2])
pptx_path = Path(sys.argv[3])
snapshot = json.loads(Path(sys.argv[4]).read_text(encoding="utf-8"))
replacement_image = Path(sys.argv[6])
render_log = Path(sys.argv[7]).read_text(encoding="utf-8")
assets = json.loads(assets_path.read_text(encoding="utf-8"))
assert assets["schemaVersion"] == 2
assert valid_document_id(assets["documentId"])
assert assets["documentId"] == snapshot["document_id"]
assert assets["elements"] == []
assert type(assets["slideSize"]["width"]) is int and assets["slideSize"]["width"] > 0
assert type(assets["slideSize"]["height"]) is int and assets["slideSize"]["height"] > 0

prs = Presentation(str(pptx_path))
assert assets["slideSize"]["width"] == prs.slide_width
assert assets["slideSize"]["height"] == prs.slide_height
props = read_custom_properties(pptx_path)
assert props["md-slide-tool.managed"] == "1"
assert props["md-slide-tool.format-version"] == "1"
assert props["md-slide-tool.document-id"] == assets["documentId"]
assert props["md-slide-tool.qmd-body-sha256"] == qmd_body_sha256(qmd.read_bytes())

slide_id_pattern = r"slide-[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}"
heading_ids = re.findall(
    rf"(?m)^#{{2,6}}[ \t]+[^\r\n]*?({slide_id_pattern})",
    qmd.read_text(encoding="utf-8"),
)
assert heading_ids == snapshot["slide_ids"]
body_slides = [slide.name for slide in prs.slides if slide.name in heading_ids]
assert body_slides == heading_ids
assert len(body_slides) == len(set(body_slides))
assert all(slide.name.startswith("mdst-title-") or slide.name in heading_ids for slide in prs.slides)

all_text = "\n".join(
    shape.text for slide in prs.slides for shape in slide.shapes if getattr(shape, "has_text_frame", False)
)
assert "M2 CI render" in all_text
assert "Renamed title" in all_text
assert "Original title" not in all_text
assert "Stable IDs and saved image layout." in all_text
qmd_text = qmd.read_text(encoding="utf-8")
assert '![Diagram](images/replacement.png){place="right"}' in qmd_text
assert "images/diagram.png" not in qmd_text
assert "画像記法は未対応です" in render_log and "images/replacement.png" in render_log, render_log
replacement_hash = hashlib.sha256(replacement_image.read_bytes()).hexdigest()
picture_hashes = [
    hashlib.sha256(shape.image.blob).hexdigest()
    for slide in prs.slides for shape in slide.shapes if shape.shape_type == 13
]
assert replacement_hash not in picture_hashes, {"replacement": replacement_hash, "pictures": picture_hashes}

docx_qmd = qmd.parent / "doc.qmd"
docx_qmd.write_text('''---\ntitle: DOCX regression\nformat:\n  docx:\n    reference-doc: template.docx\n---\n\n# Regression\n\nThe existing DOCX workflow remains available.\n''', encoding="utf-8")
PY

cd "$WORK"
quarto render doc.qmd
test -s "$WORK/doc.docx"
if [[ -n "${M2_ARTIFACT_DIR:-}" ]]; then
  cp "$WORK/doc.docx" "$M2_ARTIFACT_DIR/doc.docx"
fi
python3 - "$WORK/doc.docx" <<'PY'
import sys
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree

docx = Path(sys.argv[1])
with ZipFile(docx) as package:
    assert package.testzip() is None
    root = ElementTree.fromstring(package.read("word/document.xml"))
text = "".join(node.text or "" for node in root.iter() if node.tag.endswith("}t"))
assert "The existing DOCX workflow remains available." in text, text
PY
