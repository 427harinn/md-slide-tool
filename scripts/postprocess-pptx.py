#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from m3_core import (new_document_id, qmd_body_sha256, read_custom_properties,
                     valid_document_id, write_custom_properties)
from pptx import Presentation

HEADING_PATTERN = re.compile(r'^\s*##\s+(.+?)\s*$')
SLIDE_ID_PATTERN = re.compile(r'\bslide-id\s*=\s*["\']([^"\']+)["\']')
ESCAPED_PUNCTUATION = re.compile(r'\\([!"#$%&\'()*+,\-./:;<=>?@\[\\\]^_`{|}~])')


def normalize_text(text: str) -> str:
    return unicodedata.normalize("NFKC", (text or "").strip())


def get_slide_title(slide) -> str:
    for shape in slide.shapes:
        if getattr(shape, "is_placeholder", False) and int(shape.placeholder_format.type) in (1, 3):
            title = normalize_text(shape.text)
            if title:
                return title
    return ""


def qmd_slides(qmd_path: Path) -> list[dict]:
    lines = qmd_path.read_text(encoding="utf-8").splitlines()
    slides = []
    in_front_matter = bool(lines and lines[0].strip() == "---")
    fence_char = ""
    fence_size = 0
    for index, line in enumerate(lines):
        if in_front_matter:
            if index and line.strip() == "---":
                in_front_matter = False
            continue
        fence = re.match(r"^\s*(`{3,}|~{3,})", line)
        if fence_char:
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_size:
                fence_char = ""
                fence_size = 0
            continue
        if fence:
            fence_char = fence.group(1)[0]
            fence_size = len(fence.group(1))
            continue
        match = HEADING_PATTERN.match(line)
        if not match:
            continue
        raw = match.group(1).strip()
        attrs = re.search(r"\s+\{([^{}]*)\}\s*$", raw)
        if attrs is None:
            continue
        slide_id = SLIDE_ID_PATTERN.search(attrs.group(1))
        if slide_id is None:
            continue
        title = raw[:attrs.start()].strip()
        title = ESCAPED_PUNCTUATION.sub(r"\1", title)
        slides.append({"slide_id": slide_id.group(1), "title": normalize_text(title)})
    return slides


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pptx", required=True)
    parser.add_argument("--assets", required=True)
    parser.add_argument("--qmd", required=True)
    args = parser.parse_args()

    pptx_path = Path(args.pptx).resolve()
    assets_path = Path(args.assets).resolve()
    qmd_path = Path(args.qmd).resolve()
    if not pptx_path.is_file():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")
    if not qmd_path.is_file():
        raise FileNotFoundError(f"QMD not found: {qmd_path}")
    if not assets_path.is_file():
        raise FileNotFoundError(f"assets file not found: {assets_path}")

    assets = json.loads(assets_path.read_text(encoding="utf-8"))
    document_id = assets.get("documentId") if isinstance(assets, dict) else None
    existing_props = read_custom_properties(pptx_path)
    property_document_id = existing_props.get("md-slide-tool.document-id")
    if document_id and property_document_id and document_id != property_document_id:
        raise ValueError("managed PPTX/assets document-id mismatch")
    document_id = document_id or property_document_id or new_document_id()
    if not valid_document_id(document_id):
        raise ValueError("invalid managed document-id")

    prs = Presentation(str(pptx_path))
    slides = qmd_slides(qmd_path)
    matched = set()
    for record in slides:
        target_id = record["slide_id"]
        slide = next((item for item in prs.slides if item.name == target_id), None)
        if slide is None:
            slide = next((item for item in prs.slides
                          if item.name not in matched
                          and not item.name.startswith("slide-")
                          and normalize_text(get_slide_title(item)) == record["title"]), None)
        if slide is None:
            print(f"[WARN] slide not found: {record['title']}")
            continue
        slide.name = target_id
        matched.add(target_id)

    title_candidates = []
    for slide in prs.slides:
        has_layout_title = any(
            getattr(shape, "is_placeholder", False) and int(shape.placeholder_format.type) == 3
            for shape in slide.slide_layout.shapes
        )
        has_slide_title = any(
            getattr(shape, "is_placeholder", False) and int(shape.placeholder_format.type) == 3
            for shape in slide.shapes
        )
        if has_layout_title and has_slide_title:
            title_candidates.append(slide)
    if len(title_candidates) > 1:
        raise ValueError("ambiguous title-slide layout classification")
    for slide in title_candidates:
        slide.name = f"mdst-title-{document_id.removeprefix('document-')}"

    prs.save(str(pptx_path))
    from m7_generate import generate
    warnings = generate(pptx_path, qmd_path, qmd_path.parent / "style.css")
    for warning in warnings:
        print(f"M7-WARNING: {warning}")
    write_custom_properties(pptx_path, {
        "md-slide-tool.managed": "1",
        "md-slide-tool.format-version": "1",
        "md-slide-tool.document-id": document_id,
        "md-slide-tool.qmd-body-sha256": qmd_body_sha256(qmd_path.read_bytes()),
    })

    assets_out = {
        "schemaVersion": 2,
        "documentId": document_id,
        "slideSize": {"width": int(prs.slide_width), "height": int(prs.slide_height), "unit": "emu"},
        # Image layout entries from legacy assets are deliberately ignored.
        "elements": [],
    }
    assets_path.write_text(json.dumps(assets_out, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"saved: {pptx_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
