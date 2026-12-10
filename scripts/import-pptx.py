#!/usr/bin/env python3
"""Strict M3 import of an md-slide-tool managed presentation."""

import argparse
import json
import re
import subprocess
import shutil
import sys
import string
import tempfile
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from m2_identity import atomic_write_json, new_id, validate_id
from m3_core import (
    MDST_PROPS, qmd_body_sha256, read_custom_properties, split_front_matter,
    validate_assets, valid_document_id, write_custom_properties,
)
from m3_transaction import FileTransaction
from m3_checkpoint import checkpoint_bytes, fingerprint_bytes, checkpoint_path, baseline_path
from m3_content import checkpoint_content_hashes_or_legacy

from pptx import Presentation

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
PICTURE_SHAPE_TYPE = 13
TEXT_BOX_SHAPE_TYPE = 17


def shape_placeholder_type(shape):
    if not shape.is_placeholder:
        return None
    return int(shape.placeholder_format.type)


def ppr(paragraph):
    return paragraph._p.find(f"{{{A}}}pPr")


def has_marker(ppr_element, local_name):
    return ppr_element is not None and ppr_element.find(f"{{{A}}}{local_name}") is not None


def inherited_list_kind(shape, paragraph):
    """Resolve inherited list semantics via the placeholder/master style."""
    if not shape.is_placeholder:
        return None
    level = paragraph.level
    # Explicit body placeholder style, then master txStyles for this level.
    idx = int(shape.placeholder_format.idx)
    layout = shape.part.slide_layout
    for candidate in layout.placeholders:
        if int(candidate.placeholder_format.idx) == idx:
            body = candidate._element.find(f"{{{P}}}txBody")
            if body is not None:
                for p in body.findall(f"{{{A}}}p"):
                    pp = p.find(f"{{{A}}}pPr")
                    if pp is not None and int(pp.get("lvl", "0")) == level:
                        if pp.find(f"{{{A}}}buChar") is not None or pp.find(f"{{{A}}}buAutoNum") is not None:
                            return "numbered" if pp.find(f"{{{A}}}buAutoNum") is not None else "bullet"
                        if pp.find(f"{{{A}}}buNone") is not None:
                            return None
    master = layout.slide_master._element
    txstyles = master.find(f"{{{P}}}txStyles")
    body_style = txstyles.find(f"{{{P}}}bodyStyle") if txstyles is not None else None
    if body_style is not None:
        lvl = body_style.find(f"{{{A}}}lvl{level + 1}pPr")
        if lvl is not None:
            if lvl.find(f"{{{A}}}buAutoNum") is not None:
                return "numbered"
            if lvl.find(f"{{{A}}}buChar") is not None:
                return "bullet"
    return None


def is_title_layout(slide):
    """Recognize supported title layouts from their placeholder structure."""
    layout_types = {shape_placeholder_type(shape) for shape in slide.slide_layout.shapes}
    # Both repository fixtures use one of these structural title/subtitle
    # pairs. Names, geometry, and colors are deliberately irrelevant.
    return (1 in layout_types or 3 in layout_types) and 4 in layout_types


def text_and_kind(shape):
    items = []
    for paragraph in shape.text_frame.paragraphs:
        if paragraph.level != 0:
            raise ValueError("nested list levels are unsupported")
        allowed_children = {f"{{{A}}}pPr", f"{{{A}}}endParaRPr", f"{{{A}}}r"}
        if any(child.tag not in allowed_children for child in paragraph._p):
            raise ValueError("unsupported PowerPoint paragraph structure")
        for run in paragraph.runs:
            allowed_run_children = {f"{{{A}}}rPr", f"{{{A}}}t"}
            if any(child.tag not in allowed_run_children for child in run._r):
                raise ValueError("unsupported PowerPoint text run structure")
        text = paragraph.text.strip()
        if not text:
            continue
        pp = ppr(paragraph)
        if has_marker(pp, "buNone"):
            kind = "paragraph"
        elif has_marker(pp, "buAutoNum"):
            kind = "numbered"
        elif has_marker(pp, "buChar"):
            kind = "bullet"
        else:
            # Repository body placeholders inherit bullets at lvl 0. An
            # unmarked paragraph with no inherited list style is ordinary text.
            kind = inherited_list_kind(shape, paragraph) or "paragraph"
        items.append((kind, text))
    return items


def escape_markdown(text):
    # Imported strings are literal PowerPoint text. Escape every ASCII
    # punctuation character so punctuation cannot become Markdown syntax,
    # raw HTML, or a block/list delimiter when reconstructed into QMD.
    text = text.replace("\n", " ").replace("\r", " ")
    return "".join(("\\" + char) if char in string.punctuation else char for char in text)


def slide_is_title_role(slide, document_id):
    expected = f"mdst-title-{document_id.removeprefix('document-')}"
    return slide.name == expected


_SLIDE_ID_HEADING_RE = re.compile(rb'(?m)^##\s+.+?\{[^{}]*slide-id="(slide-[0-9a-f-]+)"[^{}]*\}[^\r\n]*(?:\r?\n|$)')
_SOURCE_IMAGE_LINE_RE = re.compile(
    r"^\s*!\[(?:\\.|[^\]])*\]\((?:<[^>]+>|(?:\\.|[^)])+)\)(?:\s*\{[^}]*\})?\s*$"
)


def preserve_qmd_image_rows(candidate_qmd: bytes, source_qmd: bytes) -> bytes:
    """Keep unsupported source image rows for slides that still exist after text import."""
    _source_front, source_body = split_front_matter(source_qmd)
    source_sections = list(_SLIDE_ID_HEADING_RE.finditer(source_body))
    image_rows: dict[bytes, list[bytes]] = {}
    for index, heading in enumerate(source_sections):
        end = source_sections[index + 1].start() if index + 1 < len(source_sections) else len(source_body)
        sid = heading.group(1)
        chunk = source_body[heading.start():end]
        in_fence = False
        fence_char = ""
        fence_size = 0
        for line in chunk.splitlines(keepends=True)[1:]:
            text = line.decode("utf-8").rstrip("\r\n")
            fence = re.match(r"^\s{0,3}(`{3,}|~{3,})", text)
            if in_fence:
                if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_size:
                    in_fence = False
                continue
            if fence:
                in_fence = True
                fence_char = fence.group(1)[0]
                fence_size = len(fence.group(1))
                continue
            if _SOURCE_IMAGE_LINE_RE.fullmatch(text):
                rows = image_rows.setdefault(sid, [])
                if all(existing.rstrip(b"\r\n").strip() != line.rstrip(b"\r\n").strip()
                       for existing in rows):
                    rows.append(line)

    _candidate_front, candidate_body = split_front_matter(candidate_qmd)
    candidate_sections = list(_SLIDE_ID_HEADING_RE.finditer(candidate_body))
    if not candidate_sections or not image_rows:
        return candidate_qmd
    prefix = candidate_body[:candidate_sections[0].start()]
    rebuilt = [prefix]
    for index, heading in enumerate(candidate_sections):
        end = candidate_sections[index + 1].start() if index + 1 < len(candidate_sections) else len(candidate_body)
        chunk = candidate_body[heading.start():end]
        source_rows = image_rows.get(heading.group(1), [])
        if source_rows:
            kept = []
            existing_rows = set()
            in_fence = False
            fence_char = ""
            fence_size = 0
            for line in chunk.splitlines(keepends=True):
                text = line.decode("utf-8").rstrip("\r\n")
                fence = re.match(r"^\s{0,3}(`{3,}|~{3,})", text)
                if in_fence:
                    if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_size:
                        in_fence = False
                    kept.append(line)
                    continue
                if fence:
                    in_fence = True
                    fence_char = fence.group(1)[0]
                    fence_size = len(fence.group(1))
                    kept.append(line)
                    continue
                if _SOURCE_IMAGE_LINE_RE.fullmatch(text):
                    row_key = text.strip()
                    if row_key in existing_rows:
                        continue
                    existing_rows.add(row_key)
                kept.append(line)
            chunk = b"".join(kept)
            missing_rows = [row for row in source_rows
                            if row.rstrip(b"\r\n").decode("utf-8").strip() not in existing_rows]
            if missing_rows:
                if chunk and not chunk.endswith((b"\n", b"\r")):
                    chunk += b"\n"
                if chunk and not chunk.endswith((b"\n\n", b"\r\n\r\n")):
                    chunk += b"\n"
                chunk += b"".join(missing_rows)
        rebuilt.append(chunk)
    return candidate_qmd[:len(candidate_qmd) - len(candidate_body)] + b"".join(rebuilt)


def reconstruct(pptx_path: Path, qmd_path: Path, assets_path: Path, tx: FileTransaction,
                write_back_pptx: bool = True, defer_render: bool = False,
                bypass_qmd_baseline_guard: bool = False,
                candidate_qmd_path: Path | None = None):
    props = read_custom_properties(pptx_path)
    if props.get("md-slide-tool.managed") != "1" or props.get("md-slide-tool.format-version") != "1":
        raise ValueError("unmanaged/unsupported PPTX; render with an M3-capable version first")
    document_id = props.get("md-slide-tool.document-id")
    if not valid_document_id(document_id):
        raise ValueError("invalid PPTX document-id")
    raw_qmd = qmd_path.read_bytes()
    expected_hash = props.get("md-slide-tool.qmd-body-sha256")
    if not re.fullmatch(r"[0-9a-f]{64}", expected_hash or ""):
        raise ValueError("invalid QMD baseline metadata")
    if not bypass_qmd_baseline_guard and qmd_body_sha256(raw_qmd) != expected_hash:
        raise ValueError("QMD_CHANGED_SINCE_RENDER")
    front, _ = split_front_matter(raw_qmd)
    try:
        prior = json.loads(assets_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError("same-stem assets file is missing or invalid") from exc
    assets = validate_assets(prior, document_id)
    if assets["schemaVersion"] != 2:
        raise ValueError("managed import requires assets schema v2; render first")
    prs = Presentation(str(pptx_path))
    title_count = sum(slide_is_title_role(slide, document_id) for slide in prs.slides)
    if title_count > 1:
        raise ValueError("duplicate title-role marker")
    slide_ids = set()
    rebuilt = []
    for slide in prs.slides:
        if slide_is_title_role(slide, document_id):
            # The reserved title role is excluded from QMD reconstruction,
            # but its generated text structure is still validated. Pictures
            # and their old caption markers are ignored with image import.
            title_shapes = [shape for shape in slide.shapes if shape_placeholder_type(shape) == 3]
            if (len(title_shapes) != 1 or any(
                    shape_placeholder_type(shape) != 3
                    and int(shape.shape_type) != PICTURE_SHAPE_TYPE
                    and not (shape.name.startswith("mdst-caption-")
                             and int(shape.shape_type) == TEXT_BOX_SHAPE_TYPE)
                    for shape in slide.shapes)):
                raise ValueError("unsupported slide-local structure on title slide")
            continue
        sid = slide.name
        title_shapes = [s for s in slide.shapes if shape_placeholder_type(s) in (1, 3)]
        title_layout = is_title_layout(slide)
        if not sid or not sid.startswith("slide-"):
            if title_layout:
                raise ValueError("ID-less title-layout slide is ambiguous")
            sid = new_id("slide")
            slide.name = sid
        if not validate_id(sid, "slide") or sid in slide_ids:
            raise ValueError("malformed or duplicate slide-id")
        slide_ids.add(sid)
        if title_layout:
            raise ValueError("unmarked title-layout slide is ambiguous")
        if len(title_shapes) != 1:
            raise ValueError("normal slide must have exactly one supported title placeholder")
        title = title_shapes[0].text.strip()
        if not title:
            raise ValueError("slide title is empty")
        body_shapes = [s for s in slide.shapes if shape_placeholder_type(s) in (2, 7)]
        if len(body_shapes) > 1:
            raise ValueError("multiple body placeholders are unsupported")
        contents = []
        if body_shapes:
            contents.extend(text_and_kind(body_shapes[0]))
        for shape in slide.shapes:
            phtype = shape_placeholder_type(shape)
            if phtype in (1, 2, 7):
                continue
            if phtype == 3:
                continue
            if shape.name.startswith("mdst-caption-") and int(shape.shape_type) == TEXT_BOX_SHAPE_TYPE:
                continue
            if int(shape.shape_type) == PICTURE_SHAPE_TYPE:
                # Image import is retired. Ignore pictures so supported text
                # and slide structure can still be synchronized.
                continue
            raise ValueError(f"unsupported slide-local shape: {shape.shape_type} / {shape.name}")
        lines = [f'## {escape_markdown(title)} {{slide-id="{sid}"}}']
        current_list = None
        for kind, text in contents:
            if kind == "paragraph":
                current_list = None
                lines.extend(["", escape_markdown(text)])
            else:
                if current_list != kind:
                    lines.append("")
                    current_list = kind
                lines.append(("- " if kind == "bullet" else "1. ") + escape_markdown(text))
        rebuilt.append("\n".join(lines))
    body = ("\n\n" if rebuilt else "").join(rebuilt)
    new_qmd = front + body.encode("utf-8")
    if candidate_qmd_path is not None:
        new_qmd = candidate_qmd_path.read_bytes()
    new_qmd = preserve_qmd_image_rows(new_qmd, raw_qmd)

    new_assets = {"schemaVersion": 2, "documentId": document_id,
                  "slideSize": {"width": int(prs.slide_width), "height": int(prs.slide_height), "unit": "emu"},
                  "elements": []}
    # IDs and baseline are written into the staged PPTX before commit.
    with tempfile.TemporaryDirectory(dir=str(qmd_path.parent)) as tempdir:
        staged_pptx = Path(tempdir) / pptx_path.name
        shutil.copy2(pptx_path, staged_pptx)
        prs.save(str(staged_pptx))
        write_custom_properties(staged_pptx, {"md-slide-tool.qmd-body-sha256": qmd_body_sha256(new_qmd)})
        new_pptx = staged_pptx.read_bytes()
    checkpoint_pptx = new_pptx
    if write_back_pptx:
        tx.stage(pptx_path, new_pptx)
    else:
        # Open-PowerPoint sync imports the validated snapshot without changing
        # the user's open presentation on disk. Preserve the original snapshot
        # bytes so its checkpoint fingerprint continues to match the live file.
        checkpoint_pptx = pptx_path.read_bytes()
    tx.stage(qmd_path, new_qmd)
    new_assets_bytes = (json.dumps(new_assets, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    tx.stage(assets_path, new_assets_bytes)
    content_hash, front_hash = checkpoint_content_hashes_or_legacy(
        new_qmd, new_assets_bytes, {},
    )
    tx.stage(checkpoint_path(qmd_path.parent, document_id), checkpoint_bytes(
        document_id, "import", fingerprint_bytes(new_qmd, checkpoint_pptx, new_assets_bytes),
        content_hash, front_hash))
    tx.stage(baseline_path(qmd_path.parent, document_id), new_qmd)
    if defer_render:
        pending = qmd_path.parent / ".md-slide-tool" / "pending-render" / document_id
        tx.stage(pending, b"\n")
    return len(rebuilt), 0


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--pptx", required=True)
    parser.add_argument("--qmd")
    parser.add_argument("--locked", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--read-only-pptx", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--defer-render", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--bypass-qmd-baseline-guard", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--candidate-qmd", help=argparse.SUPPRESS)
    args = parser.parse_args()
    pptx_path = Path(args.pptx).resolve(strict=True)
    if not args.locked:
        entry = Path(__file__).resolve().parent / "m3_entry.py"
        return subprocess.call([sys.executable, str(entry), "import", str(pptx_path)])
    qmd_path = Path(args.qmd).resolve(strict=True) if args.qmd else pptx_path.with_suffix(".qmd")
    assets_path = qmd_path.with_name(qmd_path.stem + ".assets.json")
    if not qmd_path.is_file():
        raise ValueError("same-stem QMD is required")
    props = read_custom_properties(pptx_path)
    doc_id = props.get("md-slide-tool.document-id")
    if not valid_document_id(doc_id):
        raise ValueError("unmanaged PPTX; render with an M3-capable version first")
    tx = FileTransaction(qmd_path.parent, doc_id, paired_qmd_path=qmd_path)
    slides, images = reconstruct(
        pptx_path, qmd_path, assets_path, tx,
        write_back_pptx=not args.read_only_pptx,
        defer_render=args.defer_render,
        bypass_qmd_baseline_guard=args.bypass_qmd_baseline_guard,
        candidate_qmd_path=(Path(args.candidate_qmd).resolve(strict=True)
                            if args.candidate_qmd else None),
    )
    tx.commit()
    print(f"Imported {slides} slides and {images} images from {pptx_path}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)

