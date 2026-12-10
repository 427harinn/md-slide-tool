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
                if