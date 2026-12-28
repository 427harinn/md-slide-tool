"""Direct python-pptx renderer for explicitly opted-in freeform QMD decks."""

from __future__ import annotations

import argparse
import os
import shutil
import tempfile
from copy import deepcopy
import json
import math
import re
import sys
import uuid
from pathlib import Path
from typing import Any
from zipfile import ZipFile
from xml.sax.saxutils import quoteattr
from xml.etree import ElementTree

import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Cm, Pt
from pptx.parts.image import ImagePart
from pptx.parts.image import Image as PptxImage
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
try:
    from .m2_identity import canonical_slide_id, heading_slide_id
except ImportError:
    from m2_identity import canonical_slide_id, heading_slide_id


FORMAT_MARKER = "md-slide-tool-format"
FORMAT_VERSION = "freeform-v1"
FENCE_RE = re.compile(r"(?ms)^```slide-elements\s*\r?\n(.*?)^```\s*$")
HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*#*\s*$")
NOTES_OPEN_RE = re.compile(r"^\s*:::\s*\{?\.notes\}?\s*$")
NOTES_CLOSE_RE = re.compile(r"^\s*:::\s*$")
EMU_PER_CM = 360000
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
ELEMENT_PREFIX = "mdst-freeform-"
SEMANTIC_STYLES = {
    "waves_blue": {
        "accent": "#2563EB", "surface": "#E2E8F0", "outline": "#2563EB",
        "text": "#0F2A4D", "muted": "#64748B", "white": "#FFFFFF",
    },
    "company_blue": {
        "accent": "#0066FF", "surface": "lt2", "outline": "#0066FF",
        "text": "dk1", "muted": "dk2", "white": "lt1",
    },
    "garden_green": {
        "accent": "#27864A", "surface": "lt2", "outline": "#27864A",
        "text": "dk1", "muted": "dk2", "white": "lt1",
    },
}
GENERIC_STYLE_DEFAULTS = {
    "accent": "#4472C4", "surface": "#F2F2F2", "outline": "#4472C4",
    "text": "#202124", "muted": "#5F6368", "white": "#FFFFFF",
}


class FreeformError(ValueError):
    """Invalid freeform QMD that cannot be rendered without guessing."""


def _front_matter(text: str) -> tuple[dict[str, Any], str]:
    text = text.removeprefix("\ufeff")
    match = re.match(r"\A---[ \t]*\r?\n(.*?)\r?\n---[ \t]*(?:\r?\n|\Z)", text, re.DOTALL)
    if not match:
        return {}, text
    try:
        metadata = yaml.safe_load(match.group(1)) or {}
    except yaml.YAMLError as exc:
        raise FreeformError(f"QMD front matter is invalid YAML: {exc}") from exc
    if not isinstance(metadata, dict):
        raise FreeformError("QMD front matter must be a mapping")
    return metadata, text[match.end():]


def is_freeform_qmd(qmd_path: Path) -> bool:
    try:
        metadata, _ = _front_matter(Path(qmd_path).read_text(encoding="utf-8"))
    except (OSError, FreeformError):
        return False
    return metadata.get(FORMAT_MARKER) == FORMAT_VERSION


def _template_path(metadata: dict[str, Any], qmd_path: Path) -> Path:
    raw = metadata.get("reference-doc") or metadata.get("template")
    if not isinstance(raw, str) or not raw.strip():
        raise FreeformError("freeform QMD needs reference-doc: <template.pptx>")
    path = Path(raw)
    if not path.is_absolute():
        path = qmd_path.parent / path
    path = path.resolve()
    if path.suffix.lower() != ".pptx" or not path.is_file():
        raise FreeformError(f"PPTX template not found: {path}")
    return path


def _master_theme_root(master):
    relationship = next((rel for rel in master.part.rels.values()
                         if rel.reltype == RT.THEME), None)
    return (ElementTree.fromstring(relationship.target_part.blob)
            if relationship is not None else None)


def _font_scheme(pptx_path: Path, master=None) -> dict[str, str]:
    if master is not None:
        root = _master_theme_root(master)
    else:
        with ZipFile(pptx_path) as archive:
            theme_name = next((n for n in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", n)), None)
            root = ElementTree.fromstring(archive.read(theme_name)) if theme_name else None
    if root is None:
        return {"major": "Aptos Display", "minor": "Aptos"}
    scheme = root.find(f".//{{{NS_A}}}fontScheme")
    result: dict[str, str] = {}
    for key, tag in (("major", "majorFont"), ("minor", "minorFont")):
        node = scheme.find(f"{{{NS_A}}}{tag}/{{{NS_A}}}latin") if scheme is not None else None
        result[key] = node.attrib.get("typeface", "") if node is not None else ""
    return result


def _theme_palette(pptx_path: Path, master=None) -> dict[str, str]:
    if master is not None:
        root = _master_theme_root(master)
    else:
        with ZipFile(pptx_path) as archive:
            theme_name = next((n for n in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", n)), None)
            root = ElementTree.fromstring(archive.read(theme_name)) if theme_name else None
    if root is None:
        return {}
    colors = root.find(f".//{{{NS_A}}}clrScheme")
    palette: dict[str, str] = {}
    if colors is not None:
        for item in list(colors):
            color = next(iter(item), None)
            if color is not None:
                value = color.attrib.get("lastClr") or color.attrib.get("val")
                if value:
                    palette[item.tag.rsplit("}", 1)[-1]] = f"#{value.upper()}"
    return palette


def _master_body_text_style(pptx_path: Path, master=None) -> dict[str, Any]:
    """Resolve body-level typography and bullet geometry because textboxes do not inherit it."""
    with ZipFile(pptx_path) as archive:
        if master is None:
            master_name = next((n for n in archive.namelist() if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", n)), None)
            root = ElementTree.fromstring(archive.read(master_name)) if master_name else None
        else:
            root = ElementTree.fromstring(master.part.blob)
        if root is None:
            return {"font_size_pt": 24, "bullet_char": "•", "bullet_font": "Arial", "left_indent_emu": 0, "hanging_indent_emu": 0, "space_before_pt": 0}
    p_ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    a_ns = f"{{{NS_A}}}"
    level = root.find(f".//{p_ns}txStyles/{p_ns}bodyStyle/{a_ns}lvl1pPr")
    if level is None:
        return {"font_size_pt": 24, "bullet_char": "•", "bullet_font": "Arial", "left_indent_emu": 0, "hanging_indent_emu": 0, "space_before_pt": 0}
    props = level.find(f"{a_ns}defRPr")
    bullet = level.find(f"{a_ns}buChar")
    spacing = level.find(f"{a_ns}spcBef")
    points = int(props.attrib.get("sz", "2400")) / 100 if props is not None else 24
    before = 0.0
    if spacing is not None:
        fixed = spacing.find(f"{a_ns}spcPts")
        percent = spacing.find(f"{a_ns}spcPct")
        if fixed is not None:
            before = int(fixed.attrib.get("val", "0")) / 100
        elif percent is not None:
            before = points * int(percent.attrib.get("val", "0")) / 100000
    line_spacing = level.find(f"{a_ns}lnSpc/{a_ns}spcPct")
    return {
        "font_size_pt": points,
        "bullet_char": bullet.attrib.get("char", "•") if bullet is not None else "•",
        "bullet_font": (level.find(f"{a_ns}buFont").attrib.get("typeface") if level.find(f"{a_ns}buFont") is not None else "Arial"),
        "left_indent_emu": int(level.attrib.get("marL", "0")),
        "hanging_indent_emu": int(level.attrib.get("indent", "0")),
        "space_before_pt": before,
        "line_spacing": int(line_spacing.attrib.get("val", "100000")) / 100000 if line_spacing is not None else 1.0,
    }


def template_info(template_id: str, pptx_path: Path) -> dict[str, Any]:
    """Return measured layout and style defaults for MCP and code generation."""
    prs = Presentation(str(pptx_path))
    layouts = []
    title_layout = None
    for index, layout in enumerate(prs.slide_layouts):
        types = [int(ph.placeholder_format.type) for ph in layout.placeholders]
        layout_info = {"index": index, "name": layout.name, "placeholder_types": types}
        layouts.append(layout_info)
        if title_layout is None and any(t in (1, 3) for t in types) and any(t in (2, 7) for t in types):
            title_layout = layout_info
    master_pictures = sum(1 for master in prs.slide_masters for shape in master.shapes if shape.shape_type == 13)
    default_master = prs.slide_masters[0] if prs.slide_masters else None
    fonts = _font_scheme(pptx_path, default_master)
    return {
        "template_id": template_id,
        "slide_size_cm": {"width": round(prs.slide_width / EMU_PER_CM, 2), "height": round(prs.slide_height / EMU_PER_CM, 2)},
        "layouts": layouts,
        "title_layout": title_layout,
        "master_decoration": {"master_count": len(prs.slide_masters), "picture_count": master_pictures},
        "fonts": fonts,
        "text_box_defaults": _master_body_text_style(pptx_path, default_master),
        "theme_palette": _theme_palette(pptx_path, default_master),
        "master_styles": [
            {"master_index": index, "theme_palette": _theme_palette(pptx_path, master),
             "fonts": _font_scheme(pptx_path, master),
             "text_box_defaults": _master_body_text_style(pptx_path, master)}
            for index, master in enumerate(prs.slide_masters)
        ],
        "semantic_styles": SEMANTIC_STYLES.get(template_id),
        "generic_style_fallback": {
            "values": dict(GENERIC_STYLE_DEFAULTS),
            "source": "Generic renderer defaults; not measured template roles.",
        },
        "slide_elements": {
            "fence": "```slide-elements",
            "unit": "cm; origin: top-left; order: back-to-front",
            "required": ["id", "type", "x", "y", "w", "h"],
            "types": ["shape", "text", "image", "line", "arrow"],
            "style_tokens": ["accent", "surface", "outline", "text", "muted", "white"],
            "arrow": {"default_style": "block", "default_thickness_cm": 1.2, "line_style": "explicit opt-in via arrow_style: line"},
        },
    }


def _split_slides(body: str, slide_level: int = 2) -> list[dict[str, Any]]:
    slides: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None
    pending: list[str] = []
    in_notes = False
    code_fence: tuple[str, int] | None = None
    for line in body.splitlines():
        if NOTES_OPEN_RE.match(line):
            in_notes = True
        elif in_notes and NOTES_CLOSE_RE.match(line):
            in_notes = False
        fence_match = re.match(r"^\s*(`{3,}|~{3,})", line)
        in_code_fence = code_fence is not None
        if fence_match:
            fence = fence_match.group(1)
            if code_fence is None:
                code_fence = (fence[0], len(fence))
                in_code_fence = True
            elif fence[0] == code_fence[0] and len(fence) >= code_fence[1]:
                code_fence = None
                in_code_fence = True
        heading = HEADING_RE.match(line)
        if heading and len(heading.group(1)) == slide_level and not in_notes and not in_code_fence:
            raw_title = heading.group(2)
            attrs_match = re.search(r"\s+\{([^{}]*)\}\s*$", raw_title)
            attrs = dict(re.findall(r'([\w-]+)\s*=\s*["\']([^"\']*)["\']', attrs_match.group(1))) if attrs_match else {}
            title = raw_title[:attrs_match.start()].strip() if attrs_match else raw_title
            current = {"level": slide_level, "title": title, "lines": pending, "notes": "", "slide_id": attrs.get("slide-id")}
            slides.append(current)
            pending = []
        elif current is None:
            pending.append(line)
        else:
            current["lines"].append(line)
    if not slides:
        slides.append({"level": 0, "title": "", "lines": pending, "notes": ""})
    return slides


def _persist_missing_slide_ids(qmd_path: Path, text: str, slide_level: int,
                               replacement_warnings: list[str] | None = None,
                               replace_noncanonical: bool = False) -> str:
    """Persist missing IDs; public MCP callers may opt into harmless-value replacement."""
    newline = "\r\n" if "\r\n" in text else "\n"
    lines = text.splitlines(keepends=True)
    in_fence: tuple[str, int] | None = None
    in_notes = False
    output: list[str] = []
    seen: dict[str, tuple[int, str]] = {}
    reserved: set[str] = set()
    in_fence_scan: tuple[str, int] | None = None
    in_notes_scan = False
    scan_slide_number = 0
    for scan_line in lines:
        scan_bare = scan_line.rstrip("\r\n")
        scan_fence = re.match(r"^\s*(`{3,}|~{3,})", scan_bare)
        if in_fence_scan is not None:
            if scan_fence and scan_fence.group(1)[0] == in_fence_scan[0] and len(scan_fence.group(1)) >= in_fence_scan[1]:
                in_fence_scan = None
            continue
        if scan_fence:
            in_fence_scan = (scan_fence.group(1)[0], len(scan_fence.group(1)))
            continue
        if NOTES_OPEN_RE.match(scan_bare):
            in_notes_scan = True
        elif in_notes_scan and NOTES_CLOSE_RE.match(scan_bare):
            in_notes_scan = False
        scan_heading = HEADING_RE.match(scan_bare)
        if not in_notes_scan and scan_heading and len(scan_heading.group(1)) == slide_level:
            scan_slide_number += 1
            try:
                _title, scan_id = heading_slide_id(scan_heading.group(2))
            except ValueError as exc:
                raise FreeformError(f"slide {scan_slide_number} ({scan_heading.group(2)}): {exc}") from exc
            if scan_id and canonical_slide_id(scan_id):
                reserved.add(scan_id)
    changed = False
    slide_number = 0
    for line in lines:
        bare = line.rstrip("\r\n")
        fence = re.match(r"^\s*(`{3,}|~{3,})", bare)
        if in_fence is not None:
            output.append(line)
            if fence and fence.group(1)[0] == in_fence[0] and len(fence.group(1)) >= in_fence[1]:
                in_fence = None
            continue
        if fence:
            in_fence = (fence.group(1)[0], len(fence.group(1)))
            output.append(line)
            continue
        if NOTES_OPEN_RE.match(bare):
            in_notes = True
        elif in_notes and NOTES_CLOSE_RE.match(bare):
            in_notes = False
        heading = HEADING_RE.match(bare)
        if not in_notes and heading and len(heading.group(1)) == slide_level:
            raw_title = heading.group(2)
            slide_number += 1
            try:
                title_text, submitted_id = heading_slide_id(raw_title)
            except ValueError as exc:
                raise FreeformError(f"slide {slide_number} ({raw_title}): {exc}") from exc
            replace_value = submitted_id is not None and not canonical_slide_id(submitted_id)
            if submitted_id is None or (replace_value and replace_noncanonical):
                slide_id = f"slide-{uuid.uuid4()}"
                while slide_id in reserved or slide_id in seen:
                    slide_id = f"slide-{uuid.uuid4()}"
            else:
                slide_id = submitted_id
            if slide_id in seen:
                prior_number, prior_title = seen[slide_id]
                raise FreeformError(
                    f"duplicate slide-id {slide_id!r}: slide {prior_number} ({prior_title}) and "
                    f"slide {slide_number} ({title_text}); restore distinct saved UUIDs or omit "
                    "the ID only for a new slide"
                )
            seen[slide_id] = (slide_number, title_text)
            if submitted_id is None or (replace_value and replace_noncanonical):
                attrs_match = re.search(r"\s+\{([^{}]*)\}\s*$", raw_title)
                content = raw_title[:attrs_match.start()].rstrip() if attrs_match else raw_title.rstrip()
                attrs = attrs_match.group(1).strip() if attrs_match else ""
                if replace_value:
                    attrs = re.sub(
                        r"(?<![\w-])slide-id\s*=\s*(?:\"[^\"]*\"|'[^']*'|[^\s{}]+)",
                        f'slide-id="{slide_id}"', attrs, count=1)
                    if replacement_warnings is not None:
                        replacement_warnings.append(
                            f'slide {slide_number} ({title_text!r}) slide-id "{submitted_id}" -> "{slide_id}"')
                else:
                    attrs = f'{attrs} slide-id="{slide_id}"'.strip()
                bare = f"{heading.group(1)} {content} {{{attrs}}}"
                ending = line[len(line.rstrip("\r\n")):]
                line = bare + (ending or newline)
                changed = True
        output.append(line)
    result = "".join(output)
    if changed:
        original = qmd_path.read_bytes()
        bom = b"\xef\xbb\xbf" if original.startswith(b"\xef\xbb\xbf") else b""
        qmd_path.write_bytes(bom + result.encode("utf-8"))
    return result


def preserve_matching_slide_ids(body: str, previous_body: str, slide_level: int = 2,
                                replacement_warnings: list[str] | None = None) -> str:
    """Carry existing IDs to ID-less or human-readable-ID headings with the same title during MCP updates."""
    previous = _split_slides(previous_body, slide_level)
    ids_by_title: dict[str, list[str]] = {}
    new_slides = _split_slides(body, slide_level)
    new_title_counts: dict[str, int] = {}
    for slide in new_slides:
        new_title_counts[slide.get("title", "")] = new_title_counts.get(slide.get("title", ""), 0) + 1
    for slide in previous:
        title, slide_id = slide.get("title", ""), slide.get("slide_id")
        if isinstance(slide_id, str) and canonical_slide_id(slide_id):
            ids_by_title.setdefault(title, []).append(slide_id)
    reserved: set[str] = set()
    for slide in new_slides:
        slide_id = slide.get("slide_id")
        if isinstance(slide_id, str) and canonical_slide_id(slide_id):
            reserved.add(slide_id)
    lines = body.splitlines(keepends=True)
    output: list[str] = []
    in_fence: tuple[str, int] | None = None
    in_notes = False
    seen: dict[str, tuple[int, str]] = {}
    newline = "\r\n" if "\r\n" in body else "\n"
    slide_number = 0
    for line in lines:
        bare = line.rstrip("\r\n")
        fence = re.match(r"^\s*(`{3,}|~{3,})", bare)
        if in_fence is not None:
            output.append(line)
            if fence and fence.group(1)[0] == in_fence[0] and len(fence.group(1)) >= in_fence[1]:
                in_fence = None
            continue
        if fence:
            in_fence = (fence.group(1)[0], len(fence.group(1)))
            output.append(line)
            continue
        if NOTES_OPEN_RE.match(bare):
            in_notes = True
        elif in_notes and NOTES_CLOSE_RE.match(bare):
            in_notes = False
        heading = HEADING_RE.match(bare)
        if not in_notes and heading and len(heading.group(1)) == slide_level:
            slide_number += 1
            raw_title = heading.group(2)
            attrs_match = re.search(r"\s+\{([^{}]*)\}\s*$", raw_title)
            attrs = attrs_match.group(1) if attrs_match else ""
            try:
                title, submitted_id = heading_slide_id(raw_title)
            except ValueError as exc:
                raise FreeformError(f"slide {slide_number} ({raw_title}): {exc}") from exc
            if submitted_id and canonical_slide_id(submitted_id):
                slide_id = submitted_id
                if slide_id in seen:
                    prior_number, prior_title = seen[slide_id]
                    raise FreeformError(
                        f"duplicate slide-id {slide_id!r}: slide {prior_number} ({prior_title}) and "
                        f"slide {slide_number} ({title}). Restore distinct saved UUIDs or omit "
                        "the ID only for a new slide. slide-idは省略してください（自動付与されます）。"
                    )
                seen[slide_id] = (slide_number, title)
            elif (len(ids_by_title.get(title, [])) == 1 and new_title_counts.get(title) == 1
                  and ids_by_title[title][0] not in reserved):
                # ID-less headings and human-readable IDs (cover, slide-01)
                # resubmitted for an existing slide keep that slide's saved
                # canonical ID, so preserved-element matching stays stable
                # instead of prepare-qmd minting a fresh UUID each update.
                # A human-readable ID with no title match is left as-is here;
                # prepare-qmd-for-pptx replaces it and emits a warning.
                slide_id = ids_by_title[title].pop(0)
                if slide_id in seen:
                    prior_number, prior_title = seen[slide_id]
                    raise FreeformError(
                        f"duplicate slide-id {slide_id!r}: slide {prior_number} ({prior_title}) and "
                        f"slide {slide_number} ({title})"
                    )
                seen[slide_id] = (slide_number, title)
                content = raw_title[:attrs_match.start()].rstrip() if attrs_match else raw_title.rstrip()
                if submitted_id is not None:
                    attrs = re.sub(
                        r"(?<![\w-])slide-id\s*=\s*(?:\"[^\"]*\"|'[^']*'|[^\s{}]+)",
                        f'slide-id="{slide_id}"', attrs, count=1)
                    if replacement_warnings is not None:
                        replacement_warnings.append(f'slide {slide_number} ({title!r}) slide-id "{submitted_id}" -> "{slide_id}"')
                else:
                    attrs = f'{attrs} slide-id="{slide_id}"'.strip()
                content = raw_title[:attrs_match.start()].rstrip() if attrs_match else raw_title.rstrip()
                bare = f"{heading.group(1)} {content} {{{attrs}}}"
                line = bare + (line[len(line.rstrip("\r\n")):] or newline)
        output.append(line)
    return "".join(output)


def _extract_notes(slide: dict[str, Any]) -> str:
    lines = slide["lines"]
    kept: list[str] = []
    note_lines: list[str] = []
    in_notes = False
    for line in lines:
        if not in_notes and NOTES_OPEN_RE.match(line):
            in_notes = True
            continue
        if in_notes and NOTES_CLOSE_RE.match(line):
            in_notes = False
            continue
        (note_lines if in_notes else kept).append(line)
    if in_notes:
        raise FreeformError("unterminated {.notes} block")
    slide["lines"] = kept
    slide["notes"] = "\n".join(note_lines).strip()
    return slide["notes"]


def _extract_elements(lines: list[str], slide_number: int) -> tuple[list[str], list[dict[str, Any]]]:
    text = "\n".join(lines)
    matches = list(FENCE_RE.finditer(text))
    if len(matches) > 1:
        raise FreeformError(f"slide {slide_number}: only one slide-elements fence is allowed")
    if not matches:
        return lines, []
    try:
        records = yaml.safe_load(matches[0].group(1)) or []
    except yaml.YAMLError as exc:
        raise FreeformError(f"slide {slide_number}: slide-elements YAML is invalid: {exc}") from exc
    if not isinstance(records, list):
        raise FreeformError(f"slide {slide_number}: slide-elements must be a YAML array")
    remaining = text[:matches[0].start()] + text[matches[0].end():]
    return remaining.splitlines(), records


def _validate_records(
    records: list[dict[str, Any]], slide_number: int, seen: set[str], width: float, height: float,
    styles: dict[str, str], palette: dict[str, str],
) -> list[str]:
    warnings = []
    common_keys = {"id", "type", "x", "y", "w", "h", "width", "height"}
    type_keys = {
        "shape": {"shape", "fill", "line_color", "line_width", "width_pt", "text", "font_size", "color", "bold", "align", "bullet", "bullet_char", "markdown_strong", "locked"},
        "text": {"text", "font_size", "color", "bold", "align", "bullet", "bullet_char", "markdown_strong", "locked"},
        "image": {"src", "locked"},
        "line": {"x1", "y1", "x2", "y2", "color", "line_width", "width_pt", "locked"},
        "arrow": {"x1", "y1", "x2", "y2", "color", "line_width", "width_pt", "arrow_style", "thickness_cm", "locked"},
    }
    for index, item in enumerate(records):
        if not isinstance(item, dict):
            raise FreeformError(f"slide {slide_number}: element {index + 1} must be a mapping")
        element_id = item.get("id")
        if not isinstance(element_id, str) or not element_id.strip():
            raise FreeformError(f"slide {slide_number}: element {index + 1} needs a non-empty id")
        if element_id in seen:
            raise FreeformError(f"slide {slide_number}: duplicate element id {element_id!r}")
        seen.add(element_id)
        if item.get("type") not in {"shape", "text", "image", "line", "arrow"}:
            raise FreeformError(f"slide {slide_number}: {element_id} has unknown type {item.get('type')!r}")
        kind = item["type"]
        allowed_keys = common_keys | type_keys[kind]
        for key in item:
            if key not in allowed_keys:
                warnings.append(f"slide {slide_number}: element {element_id} has unknown key {key!r}; ignored")
        if kind in {"shape", "line", "arrow"}:
            if "line_width" in item and "width_pt" in item:
                warnings.append(f"slide {slide_number}: element {element_id} has both line_width and width_pt; line_width takes precedence")
            elif "width_pt" in item:
                item["line_width"] = item["width_pt"]
        if kind in {"line", "arrow"} and any(key in item for key in ("x1", "y1", "x2", "y2")):
            endpoint_keys = ("x1", "y1", "x2", "y2")
            if any(key not in item for key in endpoint_keys):
                raise FreeformError(f"slide {slide_number}: {element_id} line needs all x1/y1/x2/y2 endpoints")
            coords = [item[key] for key in endpoint_keys]
            if any(isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) for value in coords):
                raise FreeformError(f"slide {slide_number}: {element_id} line endpoints must be numbers in cm")
            item["x"], item["y"] = coords[0], coords[1]
            item["w"], item["h"] = coords[2] - coords[0], coords[3] - coords[1]
            coords = [item["x"], item["y"], item["w"], item["h"]]
        else:
            item.setdefault("w", item.get("width"))
            item.setdefault("h", item.get("height"))
            coords = [item.get(k) for k in ("x", "y", "w", "h")]
        if any(isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) for value in coords):
            raise FreeformError(f"slide {slide_number}: {element_id} x/y/w/h must be numbers in cm")
        x, y, w, h = map(float, coords)
        arrow_style = item.get("arrow_style", "block") if kind == "arrow" else None
        if kind == "arrow" and arrow_style not in {"block", "line"}:
            raise FreeformError(f"slide {slide_number}: {element_id} arrow_style must be block or line")
        if kind in {"line", "arrow"}:
            if w == 0 and h == 0:
                raise FreeformError(f"slide {slide_number}: {element_id} line endpoints must not be identical")
            line_width = item.get("line_width", 2)
            if isinstance(line_width, bool) or not isinstance(line_width, (int, float)) or not math.isfinite(line_width) or line_width <= 0:
                raise FreeformError(f"slide {slide_number}: {element_id} line width must be a positive number")
            if kind == "arrow" and arrow_style == "block":
                thickness = item.get("thickness_cm", 1.2)
                if isinstance(thickness, bool) or not isinstance(thickness, (int, float)) or not math.isfinite(thickness) or thickness <= 0:
                    raise FreeformError(f"slide {slide_number}: {element_id} thickness_cm must be a positive number")
        elif kind == "shape":
            if w <= 0 or h <= 0:
                raise FreeformError(f"slide {slide_number}: {element_id} w/h must be positive")
            line_width = item.get("line_width", 1.5)
            if isinstance(line_width, bool) or not isinstance(line_width, (int, float)) or not math.isfinite(line_width) or line_width <= 0:
                raise FreeformError(f"slide {slide_number}: {element_id} line_width must be a positive number")
        elif w <= 0 or h <= 0:
            raise FreeformError(f"slide {slide_number}: {element_id} w/h must be positive")
        end_x, end_y = (x + w, y + h) if kind in {"line", "arrow"} else (x, y)
        right, bottom = (end_x, end_y) if kind in {"line", "arrow"} else (x + w, y + h)
        bounds = (min(x, end_x), min(y, end_y), max(x, right), max(y, bottom))
        if kind == "arrow" and arrow_style == "block":
            length = math.hypot(w, h)
            thickness = float(item.get("thickness_cm", 1.2))
            angle = math.atan2(h, w)
            half_x = (abs(math.cos(angle)) * length + abs(math.sin(angle)) * thickness) / 2
            half_y = (abs(math.sin(angle)) * length + abs(math.cos(angle)) * thickness) / 2
            center_x, center_y = x + w / 2, y + h / 2
            bounds = (center_x - half_x, center_y - half_y, center_x + half_x, center_y + half_y)
        if bounds[0] < 0 or bounds[1] < 0 or bounds[2] > width or bounds[3] > height:
            warnings.append(f"slide {slide_number}: element {element_id} extends beyond {width:.2f} × {height:.2f} cm slide bounds")
        color_keys = {
            "shape": ("fill", "line_color", "color"), "text": ("color",),
            "line": ("color",), "arrow": ("color",),
        }.get(kind, ())
        for key in color_keys:
            if key in item:
                _resolve_color(item[key], styles, palette, element_id)
    return warnings


def _resolve_color(value: Any, styles: dict[str, str], palette: dict[str, str], element_id: str) -> RGBColor | None:
    if value is None:
        return None
    if not isinstance(value, str):
        raise FreeformError(f"{element_id}: color/style token must be text")
    if value in {"none", "transparent", "background"}:
        return None
    resolved = palette.get(styles.get(value, value), styles.get(value, value))
    if isinstance(resolved, str) and resolved.startswith("#") and re.fullmatch(r"#[0-9A-Fa-f]{6}", resolved):
        return RGBColor.from_string(resolved[1:])
    raise FreeformError(f"{element_id}: unknown color/style token {value!r}; use a template token or #RRGGBB")


def _rgb(value: Any, styles: dict[str, str], palette: dict[str, str], default: str) -> RGBColor | None:
    return _resolve_color(value if value is not None else default, styles, palette, "element")


def _fill(shape, value: Any, styles: dict[str, str], palette: dict[str, str], default: str = "surface") -> None:
    color = _rgb(value, styles, palette, default)
    if color is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = color


def _line(shape, value: Any, styles: dict[str, str], palette: dict[str, str], default: str = "outline") -> None:
    if value in {"none", "transparent"}:
        shape.line.fill.background()
        return
    color = _rgb(value, styles, palette, default)
    if color is not None:
        shape.line.color.rgb = color


def _set_text_style(frame, item: dict[str, Any], styles: dict[str, str], palette: dict[str, str], font_name: str) -> list[str]:
    warnings: list[str] = []
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    text = str(item.get("text", ""))
    if not text:
        return warnings
    frame.clear()
    paragraphs = text.splitlines() or [""]
    font_size = item.get("font_size", 18)
    if isinstance(font_size, bool) or not isinstance(font_size, (float, int)) or not math.isfinite(font_size) or font_size <= 0 or font_size > 200:
        raise FreeformError("font_size must be a positive number no greater than 200 pt")
    align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}.get(item.get("align", "left"))
    if align is None:
        raise FreeformError("text align must be left, center, or right")
    for i, value in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        if item.get("bullet"):
            value = re.sub(r"^\s*-\s+", "", value)
        if item.get("markdown_strong"):
            strong_parts = re.split(r"(\*\*.+?\*\*)", value)
            runs = []
            for part in strong_parts:
                if not part:
                    continue
                strong = part.startswith("**") and part.endswith("**") and len(part) >= 4
                run = paragraph.add_run()
                run.text = part[2:-2] if strong else part
                run.font.bold = bool(item.get("bold", False)) or strong
                runs.append(run)
        else:
            paragraph.text = value
        paragraph.alignment = align
        if item.get("bullet"):
            p_pr = paragraph._p.get_or_add_pPr()
            p_pr.append(parse_xml(f'<a:buChar char={quoteattr(str(item.get("bullet_char", "•")))} {nsdecls("a")}/>'))
        for run in paragraph.runs:
            if font_name:
                run.font.name = font_name
            run.font.size = Pt(font_size)
            if not item.get("markdown_strong"):
                run.font.bold = bool(item.get("bold", False))
            color = _rgb(item.get("color"), styles, palette, "text")
            if color is not None:
                run.font.color.rgb = color
    # PowerPoint performs final line breaking; this estimate reports obvious boxes that cannot fit.
    width_cm = item.get("w", 8)
    height_cm = item.get("h", 2)
    chars_per_line = max(1, int(float(width_cm) * 28 / max(6, float(font_size) * 0.55)))
    estimated_lines = sum(max(1, (len(value) + chars_per_line - 1) // chars_per_line) for value in paragraphs)
    if estimated_lines * float(font_size) * 1.25 > float(height_cm) * 28.35:
        warnings.append("text may overflow its assigned box")
    return warnings


def _crop_picture_to_frame(shape, width_emu: int, height_emu: int) -> None:
    """Center-crop a picture to fill its frame without changing its aspect ratio."""
    image_width, image_height = shape.image.size
    if image_width <= 0 or image_height <= 0 or width_emu <= 0 or height_emu <= 0:
        raise ValueError("image or frame dimensions are unavailable")

    image_ratio = image_width / image_height
    frame_ratio = width_emu / height_emu
    if math.isclose(image_ratio, frame_ratio, rel_tol=1e-9, abs_tol=1e-12):
        return

    if image_ratio > frame_ratio:
        horizontal_crop = (1 - frame_ratio / image_ratio) / 2
        shape.crop_left = horizontal_crop
        shape.crop_right = horizontal_crop
    else:
        vertical_crop = (1 - image_ratio / frame_ratio) / 2
        shape.crop_top = vertical_crop
        shape.crop_bottom = vertical_crop


def _draw_element(slide, item: dict[str, Any], styles: dict[str, str], palette: dict[str, str], font_name: str, qmd_dir: Path) -> list[str]:
    warnings: list[str] = []
    element_id = item["id"]
    kind = item["type"]
    x, y, w, h = (Cm(float(item[k])) for k in ("x", "y", "w", "h"))
    if kind == "shape":
        shape_type = {"rectangle": MSO_AUTO_SHAPE_TYPE.RECTANGLE, "round_rect": MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, "ellipse": MSO_AUTO_SHAPE_TYPE.OVAL}.get(item.get("shape", "rectangle"))
        if shape_type is None:
            raise FreeformError(f"{element_id}: shape must be rectangle, round_rect, or ellipse")
        shape = slide.shapes.add_shape(shape_type, x, y, w, h)
        _fill(shape, item.get("fill"), styles, palette)
        _line(shape, item.get("line_color"), styles, palette)
        shape.line.width = Pt(float(item.get("line_width", 1.5)))
        shape.name = f"mdst-freeform-{element_id}"
        if item.get("text"):
            warnings.extend(_set_text_style(shape.text_frame, item, styles, palette, font_name))
    elif kind == "text":
        shape = slide.shapes.add_textbox(x, y, w, h)
        shape.name = f"mdst-freeform-{element_id}"
        warnings.extend(_set_text_style(shape.text_frame, item, styles, palette, font_name))
    elif kind == "image":
        source = item.get("src")
        if not isinstance(source, str) or not source.strip():
            warnings.append(f"image {element_id} has no src; skipped")
            return warnings
        relative_source = Path(source.replace("\\", "/"))
        if relative_source.is_absolute():
            warnings.append(f"image {element_id} path escapes deck images/: {source}; skipped")
            return warnings
        parts = relative_source.parts
        if parts and parts[0].lower() == "images":
            relative_source = Path(*parts[1:])
        image_root = (qmd_dir / "images").resolve()
        image_path = (image_root / relative_source).resolve()
        try:
            image_path.relative_to(image_root)
        except ValueError:
            warnings.append(f"image {element_id} path escapes deck images/: {source}; skipped")
            return warnings
        if image_path.suffix.lower() == ".svg":
            warnings.append(f"SVG image cannot be embedded; convert to PNG: {source}")
            return warnings
        if image_path.suffix.lower() not in {".png", ".jpg", ".jpeg"} or not image_path.is_file():
            warnings.append(f"image file missing or unsupported (PNG/JPG required): {source}")
            return warnings
        try:
            shape = slide.shapes.add_picture(str(image_path), x, y, w, h)
        except Exception as exc:
            warnings.append(f"image could not be embedded: {source} ({exc})")
            return warnings
        try:
            _crop_picture_to_frame(shape, int(w), int(h))
        except Exception as exc:
            slide.shapes._spTree.remove(shape._element)
            warnings.append(
                f"image aspect ratio could not be preserved because its dimensions are unavailable: {source} ({exc}); skipped"
            )
            return warnings
        shape.name = f"mdst-freeform-{element_id}"
    elif kind == "arrow" and item.get("arrow_style", "block") == "block":
        dx, dy = float(item["w"]), float(item["h"])
        length = math.hypot(dx, dy)
        thickness = float(item.get("thickness_cm", 1.2))
        center_x, center_y = float(item["x"]) + dx / 2, float(item["y"]) + dy / 2
        shape = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW,
            Cm(center_x - length / 2), Cm(center_y - thickness / 2), Cm(length), Cm(thickness),
        )
        shape.adjustments[0] = 0.5
        shape.adjustments[1] = 0.5
        shape.rotation = math.degrees(math.atan2(dy, dx))
        shape.name = f"mdst-freeform-{element_id}"
        _fill(shape, item.get("color"), styles, palette, "accent")
        shape.line.fill.background()
    else:
        start_x, start_y, end_x, end_y = x, y, x + w, y + h
        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            min(start_x, end_x), min(start_y, end_y), max(start_x, end_x), max(start_y, end_y),
        )
        xfrm = connector._element.spPr.xfrm
        if (end_x - start_x) < 0:
            xfrm.set("flipH", "1")
        if (end_y - start_y) < 0:
            xfrm.set("flipV", "1")
        connector.name = f"mdst-freeform-{element_id}"
        _line(connector, item.get("color"), styles, palette, "accent")
        connector.line.width = Pt(float(item.get("line_width", 2)))
        if kind == "arrow":
            connector.line._get_or_add_ln().append(parse_xml(f'<a:tailEnd type="triangle" w="med" len="med" {nsdecls("a")}/>'))
    return warnings


def _remove_existing_slides(prs) -> None:
    slide_ids = prs.slides._sldIdLst
    for slide_id in list(slide_ids):
        prs.part.drop_rel(slide_id.rId)
        slide_ids.remove(slide_id)


def _choose_layout(prs):
    for layout in prs.slide_layouts:
        types = [int(ph.placeholder_format.type) for ph in layout.placeholders]
        if any(t in (1, 3) for t in types) and any(t in (2, 7) for t in types):
            return layout
    raise FreeformError("template has no layout with both a title and body placeholder")


def _selected_layouts(prs, selection: dict[str, Any] | None):
    """Resolve and validate the explicitly selected master and its layouts."""
    if selection is None:
        layout = _choose_layout(prs)
        return layout, layout
    if not isinstance(selection, dict):
        raise FreeformError("template_selection must be an object")
    master_index = selection.get("master_index")
    layout_index = selection.get("layout_index")
    cover_index = selection.get("cover_layout_index", layout_index)
    for key, value in (("master_index", master_index), ("layout_index", layout_index),
                       ("cover_layout_index", cover_index)):
        if isinstance(value, bool) or not isinstance(value, int):
            raise FreeformError(f"template_selection.{key} must be an integer")
    if not 0 <= master_index < len(prs.slide_masters):
        raise FreeformError(f"template_selection.master_index {master_index} is out of range (0..{len(prs.slide_masters) - 1})")
    master = prs.slide_masters[master_index]
    layouts = master.slide_layouts
    for key, index in (("layout_index", layout_index), ("cover_layout_index", cover_index)):
        if not 0 <= index < len(layouts):
            raise FreeformError(f"template_selection.{key} {index} is out of range for master {master_index} (0..{len(layouts) - 1})")
    layout = layouts[layout_index]
    cover = layouts[cover_index]
    expected_master_name = selection.get("master_name")
    expected_layout_name = selection.get("layout_name")
    if expected_master_name is not None and (not isinstance(expected_master_name, str) or expected_master_name != master.name):
        raise FreeformError(f"template_selection.master_name does not match master {master_index} ({master.name!r})")
    if expected_layout_name is not None and (not isinstance(expected_layout_name, str) or expected_layout_name != layout.name):
        raise FreeformError(f"template_selection.layout_name does not match layout {layout_index} ({layout.name!r})")
    for key, candidate in (("layout_index", layout), ("cover_layout_index", cover)):
        if not any(int(shape.placeholder_format.type) in (1, 3) for shape in candidate.placeholders):
            raise FreeformError(f"template_selection.{key} layout {candidate.name!r} has no title placeholder")
    return layout, cover


def apply_template_selection(prs, selection: dict[str, Any] | None) -> None:
    """Apply selected master/layout to existing slides, retaining slide content."""
    if selection is None or not prs.slides:
        return
    layout, cover = _selected_layouts(prs, selection)
    for index, slide in enumerate(prs.slides):
        target = cover if index == 0 else layout
        rel = next((item for item in slide.part.rels.values() if item.reltype.endswith("/slideLayout")), None)
        if rel is None:
            raise FreeformError(f"slide {index + 1} has no slide-layout relationship")
        rel._target = target.part
        target_by_type = {}
        for placeholder in target.placeholders:
            target_by_type.setdefault(int(placeholder.placeholder_format.type), placeholder)
        for placeholder in slide.placeholders:
            destination = target_by_type.get(int(placeholder.placeholder_format.type))
            if destination is None:
                continue
            ph = placeholder._element.xpath("./p:nvSpPr/p:nvPr/p:ph")
            if not ph:
                continue
            ph[0].set("idx", str(destination.placeholder_format.idx))
            placeholder.left = destination.left
            placeholder.top = destination.top
            placeholder.width = destination.width
            placeholder.height = destination.height


def _clear_body_placeholders(slide) -> None:
    for shape in list(slide.shapes):
        if getattr(shape, "is_placeholder", False) and int(shape.placeholder_format.type) in (2, 7):
            shape._element.getparent().remove(shape._element)


def _text_body(slide, lines: list[str], font_name: str, styles: dict[str, str], palette: dict[str, str], body_style: dict[str, Any], slide_width_cm: float, slide_height_cm: float) -> list[str]:
    clean = [line for line in lines if line.strip()]
    if not clean:
        return []
    body = slide.shapes.add_textbox(Cm(1.8), Cm(3.0), Cm(slide_width_cm - 3.6), Cm(slide_height_cm - 4.0))
    body.name = "mdst-freeform-body"
    frame = body.text_frame
    frame.word_wrap = True
    frame.margin_left = Cm(.1); frame.margin_right = Cm(.1); frame.margin_top = Cm(.05); frame.margin_bottom = Cm(.05)
    warnings = []
    for index, line in enumerate(clean):
        bullet = bool(re.match(r"^\s*[-*+]\s+", line))
        value = re.sub(r"^\s*[-*+]\s+", "", line)
        if index == 0:
            paragraph = frame.paragraphs[0]
        else:
            paragraph = frame.add_paragraph()
        paragraph.text = value
        paragraph.level = 0
        if bullet:
            p_pr = paragraph._p.get_or_add_pPr()
            p_pr.set("marL", str(int(body_style.get("left_indent_emu", 0))))
            p_pr.set("indent", str(int(body_style.get("hanging_indent_emu", 0))))
            p_pr.append(parse_xml(f'<a:buFont typeface="{body_style.get("bullet_font", "Arial")}" {nsdecls("a")}/>'))
            p_pr.append(parse_xml(f'<a:buChar char="{body_style["bullet_char"]}" {nsdecls("a")}/>'))
        paragraph.space_before = Pt(body_style.get("space_before_pt", 0))
        paragraph.line_spacing = body_style.get("line_spacing", 1.0)
        for run in paragraph.runs:
            if font_name:
                run.font.name = font_name
            run.font.size = Pt(body_style["font_size_pt"] if bullet else body_style["font_size_pt"])
            run.font.color.rgb = _rgb("text", styles, palette, "text") or RGBColor(20, 40, 70)
    if len(clean) > 12 or any(len(line) > int(slide_width_cm * 28 / max(6, body_style["font_size_pt"] * .55)) for line in clean):
        warnings.append("body text may overflow its assigned area; review slide density")
    return warnings


def _reapply_preserved(prs, qmd_path: Path) -> list[str]:
    manifest_path = qmd_path.parent / "deck.preserved.yaml"
    if not manifest_path.is_file():
        return []
    try:
        manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as exc:
        raise FreeformError(f"deck.preserved.yaml is unreadable: {exc}") from exc
    if not isinstance(manifest, dict) or manifest.get("schema_version") != 1:
        raise FreeformError("deck.preserved.yaml has an unsupported schema_version")
    warnings: list[str] = []
    for entry in manifest.get("entries", []):
        slide_id = str(entry.get("slide_id", ""))
        slide = next((candidate for candidate in prs.slides if candidate.name == slide_id), None)
        if slide is None:
            warnings.append(f"PRESERVED: orphan slide {slide_id} element {entry.get('element_id')} not found; manifest retained")
            continue
        snapshot = (qmd_path.parent / str(entry.get("snapshot", ""))).resolve()
        try:
            snapshot.relative_to(qmd_path.parent.resolve())
        except ValueError as exc:
            raise FreeformError("preserved snapshot path escapes deck directory") from exc
        if not snapshot.is_file():
            raise FreeformError(f"preserved snapshot is missing: {entry.get('snapshot')}")
        try:
            source_prs = Presentation(str(snapshot))
            source_slide = next(candidate for candidate in source_prs.slides if candidate.name == slide_id)
            source_shapes = [candidate for candidate in source_slide.shapes if candidate.name == entry.get("shape_name")]
            source_shape = source_shapes[int(entry.get("occurrence", 0))]
        except Exception as exc:
            raise FreeformError(f"preserved shape could not be read for {slide_id}:{entry.get('element_id')}: {exc}") from exc

        copied = deepcopy(source_shape._element)
        rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        rel_ids = {value for element in copied.iter() for key, value in element.attrib.items() if key.startswith("{" + rel_ns + "}")}
        source_rels = source_slide.part.rels
        replacements: dict[str, str] = {}
        for old_rid in rel_ids:
            if old_rid not in source_rels:
                raise FreeformError(f"unresolved relationship {old_rid} in preserved shape {entry.get('element_id')}")
            relationship = source_rels[old_rid]
            if relationship.is_external:
                raise FreeformError(f"external relationship cannot be preserved for {entry.get('element_id')}")
            if relationship.reltype == RT.IMAGE:
                image = PptxImage.from_blob(relationship.target_part.blob)
                image_part = ImagePart.new(prs.part.package, image)
                new_rid = slide.part.relate_to(image_part, RT.IMAGE)
            else:
                raise FreeformError(f"unsupported preserved relationship {relationship.reltype} for {entry.get('element_id')}")
            replacements[old_rid] = new_rid
        for element in copied.iter():
            for key, value in list(element.attrib.items()):
                if key.startswith("{" + rel_ns + "}") and value in replacements:
                    element.set(key, replacements[value])

        element_id = str(entry.get("element_id", ""))
        desired_name = entry.get("shape_name") if entry.get("kind") == "title" else f"{ELEMENT_PREFIX}{element_id}"
        nv = copied.xpath(".//p:cNvPr")
        if not nv:
            raise FreeformError(f"preserved shape has no cNvPr id: {element_id}")
        max_id = max((int(node.get("id", "0")) for node in slide.shapes._spTree.xpath(".//p:cNvPr")), default=0)
        nv[0].set("id", str(max_id + 1))
        nv[0].set("name", str(desired_name))
        if entry.get("kind") == "title":
            existing = next((candidate for candidate in slide.shapes
                if candidate.is_placeholder and int(candidate.placeholder_format.type) in (1, 3)), None)
        else:
            existing = next((candidate for candidate in slide.shapes if candidate.name == desired_name), None)
        if existing is not None:
            slide.shapes._spTree.remove(existing._element)
        position = max(2, min(2 + int(entry.get("z_index", len(slide.shapes))), len(slide.shapes._spTree)))
        slide.shapes._spTree.insert(position, copied)
        warnings.append(f"PRESERVED: slide {slide_id} element {element_id} reapplied (locked manual design)")
    source = qmd_path.read_text(encoding="utf-8")
    _metadata, body = _front_matter(source)
    fmt = _metadata.get("format")
    pptx_fmt = fmt.get("pptx") if isinstance(fmt, dict) else None
    slide_level = pptx_fmt.get("slide-level", 2) if isinstance(pptx_fmt, dict) else 2
    manifest_ids = {(str(entry.get("slide_id")), str(entry.get("element_id"))) for entry in manifest.get("entries", [])}
    for index, spec in enumerate(_split_slides(body, slide_level), start=1):
        slide_id = spec.get("slide_id", "")
        _lines, records = _extract_elements(spec["lines"], index)
        for record in records:
            if record.get("locked") and (str(slide_id), str(record.get("id"))) not in manifest_ids:
                warnings.append(f"PRESERVED: locked element {slide_id}:{record.get('id')} has no manifest entry; rendered from QMD")
    return warnings


def generate(pptx_path: Path, qmd_path: Path, apply_preserved: bool = True) -> list[str]:
    qmd_path, pptx_path = Path(qmd_path).resolve(), Path(pptx_path).resolve()
    original_qmd = qmd_path.read_bytes()
    source = original_qmd.decode("utf-8")
    metadata, body = _front_matter(source)
    if metadata.get(FORMAT_MARKER) != FORMAT_VERSION:
        raise FreeformError(f"QMD must explicitly set {FORMAT_MARKER}: {FORMAT_VERSION}")
    template_path = _template_path(metadata, qmd_path)
    template_id = str(metadata.get("template-id", ""))
    if not template_id:
        metadata_path = qmd_path.parent / "deck.json"
        try:
            deck_metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
            template_id = str(deck_metadata.get("template_id", "")) if isinstance(deck_metadata, dict) else ""
        except (OSError, json.JSONDecodeError):
            template_id = ""
    if not template_id:
        candidate_id = template_path.parent.name
        template_id = candidate_id if candidate_id in SEMANTIC_STYLES else "unknown"
    prs = Presentation(str(template_path))
    slide_width, slide_height = prs.slide_width / EMU_PER_CM, prs.slide_height / EMU_PER_CM
    info = template_info(template_id, template_path)
    requested_font = metadata.get("font_family")
    font_name = str(requested_font) if requested_font else None
    deck_selection = None
    metadata_path = qmd_path.parent / "deck.json"
    try:
        deck_metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
        deck_selection = deck_metadata.get("template_selection") if isinstance(deck_metadata, dict) else None
    except (OSError, json.JSONDecodeError):
        pass
    layout, cover_layout = _selected_layouts(prs, deck_selection)
    selected_master = layout.slide_master
    styles = info["semantic_styles"] or info["generic_style_fallback"]["values"]
    palette = _theme_palette(template_path, selected_master)
    body_style = _master_body_text_style(template_path, selected_master)
    _remove_existing_slides(prs)
    format_meta = metadata.get("format")
    pptx_meta = format_meta.get("pptx") if isinstance(format_meta, dict) else None
    slide_level = pptx_meta.get("slide-level", 2) if isinstance(pptx_meta, dict) else 2
    if isinstance(slide_level, bool) or not isinstance(slide_level, int) or not 1 <= slide_level <= 6:
        raise FreeformError("format.pptx.slide-level must be an integer from 1 to 6")
    warnings: list[str] = []
    source = _persist_missing_slide_ids(qmd_path, source, slide_level, warnings)
    metadata, body = _front_matter(source)
    slides = _split_slides(body, slide_level)
    for index, spec in enumerate(slides, start=1):
        notes = _extract_notes(spec)
        lines, records = _extract_elements(spec["lines"], index)
        warnings.extend(_validate_records(records, index, set(), slide_width, slide_height, styles, palette))
        slide = prs.slides.add_slide(cover_layout if index == 1 else layout)
        title = next((shape for shape in slide.shapes if getattr(shape, "is_placeholder", False) and int(shape.placeholder_format.type) in (1, 3)), None)
        title_text = spec["title"] or (str(metadata.get("title", "")) if index == 1 else "")
        if title is None:
            raise FreeformError(f"template layout {layout.name!r} did not create a title placeholder")
        if title_text:
            title.text = title_text
        _clear_body_placeholders(slide)
        warnings.extend(_text_body(slide, lines, font_name, styles, palette, body_style, slide_width, slide_height))
        for item in records:
            if item.get("bullet"):
                item["bullet_char"] = body_style.get("bullet_char", "•")
            warnings.extend(_draw_element(slide, item, styles, palette, font_name, qmd_path.parent))
        slide_id = spec.get("slide_id")
        if not slide_id:
            raise FreeformError(f"slide {index}: failed to persist stable slide-id")
        slide.name = slide_id
        if notes:
            try:
                slide.notes_slide.notes_text_frame.text = notes
            except (AttributeError, ValueError):
                warnings.append(f"slide {index}: presenter notes could not be embedded by this python-pptx version")
    if apply_preserved:
        warnings.extend(_reapply_preserved(prs, qmd_path))
    pptx_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(prefix=f".{pptx_path.name}.", suffix=".tmp", dir=str(pptx_path.parent))
    os.close(fd)
    temporary_path = Path(temporary_name)
    try:
        prs.save(str(temporary_path))
        os.replace(temporary_path, pptx_path)
    finally:
        temporary_path.unlink(missing_ok=True)
    return warnings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--qmd", type=Path, required=True)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--print-template", action="store_true", help="print the resolved reference-doc path")
    args = parser.parse_args(argv)
    try:
        if args.print_template:
            metadata, _ = _front_matter(args.qmd.read_text(encoding="utf-8"))
            print(_template_path(metadata, args.qmd))
            return 0
        if args.output is None:
            parser.error("--output is required unless --print-template is used")
        for warning in generate(args.output, args.qmd):
            print(f"M7-WARNING: {warning}")
    except (FreeformError, OSError, ValueError, yaml.YAMLError) as exc:
        print(f"M7-ERROR: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
