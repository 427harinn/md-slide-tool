"""Explicit prototype that composes semantic QMD blocks with deck.design.yaml."""

from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml

try:
    from scripts.freeform_pptx import (
        FORMAT_MARKER, FORMAT_VERSION, FreeformError, _extract_notes, _front_matter,
        _split_slides, _estimated_wrapped_lines, generate as generate_freeform,
    )
except ModuleNotFoundError:
    from freeform_pptx import (
        FORMAT_MARKER, FORMAT_VERSION, FreeformError, _extract_notes, _front_matter,
        _split_slides, _estimated_wrapped_lines, generate as generate_freeform,
    )


BLOCK_OPEN = re.compile(r"^\s*:::\s*\{\s*#([\w-]+)\s*\}\s*$")
DEFAULT_STYLES: dict[str, dict[str, Any]] = {
    "heading": {"font_size": 24, "bold": True, "color": "#0066FF", "align": "center"},
    "body": {"font_size": 18, "bold": False, "color": "#000000", "align": "left"},
    "strong": {"font_size": 18, "bold": True, "color": "#0066FF", "align": "left"},
}
CARD_INSET_CM = 0.45
CARD_BODY_TOP_GAP_CM = 0.18
TEXT_LINE_HEIGHT = 1.25


class SeparationError(ValueError):
    """A content/design contract violation with a useful slide/block location."""


class _UniqueKeyLoader(yaml.SafeLoader):
    """Keep duplicate YAML keys observable so duplicate design IDs cannot vanish."""

    def construct_mapping(self, node, deep=False):
        mapping = {}
        for key_node, value_node in node.value:
            key = self.construct_object(key_node, deep=deep)
            if key in mapping:
                raise yaml.constructor.ConstructorError(
                    "while constructing a design mapping", node.start_mark,
                    f"found duplicate key {key!r}", key_node.start_mark,
                )
            mapping[key] = self.construct_object(value_node, deep=deep)
        return mapping


@dataclass
class SeparationResult:
    output: Path
    warnings: list[str]
    warning_details: list[dict[str, Any]]


def _read_mapping(path: Path, label: str) -> dict[str, Any]:
    try:
        source = path.read_text(encoding="utf-8")
        value = yaml.load(source, Loader=_UniqueKeyLoader)
    except OSError as exc:
        raise SeparationError(f"{label} could not be read: {exc}") from exc
    except yaml.constructor.ConstructorError as exc:
        duplicate = re.search(r"found duplicate key ['\"]([^'\"]+)['\"]", str(exc))
        if duplicate and label == "design":
            lines = source.splitlines()
            line_number = exc.problem_mark.line
            preceding = lines[:line_number + 1]
            slide_id = next((match.group(1) for line in reversed(preceding)
                             if (match := re.match(r"^\s*-?\s*slide_id:\s*['\"]?([^\s'\"]+)", line))), "unknown")
            block_id = duplicate.group(1)
            blocks_line = next((index for index in range(line_number, -1, -1)
                                if re.match(r"^\s*blocks:\s*(?:#.*)?$", lines[index])), None)
            if blocks_line is not None:
                parent_indent = len(lines[blocks_line]) - len(lines[blocks_line].lstrip())
                child_indent = next((len(line) - len(line.lstrip()) for line in lines[blocks_line + 1:line_number]
                                     if line.strip() and not line.lstrip().startswith("#")), None)
                duplicate_indent = len(lines[line_number]) - len(lines[line_number].lstrip())
                if child_indent == duplicate_indent and child_indent is not None and child_indent > parent_indent:
                    raise SeparationError(f"slide {slide_id}, block {block_id}: duplicate design block id") from exc
            raise SeparationError(f"slide {slide_id}: design YAML has duplicate key {block_id!r}") from exc
        raise SeparationError(f"{label} has an invalid YAML mapping: {exc}") from exc
    except (OSError, yaml.YAMLError) as exc:
        raise SeparationError(f"{label} could not be read as YAML: {exc}") from exc
    if not isinstance(value, dict):
        raise SeparationError(f"{label} must be a YAML mapping")
    return value


def _parse_content_slide(spec: dict[str, Any], number: int) -> tuple[list[dict[str, Any]], str]:
    slide_id = spec.get("slide_id")
    if not isinstance(slide_id, str) or not slide_id:
        raise SeparationError(f"slide {number}: ## heading needs slide-id")
    notes = _extract_notes(spec)
    lines = spec["lines"]
    blocks: list[dict[str, Any]] = []
    remaining: list[str] = []
    index = 0
    while index < len(lines):
        match = BLOCK_OPEN.match(lines[index])
        if not match:
            remaining.append(lines[index])
            index += 1
            continue
        block_id = match.group(1)
        block_lines: list[str] = []
        index += 1
        while index < len(lines) and not re.match(r"^\s*:::\s*$", lines[index]):
            if BLOCK_OPEN.match(lines[index]):
                raise SeparationError(f"slide {slide_id}, block {block_id}: nested content blocks are unsupported")
            block_lines.append(lines[index])
            index += 1
        if index >= len(lines):
            raise SeparationError(f"slide {slide_id}, block {block_id}: content block is not closed")
        index += 1
        blocks.append({"id": block_id, "lines": block_lines})
    if any(line.strip() for line in remaining):
        visible = next(line.strip() for line in remaining if line.strip())
        raise SeparationError(f"slide {slide_id}: visible text outside a content block: {visible!r}")
    seen: set[str] = set()
    for block in blocks:
        if block["id"] in seen:
            raise SeparationError(f"slide {slide_id}, block {block['id']}: duplicate QMD block id")
        seen.add(block["id"])
    return blocks, notes


def _design_indexes(design: dict[str, Any]) -> dict[str, dict[str, Any]]:
    slides = design.get("slides")
    if not isinstance(slides, list):
        raise SeparationError("design: slides must be an array")
    indexed: dict[str, dict[str, Any]] = {}
    for entry in slides:
        if not isinstance(entry, dict) or not isinstance(entry.get("slide_id"), str):
            raise SeparationError("design: each slide needs a slide_id")
        slide_id = entry["slide_id"]
        if slide_id in indexed:
            raise SeparationError(f"slide {slide_id}: duplicate slide_id in design")
        if not isinstance(entry.get("blocks", {}), dict):
            raise SeparationError(f"slide {slide_id}: design blocks must be a mapping")
        indexed[slide_id] = entry
    return indexed


def _resolve_style(block: dict[str, Any], role: str) -> dict[str, Any]:
    styles = block.get("styles", {})
    if not isinstance(styles, dict):
        raise SeparationError(f"block {block.get('id')}: styles must be a mapping")
    style = dict(DEFAULT_STYLES[role])
    body = styles.get("body", {})
    if role == "strong":
        if isinstance(body, dict):
            style.update(body)
        style.update(DEFAULT_STYLES["strong"])
        style["bold"] = True
    override = styles.get(role, {})
    if override is not None:
        if not isinstance(override, dict):
            raise SeparationError(f"block {block.get('id')}: styles.{role} must be a mapping")
        style.update(override)
    return style


def _styled_text(element_id: str, text: str, box: tuple[float, float, float, float], style: dict[str, Any], bullet: bool = False) -> dict[str, Any]:
    x, y, w, h = box
    record: dict[str, Any] = {"id": element_id, "type": "text", "text": text, "x": x, "y": y, "w": w, "h": h}
    for key in ("font_size", "bold", "color", "align"):
        if key in style:
            record[key] = style[key]
    if bullet:
        record["bullet"] = True
    record["markdown_strong"] = True
    return record


def _natural_text_height(text: str, width: float, style: dict[str, Any], *,
                         bullet: bool = False, markdown_strong: bool = False) -> float:
    """Estimate wrapped line count and return a font-relative text box height in cm."""
    font_size = float(style.get("font_size", 18))
    width_pt = width * 72 / 2.54 - 14.4
    line_count = _estimated_wrapped_lines(text, width_pt, font_size,
                                          markdown_strong=markdown_strong, bullet=bullet)
    return (font_size * TEXT_LINE_HEIGHT * line_count + 7.2) * 2.54 / 72


def _append_text_rows(
    records: list[dict[str, Any]], block_id: str, active_lines: list[tuple[str, str, bool]],
    x: float, y: float, width: float, bottom: float, styles: list[dict[str, Any]],
    warnings: list[str], warning_details: list[dict[str, Any]], page: int, slide_id: str,
) -> None:
    """Place text at natural line heights and report rows beyond their assigned block."""
    cursor = y
    natural_heights = [_natural_text_height(line[0], width, style, bullet=line[2], markdown_strong=True)
                       for line, style in zip(active_lines, styles)]
    for row, (((text, _role, bullet), style), row_height) in enumerate(zip(zip(active_lines, styles), natural_heights)):
        element_id = f"{block_id}-body-{row + 1}"
        records.append(_styled_text(element_id, text, (x, cursor, width, row_height), style, bullet))
        if cursor + row_height > bottom + 1e-6:
            warnings.append("text may overflow its assigned box")
            warning_details.append({"code": "text_overflow_risk", "message": "text may overflow its assigned box",
                                    "page": page, "slide_id": slide_id, "element_id": element_id,
                                    "severity": "warning"})
        cursor += row_height


def _compose_block(slide_id: str, block: dict[str, Any], design: dict[str, Any], warnings: list[str],
                   warning_details: list[dict[str, Any]], page: int) -> list[dict[str, Any]]:
    block_id = block["id"]
    x, y = float(design["x"]), float(design["y"])
    width = float(design.get("width", design.get("w")))
    height = float(design.get("height", design.get("h")))
    if width <= 0 or height <= 0:
        raise SeparationError(f"slide {slide_id}, block {block_id}: width and height must be positive")
    card = "shape" in design
    heading_text: str | None = None
    body_lines: list[tuple[str, str, bool]] = []
    for line in block["lines"]:
        heading = re.match(r"^\s*###\s+(.+?)\s*$", line)
        if heading and heading_text is None:
            heading_raw = heading.group(1).strip()
            heading_whole_strong = bool(re.fullmatch(r"\*\*.+\*\*", heading_raw))
            heading_text = heading_raw.replace("**", "")
            if "**" in heading_raw and not heading_whole_strong:
                warnings.append(f"slide {slide_id}, block {block_id}: partial inline strong in heading was flattened; use one whole-line strong span")
            continue
        text = re.sub(r"^\s*###\s+", "", line).rstrip()
        bullet = bool(re.match(r"^\s*-\s+", text))
        if bullet:
            text = re.sub(r"^\s*-\s+", "", text)
        whole_strong = bool(re.fullmatch(r"\s*\*\*.+\*\*\s*", text))
        body_lines.append((text, "strong" if whole_strong else "body", bullet))
    records: list[dict[str, Any]] = []
    active_lines = [(text, role, bullet) for text, role, bullet in body_lines if text.strip()]
    if card:
        records.append({
            "id": f"{block_id}-frame", "type": "shape", "shape": design["shape"],
            "x": x, "y": y, "w": width, "h": height,
            "fill": design.get("fill", "white"), "line_color": design.get("line_color", "outline"),
            "line_width": design.get("line_width", 1.5),
        })
        inset = min(CARD_INSET_CM, width / 8, height / 8)
        content_x, content_w = x + inset, width - 2 * inset
        heading_y = y + inset
        content_bottom = y + height - inset
        heading_style = _resolve_style(design, "heading") if heading_text else None
        heading_h = _natural_text_height(heading_text, content_w, heading_style) if heading_text and heading_style else 0
        if heading_h > max(0.0, content_bottom - heading_y) + 1e-6:
            warnings.append("text may overflow its assigned box")
            warning_details.append({"code": "text_overflow_risk", "message": "text may overflow its assigned box",
                                    "page": page, "slide_id": slide_id, "element_id": f"{block_id}-heading",
                                    "severity": "warning"})
        if heading_text:
            records.append(_styled_text(f"{block_id}-heading", heading_text,
                                        (content_x, heading_y, content_w, heading_h), heading_style))
        body_y = heading_y + heading_h
        if heading_text and active_lines:
            body_y = min(content_bottom, body_y + min(CARD_BODY_TOP_GAP_CM, max(0.0, content_bottom - body_y)))
        if active_lines:
            row_styles = [_resolve_style(design, role) for _, role, _ in active_lines]
            _append_text_rows(records, block_id, active_lines, content_x, body_y, content_w, content_bottom,
                              row_styles, warnings, warning_details, page, slide_id)
    else:
        content_bottom = y + height
        heading_style = _resolve_style(design, "heading") if heading_text else None
        heading_h = _natural_text_height(heading_text, width, heading_style) if heading_text and heading_style else 0
        if heading_h > max(0.0, content_bottom - y) + 1e-6:
            warnings.append("text may overflow its assigned box")
            warning_details.append({"code": "text_overflow_risk", "message": "text may overflow its assigned box",
                                    "page": page, "slide_id": slide_id, "element_id": f"{block_id}-heading",
                                    "severity": "warning"})
        if heading_text:
            records.append(_styled_text(f"{block_id}-heading", heading_text,
                                        (x, y, width, heading_h), heading_style))
        if active_lines:
            body_y = y + heading_h
            row_styles = [_resolve_style(design, role) for _, role, _ in active_lines]
            _append_text_rows(records, block_id, active_lines, x, body_y, width, content_bottom,
                              row_styles, warnings, warning_details, page, slide_id)
    return records


def compose(qmd_path: Path, design_path: Path, output: Path) -> SeparationResult:
    qmd_path, design_path, output = Path(qmd_path).resolve(), Path(design_path).resolve(), Path(output).resolve()
    try:
        metadata, body = _front_matter(qmd_path.read_text(encoding="utf-8"))
    except (OSError, FreeformError) as exc:
        raise SeparationError(f"QMD could not be read: {exc}") from exc
    design = _read_mapping(design_path, "design")
    design_slides = _design_indexes(design)
    slide_specs = _split_slides(body, 2)
    qmd_slides: dict[str, tuple[dict[str, Any], list[dict[str, Any]], str]] = {}
    warnings: list[str] = []
    warning_details: list[dict[str, Any]] = []
    for number, spec in enumerate(slide_specs, 1):
        slide_id = spec.get("slide_id")
        if not slide_id:
            raise SeparationError(f"slide {number}: ## heading needs slide-id")
        if slide_id in qmd_slides:
            raise SeparationError(f"slide {slide_id}: duplicate slide_id in QMD")
        blocks, notes = _parse_content_slide(spec, number)
        qmd_slides[slide_id] = (spec, blocks, notes)
    if set(qmd_slides) != set(design_slides):
        missing_design = sorted(set(qmd_slides) - set(design_slides))
        missing_qmd = sorted(set(design_slides) - set(qmd_slides))
        if missing_design:
            raise SeparationError(f"slide_id mismatch: QMD slide {missing_design[0]} has no matching design slide")
        raise SeparationError(f"slide_id mismatch: design slide {missing_qmd[0]} has no matching QMD slide")

    generated_slides: list[dict[str, Any]] = []
    for number, (slide_id, (spec, blocks, notes)) in enumerate(qmd_slides.items(), start=1):
        design_slide = design_slides[slide_id]
        design_blocks = design_slide.get("blocks", {})
        qmd_ids = [block["id"] for block in blocks]
        for block_id in design_blocks:
            if qmd_ids.count(block_id) > 1:
                raise SeparationError(f"slide {slide_id}, block {block_id}: duplicate design block id")
            if block_id not in qmd_ids:
                raise SeparationError(f"slide {slide_id}, block {block_id}: design references a block missing from QMD")
        for block in blocks:
            block_id = block["id"]
            if block_id not in design_blocks:
                raise SeparationError(f"slide {slide_id}, block {block_id}: QMD block has no design assignment")
        records: list[dict[str, Any]] = []
        for block in blocks:
            records.extend(_compose_block(slide_id, block, design_blocks[block["id"]], warnings,
                                          warning_details, number))
        decorative = design_slide.get("elements", [])
        if not isinstance(decorative, list):
            raise SeparationError(f"slide {slide_id}: elements must be an array")
        records.extend(decorative)
        heading = f"## {spec['title']} {{slide-id=\"{slide_id}\"}}"
        chunks = [heading]
        if records:
            chunks.append("```slide-elements\n" + yaml.safe_dump(records, allow_unicode=True, sort_keys=False).rstrip() + "\n```")
        if notes:
            chunks.append("::: {.notes}\n" + notes + "\n:::")
        generated_slides.append({"title": spec["title"], "body": "\n\n".join(chunks)})

    reference_doc = metadata.get("reference-doc") or metadata.get("template")
    if not isinstance(reference_doc, str):
        raise SeparationError("QMD front matter needs reference-doc or template pointing to template.pptx")
    template_path = Path(reference_doc)
    if not template_path.is_absolute():
        template_path = (qmd_path.parent / template_path).resolve()
    generated_metadata = {
        FORMAT_MARKER: FORMAT_VERSION,
        "reference-doc": str(template_path),
        "template-id": metadata.get("template-id", "company_blue"),
        "title": metadata.get("title", ""),
        "subtitle": metadata.get("subtitle", ""),
    }
    temp_qmd_text = "---\n" + yaml.safe_dump(generated_metadata, allow_unicode=True, sort_keys=False).rstrip() + "\n---\n\n" + "\n\n".join(item["body"] for item in generated_slides) + "\n"
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(prefix=".mdst-separated-", suffix=".qmd", dir=qmd_path.parent,
                                     mode="w", encoding="utf-8", delete=False) as handle:
        temp_qmd = Path(handle.name)
        handle.write(temp_qmd_text)
    try:
        warnings.extend(generate_freeform(output, temp_qmd, warning_details=warning_details))
    finally:
        temp_qmd.unlink(missing_ok=True)
    return SeparationResult(output=output, warnings=warnings, warning_details=warning_details)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--qmd", type=Path, required=True)
    parser.add_argument("--design", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        result = compose(args.qmd, args.design, args.output)
    except (SeparationError, FreeformError, OSError, ValueError, yaml.YAMLError) as exc:
        print(json.dumps({"status": "incomplete", "error": str(exc)}, ensure_ascii=False))
        return 1
    print(json.dumps({"status": "success", "output": str(result.output), "warnings": result.warnings,
                      "warning_details": result.warning_details}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
