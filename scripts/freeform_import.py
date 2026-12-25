"""Import supported manual PowerPoint edits into freeform slide-elements."""

from __future__ import annotations

import math
import hashlib
import json
import re
import shutil
import tempfile
from copy import deepcopy
from pathlib import Path
from typing import Any

import yaml
from lxml import etree
from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

import freeform_pptx


EMU_PER_CM = freeform_pptx.EMU_PER_CM
ELEMENT_PREFIX = "mdst-freeform-"
SLIDE_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*#*\s*$")
FENCE_RE = re.compile(r"^\s*(`{3,}|~{3,})(.*)$")
NOTES_OPEN_RE = freeform_pptx.NOTES_OPEN_RE
NOTES_CLOSE_RE = freeform_pptx.NOTES_CLOSE_RE


def _slide_elements_ranges(body: str, slide_level: int) -> list[tuple[str | None, int, int, str]]:
    """Return slide ID and source range for each slide-elements YAML block."""
    lines = body.splitlines(keepends=True)
    ranges: list[tuple[str | None, int, int, str]] = []
    offset = 0
    slide_id: str | None = None
    fence: tuple[str, int, str, int] | None = None
    in_notes = False
    for line in lines:
        bare = line.rstrip("\r\n")
        match = FENCE_RE.match(bare)
        if fence is not None:
            char, size, info, content_start = fence
            if match and match.group(1)[0] == char and len(match.group(1)) >= size:
                if info.strip().split(maxsplit=1)[0:1] == ["slide-elements"]:
                    block_start = content_start
                    block_end = offset
                    ranges.append((slide_id, block_start, block_end, body[block_start:block_end]))
                fence = None
            offset += len(line)
            continue
        heading = SLIDE_HEADING_RE.match(bare)
        if not in_notes and heading and len(heading.group(1)) == slide_level:
            raw_title = heading.group(2)
            attrs = re.search(r"\s+\{([^{}]*)\}\s*$", raw_title)
            values = re.findall(r'(?:^|\s)slide-id\s*=\s*["\']([^"\']+)["\'](?:\s|$)', attrs.group(1)) if attrs else []
            slide_id = values[0] if len(values) == 1 else None
        if NOTES_OPEN_RE.match(bare):
            in_notes = True
        elif in_notes and NOTES_CLOSE_RE.match(bare):
            in_notes = False
        if match:
            info = match.group(2).strip()
            fence = (match.group(1)[0], len(match.group(1)), info, offset + len(line))
        offset += len(line)
    return ranges


def _records(block: str) -> list[dict[str, Any]]:
    value = yaml.safe_load(block) or []
    if not isinstance(value, list) or any(not isinstance(item, dict) for item in value):
        raise ValueError("slide-elements block must be a YAML array of mappings")
    return value


def _color_hex(color) -> str | None:
    try:
        if color.type != MSO_COLOR_TYPE.RGB:
            return None
        return "#" + "".join(f"{component:02X}" for component in color.rgb)
    except (AttributeError, TypeError, ValueError):
        return None


def _fill_color(shape) -> tuple[str | None, str | None]:
    """Return a QMD color and a reason when a visible fill is not representable."""
    try:
        fill = shape.fill
        if fill.type == MSO_FILL.SOLID:
            value = _color_hex(fill.fore_color)
            return value, None if value else "non-RGB fill color"
        if fill.type is None:
            return "none", None
        return None, "gradient or patterned fill"
    except (AttributeError, ValueError):
        return None, "unsupported fill"


def _line_color(shape) -> tuple[str | None, str | None]:
    try:
        line = shape.line
        if line.fill.type is None:
            return "none", None
        if line.fill.type == MSO_FILL.SOLID:
            value = _color_hex(line.color)
            return value, None if value else "non-RGB line color"
        return None, "gradient or patterned line"
    except (AttributeError, ValueError):
        return None, "unsupported line color"


def _uniform_text_color(shape) -> tuple[str | None, str | None]:
    colors = []
    try:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.text:
                    value = _color_hex(run.font.color)
                    if value is None:
                        return None, "text color is not a direct RGB value"
                    colors.append(value)
    except (AttributeError, ValueError):
        return None, "text color cannot be read"
    if not colors:
        return None, None
    if len(set(colors)) != 1:
        return None, "text has mixed colors"
    return colors[0], None


def _uniform_font_size(shape) -> tuple[float | None, str | None]:
    sizes = []
    try:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.text:
                    if run.font.size is None:
                        return None, "font size is inherited or unspecified"
                    sizes.append(round(float(run.font.size.pt), 2))
    except (AttributeError, ValueError):
        return None, "font size cannot be read"
    if not sizes:
        return None, None
    if len(set(sizes)) != 1:
        return None, "text has mixed font sizes"
    return sizes[0], None


def _yaml_value(value: Any) -> str:
    dumped = yaml.safe_dump(value, allow_unicode=True, default_flow_style=True, sort_keys=False).strip()
    return dumped.removesuffix("\n...").strip()


def _image_content_changed(shape, baseline) -> bool:
    try:
        if shape.image.blob != baseline.image.blob:
            return True
    except (AttributeError, ValueError):
        return True
    try:
        source_rect = shape._element.blipFill.find(f"{{{freeform_pptx.NS_A}}}srcRect")
        baseline_rect = baseline._element.blipFill.find(f"{{{freeform_pptx.NS_A}}}srcRect")
        current_attrs = source_rect.attrib if source_rect is not None else {}
        baseline_attrs = baseline_rect.attrib if baseline_rect is not None else {}
        if current_attrs != baseline_attrs:
            return True
    except (AttributeError, TypeError, ValueError):
        return True
    return False


def _image_effect_signature(shape) -> tuple[str, ...]:
    names = {"alphaBiLevel", "alphaCeiling", "alphaFloor", "alphaInv", "alphaMod", "alphaModFix",
             "alphaRepl", "biLevel", "blur", "clrChange", "clrRepl", "duotone", "grayscl", "hsl", "lum", "tint"}
    try:
        blip = shape._element.blipFill.blip
        return tuple(sorted(element.tag.rsplit("}", 1)[-1] for element in blip.iter()
                            if element.tag.rsplit("}", 1)[-1] in names))
    except AttributeError:
        return ()


def _manual_text_style_unsupported(shape) -> bool:
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if not run.text:
                continue
            run_properties = run._r.rPr
            if (run.font.name or run.font.italic or run.font.underline
                    or run._r.xpath("./a:hlinkClick")
                    or (run_properties is not None and (run_properties.get("strike") not in (None, "no")
                        or run_properties.get("baseline") is not None))):
                return True
    return False


def _element_unsupported_edits(shape, item: dict[str, Any], baseline) -> list[str]:
    """Detect changed PPTX properties that freeform QMD cannot express."""
    issues: list[str] = []
    element_id = item.get("id", "?")
    if shape.shape_type != baseline.shape_type and shape.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
        issues.append("unsupported shape kind")
    if not (item.get("type") == "arrow" and item.get("arrow_style", "block") == "block") and abs(float(getattr(shape, "rotation", 0) or 0) - float(getattr(baseline, "rotation", 0) or 0)) > 0.01:
        issues.append("rotation")
    kind = item.get("type")
    if kind == "shape":
        fill, fill_issue = _fill_color(shape)
        baseline_fill, _ = _fill_color(baseline)
        if fill_issue and fill != baseline_fill:
            issues.append("fill style")
        try:
            if abs(float(shape.fill.transparency or 0) - float(baseline.fill.transparency or 0)) > 0.001:
                issues.append("fill transparency")
        except (AttributeError, TypeError, ValueError):
            pass
        try:
            _actual_width = round(shape.line.width.pt, 2)
        except (AttributeError, TypeError, ValueError):
            issues.append("line width")
    if kind in {"line", "arrow"}:
        try:
            _actual_width = round(shape.line.width.pt, 2)
        except (AttributeError, TypeError, ValueError):
            issues.append("line width")
    if _fill_alpha_signature(shape) != _fill_alpha_signature(baseline):
        issues.append("fill transparency")
    if kind in {"shape", "line", "arrow"} and _line_alpha_signature(shape) != _line_alpha_signature(baseline):
        issues.append("line transparency")
    if kind in {"text", "shape"} and getattr(shape, "has_text_frame", False) and shape.text_frame.text:
        try:
            if _paragraph_alignment_signatures(shape) != _paragraph_alignment_signatures(baseline):
                issues.append("text alignment")
            if _run_property_signatures(shape, "bold") != _run_property_signatures(baseline, "bold"):
                issues.append("bold formatting")
            if _run_property_signatures(shape, "name") != _run_property_signatures(baseline, "name"):
                issues.append("font family")
            for property_name in ("italic", "underline"):
                if _run_property_signatures(shape, property_name) != _run_property_signatures(baseline, property_name):
                    issues.append(f"{property_name} formatting")
            if _run_color_alpha_signatures(shape) != _run_color_alpha_signatures(baseline):
                issues.append("text color transparency")
            if _run_decoration_signatures(shape) != _run_decoration_signatures(baseline):
                issues.append("run decoration or effect")
            frame = shape.text_frame
            if frame.vertical_anchor != baseline.text_frame.vertical_anchor:
                issues.append("vertical alignment")
        except (AttributeError, ValueError):
            issues.append("text formatting")
    try:
        drawing = f"{{{freeform_pptx.NS_A}}}"
        current_line = shape._element.spPr.ln
        baseline_line = baseline._element.spPr.ln
        ignored = {drawing + "solidFill", drawing + "noFill", drawing + "gradFill"}
        current_style_node = deepcopy(current_line)
        baseline_style_node = deepcopy(baseline_line)
        current_style_node.attrib.pop("w", None)
        baseline_style_node.attrib.pop("w", None)
        for style_node in (current_style_node, baseline_style_node):
            for child in list(style_node):
                if child.tag in ignored:
                    style_node.remove(child)
        current_style = etree.tostring(current_style_node, method="c14n", exclusive=True)
        baseline_style = etree.tostring(baseline_style_node, method="c14n", exclusive=True)
        if current_style != baseline_style:
            issues.append("line style")
    except (AttributeError, TypeError):
        pass
    if _shape_effect_signature(shape) != _shape_effect_signature(baseline):
        issues.append("shape effects")
    # PowerPoint may remove all runs when a user clears a text element. With no
    # visible text, paragraph/run formatting has no rendered effect to preserve.
    if (kind in {"text", "shape"} and getattr(shape, "has_text_frame", False)
            and shape.text_frame.text
            and _normalized_text_style_signatures(shape) != _normalized_text_style_signatures(baseline)):
        issues.append("unsupported paragraph or run style property")
    shape_kind_changed = shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and baseline.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and shape.auto_shape_type != baseline.auto_shape_type
    if _normalized_style_xml(shape) != _normalized_style_xml(baseline) and not shape_kind_changed:
        issues.append("unsupported text or shape style property")
    if kind == "image" and _image_content_changed(shape, baseline):
        issues.append("image contents or crop")
    return list(dict.fromkeys(issues))


def _alpha_signature(color_node) -> tuple[str, ...]:
    if color_node is None:
        return ()
    return tuple(_xml(child) for child in color_node if child.tag.rsplit("}", 1)[-1].lower().startswith("alpha"))


def _xml(node) -> str:
    return etree.tostring(node, encoding="unicode")


def _normalized_style_xml(shape) -> bytes:
    """Compare shape formatting outside text runs and paragraphs."""
    node = deepcopy(shape._element)
    for tx_body in list(node.iter(f"{{{freeform_pptx.NS_P}}}txBody")):
        for child in list(tx_body):
            if child.tag == f"{{{freeform_pptx.NS_A}}}p":
                tx_body.remove(child)
    for child in node.iter():
        local_name = child.tag.rsplit("}", 1)[-1] if isinstance(child.tag, str) else ""
        if local_name in {"prstGeom", "custGeom"}:
            child.getparent().remove(child)
        elif local_name == "ln":
            child.attrib.pop("w", None)
        elif local_name == "off":
            child.attrib.pop("x", None)
            child.attrib.pop("y", None)
        elif local_name == "ext":
            child.attrib.pop("cx", None)
            child.attrib.pop("cy", None)
        elif local_name == "blip":
            # Relationship IDs are package-local references. PowerPoint may
            # renumber them on save even when the referenced image is unchanged;
            # image bytes and crop are checked independently by the importer.
            child.attrib.pop("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", None)
        elif local_name == "t":
            child.text = None
            child.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
        elif local_name in {"solidFill", "noFill"}:
            child.getparent().remove(child)
        elif local_name in {"rPr", "defRPr", "endParaRPr"}:
            child.attrib.pop("sz", None)
        elif local_name == "cNvPr":
            child.attrib.pop("id", None)
        elif (local_name == "creationId"
              and child.tag.startswith("{http://schemas.microsoft.com/office/drawing/2014/main}")):
            extension = child.getparent()
            extension_list = extension.getparent() if extension is not None else None
            non_visual_properties = extension_list.getparent() if extension_list is not None else None
            if (extension is not None and extension.tag.rsplit("}", 1)[-1] == "ext"
                    and extension_list is not None and extension_list.tag.rsplit("}", 1)[-1] == "extLst"
                    and non_visual_properties is not None and non_visual_properties.tag.rsplit("}", 1)[-1] == "cNvPr"):
                extension.remove(child)
                if not len(extension):
                    extension_list.remove(extension)
                    if not len(extension_list):
                        non_visual_properties.remove(extension_list)
        elif local_name == "picLocks":
            # PowerPoint changes this editing preference when an image is resized
            # with aspect-ratio locking disabled; QMD already stores independent w/h.
            child.attrib.pop("noChangeAspect", None)
    return etree.tostring(node, method="c14n", exclusive=True)


def _collapse_signatures(values: list[Any]) -> tuple[Any, ...]:
    """Ignore repeated adjacent styles added only to accommodate edited text."""
    collapsed: list[Any] = []
    for value in values:
        if not collapsed or collapsed[-1] != value:
            collapsed.append(value)
    return tuple(collapsed)


def _normalized_style_node(node) -> bytes:
    normalized = deepcopy(node)
    for child in normalized.iter():
        local_name = child.tag.rsplit("}", 1)[-1] if isinstance(child.tag, str) else ""
        if local_name in {"rPr", "defRPr", "endParaRPr"}:
            child.attrib.pop("sz", None)
            child.attrib.pop("lang", None)
        elif local_name == "srgbClr":
            child.attrib.pop("val", None)
    return etree.tostring(normalized, method="c14n", exclusive=True)


def _normalized_text_style_signatures(shape) -> tuple[tuple[bytes, ...], ...]:
    """Compare paragraph and run styles in order, independent of their text boundaries."""
    paragraph_styles: list[bytes] = []
    run_styles: list[bytes] = []
    break_styles: list[bytes] = []
    end_styles: list[bytes] = []
    try:
        for paragraph in shape.text_frame.paragraphs:
            ppr = paragraph._p.find(f"{{{freeform_pptx.NS_A}}}pPr")
            paragraph_styles.append(_normalized_style_node(ppr) if ppr is not None else b"")
            paragraph_run_styles: list[bytes] = []
            for run in paragraph.runs:
                rpr = run._r.rPr
                signature = _normalized_style_node(rpr) if rpr is not None else b""
                run_styles.append(signature)
                paragraph_run_styles.append(signature)
            for line_break in paragraph._p.findall(f"{{{freeform_pptx.NS_A}}}br"):
                rpr = line_break.find(f"{{{freeform_pptx.NS_A}}}rPr")
                if rpr is None:
                    continue
                signature = _normalized_style_node(rpr)
                if signature not in paragraph_run_styles and not _is_default_break_style(rpr):
                    break_styles.append(signature)
            end_rpr = paragraph._p.find(f"{{{freeform_pptx.NS_A}}}endParaRPr")
            if end_rpr is not None:
                signature = _normalized_style_node(end_rpr)
                if end_rpr.attrib or len(end_rpr):
                    equivalent_end = deepcopy(end_rpr)
                    equivalent_end.tag = f"{{{freeform_pptx.NS_A}}}rPr"
                    run_equivalent_signature = _normalized_style_node(equivalent_end)
                    if not paragraph_run_styles or run_equivalent_signature != paragraph_run_styles[-1]:
                        end_styles.append(signature)
    except (AttributeError, TypeError):
        return ((b"unreadable",), (), (), ())
    return (
        _collapse_signatures(paragraph_styles),
        _collapse_signatures(run_styles),
        _collapse_signatures(break_styles),
        _collapse_signatures(end_styles),
    )


def _is_default_break_style(rpr) -> bool:
    """Treat absent and empty a:br run properties as ordinary text-only breaks."""
    return not rpr.attrib and len(rpr) == 0


def _fill_alpha_signature(shape) -> tuple[str, ...]:
    try:
        fill = shape._element.spPr.find(f"{{{freeform_pptx.NS_A}}}solidFill")
        color = next(iter(fill), None) if fill is not None else None
        return _alpha_signature(color)
    except (AttributeError, TypeError):
        return ()


def _line_alpha_signature(shape) -> tuple[str, ...]:
    try:
        line = shape._element.spPr.find(f"{{{freeform_pptx.NS_A}}}ln")
        fill = line.find(f"{{{freeform_pptx.NS_A}}}solidFill") if line is not None else None
        color = next(iter(fill), None) if fill is not None else None
        return _alpha_signature(color)
    except (AttributeError, TypeError):
        return ()


def _run_decoration_signatures(shape) -> tuple[tuple[Any, ...], ...]:
    signatures = []
    try:
        for paragraph_index, paragraph in enumerate(shape.text_frame.paragraphs):
            for run_index, run in enumerate(paragraph.runs):
                if not run.text:
                    continue
                rpr = run._r.rPr
                if rpr is None:
                    signatures.append((None, ()))
                    continue
                strike = rpr.get("strike")
                effects = tuple(
                    _xml(child) for child in rpr
                    if child.tag.rsplit("}", 1)[-1] in {"effectLst", "effectDag", "highlight", "hlinkClick", "hlinkMouseOver", "uFill"}
                )
                signatures.append((strike, effects))
    except (AttributeError, TypeError):
        return (("unreadable", ()),)
    return _collapse_signatures(signatures)


def _paragraph_alignment_signatures(shape) -> tuple[tuple[Any, ...], ...]:
    try:
        alignments = {PP_ALIGN.LEFT: "left", PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right"}
        return _collapse_signatures([
            alignments.get(paragraph.alignment, "unknown")
            for index, paragraph in enumerate(shape.text_frame.paragraphs)
            if paragraph.text
        ])
    except (AttributeError, TypeError):
        return ("unreadable",)


def _run_property_signatures(shape, property_name: str) -> tuple[tuple[Any, ...], ...]:
    """Keep unsupported formatting associated with its paragraph and run position."""
    try:
        return _collapse_signatures([
            getattr(run.font, property_name)
            for paragraph_index, paragraph in enumerate(shape.text_frame.paragraphs)
            for run_index, run in enumerate(paragraph.runs)
            if run.text
        ])
    except (AttributeError, TypeError, ValueError):
        return ("unreadable",)


def _run_color_alpha_signatures(shape) -> tuple[tuple[Any, ...], ...]:
    signatures = []
    try:
        for paragraph_index, paragraph in enumerate(shape.text_frame.paragraphs):
            for run_index, run in enumerate(paragraph.runs):
                if not run.text:
                    continue
                rpr = run._r.rPr
                fill_signatures = []
                if rpr is not None:
                    for fill in rpr:
                        fill_kind = fill.tag.rsplit("}", 1)[-1]
                        if fill_kind not in {"solidFill", "gradFill", "uFill"}:
                            continue
                        alpha = tuple(
                            _xml(node) for node in fill.iter()
                            if node.tag.rsplit("}", 1)[-1].lower().startswith("alpha")
                        )
                        if alpha:
                            fill_signatures.append((fill_kind, alpha))
                signatures.append(tuple(fill_signatures))
    except (AttributeError, TypeError):
        return ((("unreadable", ()),),)
    return _collapse_signatures(signatures)


def _shape_effect_signature(shape) -> tuple[str, ...]:
    try:
        effect_lst = shape._element.spPr.find(f"{{{freeform_pptx.NS_A}}}effectLst")
        effect_dag = shape._element.spPr.find(f"{{{freeform_pptx.NS_A}}}effectDag")
        return tuple(_xml(node) for node in (effect_lst, effect_dag) if node is not None)
    except (AttributeError, TypeError):
        return ()


def _patch_block(block: str, updates: dict[str, dict[str, Any]]) -> str:
    """Patch only YAML scalar values belonging to updated element mappings."""
    root = yaml.compose(block)
    if not isinstance(root, yaml.SequenceNode):
        raise ValueError("slide-elements block must be a YAML array")
    replacements: list[tuple[int, int, str]] = []
    additions: list[tuple[int, str]] = []
    for node in root.value:
        if not isinstance(node, yaml.MappingNode):
            continue
        pairs: dict[str, tuple[yaml.Node, yaml.Node]] = {}
        for key_node, value_node in node.value:
            if isinstance(key_node, yaml.ScalarNode):
                pairs[key_node.value] = (key_node, value_node)
        element_pair = pairs.get("id")
        element_id = element_pair[1].value if element_pair and isinstance(element_pair[1], yaml.ScalarNode) else None
        changes = updates.get(element_id or "")
        if not changes:
            continue
        missing: dict[str, Any] = {}
        for key, value in changes.items():
            if key in pairs:
                value_node = pairs[key][1]
                replacements.append((value_node.start_mark.index, value_node.end_mark.index, _yaml_value(value)))
            else:
                missing[key] = value
        if missing:
            key_indent = pairs["id"][0].start_mark.column if "id" in pairs else node.start_mark.column + 2
            line_start = block.rfind("\n", 0, node.end_mark.index) + 1
            insert_at = line_start
            eol = "\r\n" if "\r\n" in block else "\n"
            additions.append((insert_at, "".join(" " * key_indent + f"{key}: {_yaml_value(value)}" + eol for key, value in missing.items())))
    operations: list[tuple[int, int, str]] = [(start, end, replacement) for start, end, replacement in replacements]
    operations.extend((offset, offset, addition) for offset, addition in additions)
    for start, end, replacement in sorted(operations, key=lambda item: (item[0], item[1]), reverse=True):
        block = block[:start] + replacement + block[end:]
    return block


def _replace_heading_title(body: str, slide_level: int, slide_id: str, title: str) -> str:
    lines = body.splitlines(keepends=True)
    for index, line in enumerate(lines):
        bare = line.rstrip("\r\n")
        match = re.match(rf"^(#{{{slide_level}}})\s+(.*?)(\s+\{{[^{{}}]*\}})?\s*#*\s*$", bare)
        if not match:
            continue
        attrs = match.group(3) or ""
        if slide_id not in attrs:
            continue
        suffix = "\r\n" if line.endswith("\r\n") else "\n" if line.endswith("\n") else ""
        lines[index] = f"{match.group(1)} {title}{attrs}{suffix}"
        break
    return "".join(lines)


def _manual_element_record(shape, element_id: str, qmd_dir: Path) -> dict[str, Any] | None:
    if abs(float(getattr(shape, "rotation", 0) or 0)) > 0.01:
        return None
    base = {"id": element_id, "x": round(shape.left / EMU_PER_CM, 3), "y": round(shape.top / EMU_PER_CM, 3),
            "w": round(shape.width / EMU_PER_CM, 3), "h": round(shape.height / EMU_PER_CM, 3)}
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        rect = shape._element.blipFill.find(f"{{{freeform_pptx.NS_A}}}srcRect")
        picture_line, picture_line_issue = _line_color(shape)
        if ((rect is not None and any(int(value) != 0 for value in rect.attrib.values()))
                or _image_effect_signature(shape) or _shape_effect_signature(shape)
                or picture_line_issue or picture_line not in (None, "none")):
            return None
        blob = shape.image.blob
        ext = shape.image.ext
        full_digest = hashlib.sha256(blob).hexdigest()
        digest_length = 8
        image_dir = _safe_deck_child(qmd_dir, "images")
        image_dir.mkdir(parents=True, exist_ok=True)
        image_dir = _safe_deck_child(qmd_dir, "images")
        filename = f"manual-{full_digest[:digest_length]}.{ext}"
        destination = image_dir / filename
        while destination.exists() and destination.read_bytes() != blob and digest_length < len(full_digest):
            digest_length = min(len(full_digest), digest_length + 4)
            filename = f"manual-{full_digest[:digest_length]}.{ext}"
            destination = image_dir / filename
        if destination.exists() and destination.read_bytes() != blob:
            return None
        if not destination.exists():
            destination.write_bytes(blob)
        return {**base, "type": "image", "src": filename}
    if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
        enum_value = str(shape.auto_shape_type).lower()
        shape_name = next((value for marker, value in (("rounded_rectangle", "round_rect"), ("rectangle", "rectangle"), ("oval", "ellipse")) if marker in enum_value), None)
        if not shape_name:
            return None
        fill, fill_issue = _fill_color(shape)
        line, line_issue = _line_color(shape)
        if fill_issue or line_issue or _shape_effect_signature(shape):
            return None
        line_width = round(float(shape.line.width.pt), 2)
        text_props: dict[str, Any] = {}
        if shape.text_frame.text:
            text_color, text_color_issue = _uniform_text_color(shape)
            text_size, text_size_issue = _uniform_font_size(shape)
            if text_color_issue == "text color is not a direct RGB value":
                text_color_issue = None
            if text_size_issue == "font size is inherited or unspecified":
                text_size_issue = None
            paragraphs = shape.text_frame.paragraphs
            bold_values = {bool(run.font.bold) for paragraph in paragraphs for run in paragraph.runs if run.text}
            alignments = {paragraph.alignment for paragraph in paragraphs}
            if (text_color_issue or text_size_issue or len(bold_values) > 1 or len(alignments) > 1
                    or _manual_text_style_unsupported(shape)
                    or any(paragraph._p.pPr is not None and any(
                        node.tag.rsplit("}", 1)[-1] in {"buChar", "buAutoNum"} for node in paragraph._p.pPr)
                        for paragraph in paragraphs)):
                return None
            if text_color is not None:
                text_props["color"] = text_color
            if text_size is not None:
                text_props["font_size"] = text_size
            if bold_values == {True}:
                text_props["bold"] = True
            if alignments:
                align = next(iter(alignments))
                if align == PP_ALIGN.CENTER:
                    text_props["align"] = "center"
                elif align == PP_ALIGN.RIGHT:
                    text_props["align"] = "right"
                elif align not in (None, PP_ALIGN.LEFT):
                    return None
        return {**base, "type": "shape", "shape": shape_name, "fill": fill, "line_color": line,
                **({"line_width": line_width} if line_width > 0 else {}),
                **({"text": shape.text_frame.text} if shape.text_frame.text else {}), **text_props}
    if shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
        text = shape.text_frame.text
        color, color_issue = _uniform_text_color(shape)
        size, size_issue = _uniform_font_size(shape)
        if color_issue == "text color is not a direct RGB value":
            color_issue = None
        if size_issue == "font size is inherited or unspecified":
            size_issue = None
        if color_issue or size_issue or _shape_effect_signature(shape) or _manual_text_style_unsupported(shape):
            return None
        fill, fill_issue = _fill_color(shape)
        line, line_issue = _line_color(shape)
        if shape.fill.type == MSO_FILL.BACKGROUND:
            fill, fill_issue = None, None
        if fill_issue or line_issue or fill not in (None, "none") or line not in (None, "none"):
            return None
        paragraphs = shape.text_frame.paragraphs
        if any(paragraph._p.pPr is not None and any(
                node.tag.rsplit("}", 1)[-1] in {"buChar", "buAutoNum"} for node in paragraph._p.pPr)
               for paragraph in paragraphs):
            return None
        bold_values = {bool(run.font.bold) for paragraph in paragraphs for run in paragraph.runs if run.text}
        if len(bold_values) > 1:
            return None
        if _manual_text_style_unsupported(shape):
            return None
        alignments = {paragraph.alignment for paragraph in paragraphs}
        if len(alignments) > 1:
            return None
        record = {**base, "type": "text", "text": text}
        if color is not None and not color_issue:
            record["color"] = color
        if size is not None and not size_issue:
            record["font_size"] = size
        if bold_values == {True}:
            record["bold"] = True
        if alignments:
            align = next(iter(alignments))
            if align == PP_ALIGN.CENTER:
                record["align"] = "center"
            elif align == PP_ALIGN.RIGHT:
                record["align"] = "right"
            elif align not in (None, PP_ALIGN.LEFT):
                return None
        return record
    return None


def _safe_deck_child(deck_dir: Path, relative_path: str | Path) -> Path:
    """Resolve a deck-local path and reject symlinks/junctions that escape the deck."""
    root = Path(deck_dir).resolve()
    candidate = (root / relative_path).resolve()
    try:
        candidate.relative_to(root)
    except ValueError as exc:
        raise ValueError(f"deck-local write path escapes deck directory: {relative_path}") from exc
    return candidate


def import_edits(pptx_path: Path, qmd_path: Path) -> dict[str, Any]:
    """Apply supported edits from a saved PPTX; keep unsupported QMD content intact."""
    pptx_path, qmd_path = Path(pptx_path), Path(qmd_path)
    raw = qmd_path.read_bytes()
    text = raw.decode("utf-8-sig")
    metadata, body = freeform_pptx._front_matter(text)
    if metadata.get(freeform_pptx.FORMAT_MARKER) != freeform_pptx.FORMAT_VERSION:
        raise ValueError("QMD is not marked as freeform-v1")
    fmt = metadata.get("format")
    pptx_format = fmt.get("pptx") if isinstance(fmt, dict) else None
    slide_level = pptx_format.get("slide-level", 2) if isinstance(pptx_format, dict) else 2
    if not isinstance(slide_level, int) or isinstance(slide_level, bool) or not 1 <= slide_level <= 6:
        raise ValueError("format.pptx.slide-level must be an integer from 1 to 6")

    ranges = _slide_elements_ranges(body, slide_level)
    qmd_slides = freeform_pptx._split_slides(body, slide_level)
    qmd_slide_ids = [slide.get("slide_id") for slide in qmd_slides]
    elements_by_slide: dict[str, dict[str, Any]] = {}
    for slide_id, _start, _end, block in ranges:
        if not slide_id:
            continue
        records = _records(block)
        per_slide: dict[str, Any] = {}
        for record in records:
            element_id = record.get("id")
            if isinstance(element_id, str):
                if element_id in per_slide:
                    raise ValueError(f"duplicate freeform element id {element_id!r} on slide {slide_id}")
                per_slide[element_id] = record
        elements_by_slide[slide_id] = per_slide

    if any(not slide_id for slide_id in qmd_slide_ids):
        raise ValueError("freeform slides need stable slide-id attributes; render once to assign them before import")

    with tempfile.TemporaryDirectory(prefix="mdst-freeform-baseline-") as temp_name:
        baseline_path = Path(temp_name) / "baseline.pptx"
        freeform_pptx.generate(baseline_path, qmd_path, apply_preserved=False)
        baseline_prs = Presentation(str(baseline_path))
        baseline_shapes = {
            (slide.name, shape.name): shape
            for slide in baseline_prs.slides
            for shape in slide.shapes
            if shape.name.startswith(ELEMENT_PREFIX)
        }
        baseline_body_shape_counts = {
            slide.name: sum(1 for shape in slide.shapes if shape.name == "mdst-freeform-body")
            for slide in baseline_prs.slides
        }
        baseline_title_shapes = {
            slide.name: next((shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3)), None)
            for slide in baseline_prs.slides
        }
        baseline_titles = {slide_id: shape.text if shape is not None else "" for slide_id, shape in baseline_title_shapes.items()}

    prs = Presentation(str(pptx_path))
    pptx_slide_ids = [slide.name for slide in prs.slides]
    warnings: list[str] = []
    preserved_elements: list[dict[str, Any]] = []
    manifest_path = qmd_path.parent / "deck.preserved.yaml"
    if manifest_path.exists():
        try:
            manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8"))
        except (OSError, yaml.YAMLError) as exc:
            raise ValueError(f"Preservation manifest is unreadable; manual PPTX retained: {exc}") from exc
        if not isinstance(manifest, dict) or manifest.get("schema_version") != 1:
            raise ValueError("Preservation manifest has an unsupported schema; manual PPTX retained")
    else:
        manifest = {"schema_version": 1, "entries": [], "mappings": []}
    manifest.setdefault("entries", [])
    manifest.setdefault("mappings", [])
    if not isinstance(manifest["entries"], list) or not isinstance(manifest["mappings"], list):
        raise ValueError("Preservation manifest entries/mappings must be lists; manual PPTX retained")
    preserved_added_ids = {(entry.get("slide_id"), entry.get("element_id")) for entry in manifest["entries"] if entry.get("kind") == "added"}
    snapshot_hash = hashlib.sha256(pptx_path.read_bytes()).hexdigest()
    snapshot_rel = f"preserved/source-{snapshot_hash[:16]}.pptx"
    snapshot_path = _safe_deck_child(qmd_path.parent, snapshot_rel)
    title_text_updates: dict[str, str] = {}
    duplicate_new_records: dict[str, dict[str, dict[str, Any]]] = {}
    manifest_modified = False
    manifest_slide_ids = {slide.name for slide in prs.slides}
    duplicate_slide_ids_at_import = {slide_id for slide_id in manifest_slide_ids if pptx_slide_ids.count(slide_id) > 1}
    retained_entries = []
    for entry in manifest["entries"]:
        if entry.get("kind") != "added" or entry.get("slide_id") in duplicate_slide_ids_at_import:
            retained_entries.append(entry)
            continue
        slide = next((candidate for candidate in prs.slides if candidate.name == entry.get("slide_id")), None)
        if slide is None:
            retained_entries.append(entry)
            continue
        source_name = str(entry.get("shape_name", ""))
        source_occurrence = int(entry.get("occurrence", 0))
        source_matches = [candidate for candidate in slide.shapes if candidate.name == source_name]
        canonical_name = f"{ELEMENT_PREFIX}{entry.get('element_id')}"
        entry_mapping = next((mapping for mapping in manifest["mappings"]
            if mapping.get("slide_id") == entry.get("slide_id")
            and str(mapping.get("element_id")) == str(entry.get("element_id"))), None)
        mapped_fingerprint = entry_mapping.get("fingerprint") if entry_mapping else None
        fingerprint_matches = []
        for candidate in source_matches:
            payload = "|".join((candidate.name, str(candidate.left), str(candidate.top), str(candidate.width),
                                str(candidate.height), getattr(candidate, "text", "")))
            if hashlib.sha256(payload.encode("utf-8")).hexdigest() == mapped_fingerprint:
                fingerprint_matches.append(candidate)
        fingerprint_collision = len(fingerprint_matches) > 1
        if fingerprint_collision and source_occurrence < len(source_matches):
            matched_shape = source_matches[source_occurrence]
        elif fingerprint_matches:
            matched_shape = fingerprint_matches[0]
        else:
            matched_shape = (source_matches[source_occurrence] if source_occurrence < len(source_matches) else
                next((candidate for candidate in slide.shapes if candidate.name == canonical_name), None))
        if matched_shape is not None:
            origin_uncertain = bool(entry.get("origin_uncertain", False))
            if fingerprint_collision or (len(source_matches) > 1 and not fingerprint_matches):
                origin_uncertain = True
            if not snapshot_path.exists():
                _safe_deck_child(qmd_path.parent, "preserved").mkdir(parents=True, exist_ok=True)
                snapshot_path = _safe_deck_child(qmd_path.parent, snapshot_rel)
                shutil.copy2(pptx_path, snapshot_path)
                manifest_modified = True
            if entry.get("snapshot") != snapshot_rel:
                entry["snapshot"] = snapshot_rel
                manifest_modified = True
            entry["shape_name"] = matched_shape.name
            entry["occurrence"] = sum(1 for candidate in list(slide.shapes)[:list(slide.shapes).index(matched_shape)] if candidate.name == matched_shape.name)
            entry["z_index"] = list(slide.shapes).index(matched_shape)
            entry["text"] = getattr(matched_shape, "text", "")
            entry["origin_uncertain"] = origin_uncertain
            if entry_mapping is not None:
                payload = "|".join((matched_shape.name, str(matched_shape.left), str(matched_shape.top),
                                    str(matched_shape.width), str(matched_shape.height), getattr(matched_shape, "text", "")))
                entry_mapping["source_shape_name"] = matched_shape.name
                entry_mapping["occurrence"] = entry["occurrence"]
                entry_mapping["fingerprint"] = hashlib.sha256(payload.encode("utf-8")).hexdigest()
                entry_mapping["origin_uncertain"] = origin_uncertain
                manifest_modified = True
            retained_entries.append(entry)
            continue
        manifest.setdefault("deleted_elements", []).append({"slide_id": entry.get("slide_id"), "element_id": entry.get("element_id")})
        warnings.append(f"DELETED: slide {entry.get('slide_id')} preserved addition {entry.get('element_id')} was removed")
        manifest_modified = True
    manifest["entries"] = retained_entries
    preserved_added_ids = {(entry.get("slide_id"), entry.get("element_id")) for entry in retained_entries if entry.get("kind") == "added"}
    new_duplicated_elements: list[dict[str, str]] = []
    slide_order_changed = pptx_slide_ids != qmd_slide_ids
    unchanged_mapped_manual_ids: set[tuple[str, str]] = set()
    duplicate_slide_ids = {slide_id for slide_id in pptx_slide_ids if pptx_slide_ids.count(slide_id) > 1}
    for slide_id in sorted(duplicate_slide_ids):
        warnings.append(f"STRUCTURE: duplicate PPTX slide-id/name {slide_id!r}; all slides with this name and their elements were skipped as ambiguous")
    for slide in prs.slides:
        title = next((shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3)), None)
        if title is None and not slide_order_changed:
            title_entry = next((entry for entry in manifest["entries"]
                if entry.get("slide_id") == slide.name and entry.get("element_id") == "__title__"), None)
            if title_entry is not None:
                manifest["entries"] = [entry for entry in manifest["entries"] if entry is not title_entry]
                manifest.setdefault("deleted_elements", []).append({"slide_id": slide.name, "element_id": "__title__"})
                manifest_modified = True
                warnings.append(f"DELETED: slide {slide.name} preserved title was removed")
        expected_title = baseline_titles.get(slide.name)
        if title is not None and expected_title is not None and title.text != expected_title:
            if slide_order_changed:
                warnings.append(f"UNREPRESENTABLE: slide {slide.name}: title placeholder edit skipped because slide order/identity changed")
            else:
                title_text_updates[slide.name] = title.text
        if slide_order_changed:
            continue
        baseline_title = baseline_title_shapes.get(slide.name)
        if title is not None and baseline_title is not None and _normalized_text_style_signatures(title) != _normalized_text_style_signatures(baseline_title):
            reasons = ["title text styling"]
            preserved_elements.append({"page": pptx_slide_ids.index(slide.name) + 1, "slide_id": slide.name,
                "element_id": "__title__", "kind": "title", "reasons": reasons, "origin_uncertain": False})
            if not snapshot_path.exists():
                _safe_deck_child(qmd_path.parent, "preserved").mkdir(parents=True, exist_ok=True)
                snapshot_path = _safe_deck_child(qmd_path.parent, snapshot_rel)
                shutil.copy2(pptx_path, snapshot_path)
            title_name = title.name
            manifest["entries"] = [entry for entry in manifest["entries"] if not (entry.get("slide_id") == slide.name and entry.get("element_id") == "__title__")]
            title_shapes = list(slide.shapes)
            title_position = title_shapes.index(title)
            manifest["entries"].append({"slide_id": slide.name, "element_id": "__title__", "kind": "title", "reasons": reasons,
                "z_index": list(slide.shapes).index(title), "shape_name": title_name,
                "occurrence": sum(1 for candidate in title_shapes[:title_position] if candidate.name == title_name),
                "snapshot": snapshot_rel, "text": title.text, "origin_uncertain": False})
            warnings.append(f"PRESERVED: slide {slide.name} element __title__: title text styling")
    if len(prs.slides) != len(qmd_slides):
        warnings.append(f"STRUCTURE: slide count changed from {len(qmd_slides)} to {len(prs.slides)}; added or deleted slides remain outside QMD")
    if pptx_slide_ids != qmd_slide_ids:
        warnings.append("STRUCTURE: slide IDs are missing, added, or reordered; import is limited to slides whose IDs still match")
    recovery_snapshot = None
    if any(warning.startswith("STRUCTURE:") for warning in warnings):
        backup_rel = f"preserved/pre-update-{snapshot_hash[:8]}.pptx"
        backup_path = _safe_deck_child(qmd_path.parent, backup_rel)
        backup_path.parent.mkdir(parents=True, exist_ok=True)
        backup_path = _safe_deck_child(qmd_path.parent, backup_rel)
        if backup_path.exists() and hashlib.sha256(backup_path.read_bytes()).hexdigest() != snapshot_hash:
            backup_rel = f"preserved/pre-update-{snapshot_hash[:16]}.pptx"
            backup_path = _safe_deck_child(qmd_path.parent, backup_rel)
            if backup_path.exists() and hashlib.sha256(backup_path.read_bytes()).hexdigest() != snapshot_hash:
                raise ValueError("manual PPTX recovery snapshot name collision; import stopped without accepting the PPTX hash")
        if not backup_path.exists():
            shutil.copy2(pptx_path, backup_path)
        recovery_snapshot = backup_rel
        warnings.append(f"STRUCTURE: manual PPTX recovery copy saved to {recovery_snapshot}")

    by_slide_updates: dict[str, dict[str, dict[str, Any]]] = {}
    shape_z_orders: dict[str, dict[str, int]] = {}
    matched: set[tuple[str, str]] = set()
    duplicate_aliases: dict[tuple[str, str], str] = {}
    for index, slide in enumerate(prs.slides, 1):
        slide_id = slide.name
        if slide_id in duplicate_slide_ids:
            continue
        expected = elements_by_slide.get(slide_id)
        if expected is None:
            warnings.append(f"slide {index}: unknown or missing slide-id {slide_id!r}; skipped")
            continue
        actual: dict[str, Any] = {}
        duplicate_element_ids: set[str] = set()
        duplicate_shapes: dict[str, list[Any]] = {}
        unmanaged_shapes: list[Any] = []
        body_named_shapes = [shape for shape in slide.shapes if shape.name == "mdst-freeform-body"]
        body_is_expected = "body" in expected
        ambiguous_body = body_is_expected and (
            len(body_named_shapes) > 1
            or baseline_body_shape_counts.get(slide_id, 0) > 1
        )
        if ambiguous_body:
            baseline_body_count = baseline_body_shape_counts.get(slide_id, 0)
            warnings.append(
                f"AMBIGUOUS: slide {slide_id}: {len(body_named_shapes)} current and "
                f"{baseline_body_count} baseline shapes are named "
                "'mdst-freeform-body' while QMD contains element 'body'; the element was left unchanged"
            )
        for shape in slide.shapes:
            if shape.name == "mdst-freeform-body":
                if body_is_expected and not ambiguous_body and len(body_named_shapes) == 1:
                    actual["body"] = shape
                continue
            if shape.name.startswith(ELEMENT_PREFIX):
                element_id = shape.name[len(ELEMENT_PREFIX):]
                if element_id not in expected and (slide_id, element_id) in preserved_added_ids:
                    continue
                if element_id in actual:
                    warnings.append(f"STRUCTURE: slide {slide_id}: duplicate shape ID {element_id!r}; retaining the first z-order shape as the original")
                    duplicate_shapes.setdefault(element_id, []).append(shape)
                    duplicate_element_ids.add(element_id)
                    continue
                if element_id in duplicate_element_ids:
                    duplicate_shapes.setdefault(element_id, []).append(shape)
                    continue
                actual[element_id] = shape
            elif shape.is_placeholder or shape.name in {"mdst-freeform-body", "body"}:
                continue
            else:
                unmanaged_shapes.append(shape)
        # Duplicate copies retain their independent visuals and receive stable
        # QMD IDs. Existing mappings are reused on a repeated import.
        for origin_id, shapes in duplicate_shapes.items():
            if origin_id not in expected or not shapes:
                continue
            for duplicate in shapes:
                occurrence = sum(1 for candidate in list(slide.shapes)[:list(slide.shapes).index(duplicate)] if candidate.name == duplicate.name)
                fingerprint_payload = "|".join((duplicate.name, str(duplicate.left), str(duplicate.top),
                    str(duplicate.width), str(duplicate.height), getattr(duplicate, "text", "")))
                fingerprint = hashlib.sha256(fingerprint_payload.encode("utf-8")).hexdigest()
                mapping_candidates = [mapping for mapping in manifest["mappings"]
                    if mapping.get("slide_id") == slide_id and mapping.get("source_shape_name") == duplicate.name
                    and mapping.get("element_id") not in actual]
                existing_mapping = next((mapping for mapping in mapping_candidates
                    if mapping.get("fingerprint") == fingerprint), None)
                if existing_mapping is None:
                    existing_mapping = next((mapping for mapping in mapping_candidates
                        if mapping.get("occurrence", occurrence) == occurrence), None)
                if existing_mapping:
                    copy_id = str(existing_mapping["element_id"])
                    existing_mapping["fingerprint"] = fingerprint
                    origin_uncertain = bool(existing_mapping.get("origin_uncertain", False))
                else:
                    base = f"{origin_id}-copy"
                    copy_id = base
                    suffix = 2
                    while copy_id in expected or copy_id in actual:
                        copy_id = f"{base}{suffix}"
                        suffix += 1
                    manifest["mappings"].append({"slide_id": slide_id, "source_shape_name": duplicate.name,
                        "element_id": copy_id, "fingerprint": fingerprint, "occurrence": occurrence,
                        "origin_uncertain": True})
                    origin_uncertain = True
                    manifest_modified = True
                new_duplicated_elements.append({"slide_id": slide_id, "source_element_id": origin_id,
                    "element_id": copy_id, "origin_uncertain": origin_uncertain})
                expected[copy_id] = deepcopy(expected[origin_id])
                expected[copy_id]["id"] = copy_id
                actual[copy_id] = duplicate
                duplicate_aliases[(slide_id, copy_id)] = origin_id
                duplicate_new_records.setdefault(slide_id, {})[copy_id] = deepcopy(expected[copy_id])
                warnings.append(f"DUPLICATED: slide {slide_id} element {origin_id} -> {copy_id}")
        used_manual_ids = {str(element_id) for element_id in expected} | {str(element_id) for element_id in actual}
        used_manual_ids.update(str(entry.get("element_id")) for entry in manifest["entries"] if entry.get("slide_id") == slide_id)
        used_manual_ids.update(str(mapping.get("element_id")) for mapping in manifest["mappings"] if mapping.get("slide_id") == slide_id)
        for shape in unmanaged_shapes:
            occurrence = sum(1 for candidate in list(slide.shapes)[:list(slide.shapes).index(shape)] if candidate.name == shape.name)
            fingerprint_payload = "|".join((shape.name, str(shape.left), str(shape.top), str(shape.width), str(shape.height), getattr(shape, "text", "")))
            fingerprint = hashlib.sha256(fingerprint_payload.encode("utf-8")).hexdigest()
            same_fingerprint_count = sum(1 for candidate in slide.shapes if candidate.name == shape.name
                and hashlib.sha256("|".join((candidate.name, str(candidate.left), str(candidate.top), str(candidate.width),
                    str(candidate.height), getattr(candidate, "text", ""))).encode("utf-8")).hexdigest() == fingerprint)
            origin_uncertain = same_fingerprint_count > 1
            mapping = next((item for item in manifest["mappings"] if item.get("slide_id") == slide_id
                and item.get("source_shape_name") == shape.name and item.get("occurrence", occurrence) == occurrence), None)
            if mapping and (mapping.get("element_id") in expected
                            or (slide_id, str(mapping.get("element_id"))) in preserved_added_ids):
                manual_id = mapping["element_id"]
                used_manual_ids.add(str(manual_id))
                if mapping.get("fingerprint") == fingerprint:
                    unchanged_mapped_manual_ids.add((slide_id, str(manual_id)))
                mapping["fingerprint"] = fingerprint
                mapping["origin_uncertain"] = origin_uncertain
                actual[manual_id] = shape
                continue
            number = 1
            while f"manual-{number}" in used_manual_ids:
                number += 1
            manual_id = f"manual-{number}"
            used_manual_ids.add(manual_id)
            manifest["mappings"].append({"slide_id": slide_id, "source_shape_name": shape.name,
                "element_id": manual_id, "fingerprint": fingerprint, "occurrence": occurrence,
                "origin_uncertain": origin_uncertain})
            manifest_modified = True
            record = _manual_element_record(shape, manual_id, qmd_path.parent)
            if record is None:
                if not snapshot_path.exists():
                    _safe_deck_child(qmd_path.parent, "preserved").mkdir(parents=True, exist_ok=True)
                    snapshot_path = _safe_deck_child(qmd_path.parent, snapshot_rel)
                    shutil.copy2(pptx_path, snapshot_path)
                manifest["entries"].append({"slide_id": slide_id, "element_id": manual_id, "kind": "added",
                    "reasons": ["addition cannot be represented in QMD"], "z_index": list(slide.shapes).index(shape),
                    "shape_name": shape.name, "occurrence": occurrence, "snapshot": snapshot_rel,
                    "text": getattr(shape, "text", ""), "origin_uncertain": origin_uncertain})
                preserved_elements.append({"page": index, "slide_id": slide_id, "element_id": manual_id,
                    "kind": "added", "reasons": ["addition cannot be represented in QMD"], "origin_uncertain": origin_uncertain})
                warnings.append(f"PRESERVED: slide {slide_id} element {manual_id}: addition cannot be represented in QMD")
            else:
                duplicate_new_records.setdefault(slide_id, {})[manual_id] = record
                expected[manual_id] = record
                actual[manual_id] = shape
                warnings.append(f"STRUCTURE / ADDED: slide {slide_id} element {manual_id} imported")
        shape_z_orders[slide_id] = {element_id: list(slide.shapes).index(shape) for element_id, shape in actual.items()}
        for element_id in expected.keys() - actual.keys():
            if element_id in duplicate_element_ids or (element_id == "body" and ambiguous_body):
                continue
            by_slide_updates.setdefault(slide_id, {}).setdefault("__delete__", {})[element_id] = True
        for element_id in actual.keys() - expected.keys():
            warnings.append(f"STRUCTURE: slide {slide_id}: added element {element_id!r} remains outside QMD")
        for element_id in expected.keys() & actual.keys():
            if element_id == "body" and ambiguous_body:
                continue
            if (slide_id, element_id) in unchanged_mapped_manual_ids:
                matched.add((slide_id, element_id))
                continue
            item = expected[element_id]
            shape = actual[element_id]
            if element_id in duplicate_new_records.get(slide_id, {}) and element_id.startswith("manual-"):
                continue
            baseline_id = duplicate_aliases.get((slide_id, element_id), element_id)
            baseline = baseline_shapes.get((slide_id, f"{ELEMENT_PREFIX}{baseline_id}"))
            matched.add((slide_id, element_id))
            if baseline is None:
                warnings.append(f"UNREPRESENTABLE: slide {slide_id} element {element_id}: no generated baseline shape; element was not imported")
                continue
            changes: dict[str, Any] = {}
            element_issues = _element_unsupported_edits(shape, item, baseline)
            values = {
                "x": round(shape.left / EMU_PER_CM, 3),
                "y": round(shape.top / EMU_PER_CM, 3),
                "w": round(shape.width / EMU_PER_CM, 3),
                "h": round(shape.height / EMU_PER_CM, 3),
            }
            baseline_values = {
                "x": round(baseline.left / EMU_PER_CM, 3),
                "y": round(baseline.top / EMU_PER_CM, 3),
                "w": round(baseline.width / EMU_PER_CM, 3),
                "h": round(baseline.height / EMU_PER_CM, 3),
            }
            if item.get("type") == "arrow" and item.get("arrow_style", "block") == "block":
                def block_arrow_values(candidate):
                    center_x = (candidate.left + candidate.width / 2) / EMU_PER_CM
                    center_y = (candidate.top + candidate.height / 2) / EMU_PER_CM
                    length = candidate.width / EMU_PER_CM
                    thickness = candidate.height / EMU_PER_CM
                    angle = math.radians(float(candidate.rotation or 0))
                    dx, dy = length * math.cos(angle), length * math.sin(angle)
                    return {"x1": round(center_x - dx / 2, 3), "y1": round(center_y - dy / 2, 3),
                            "x2": round(center_x + dx / 2, 3), "y2": round(center_y + dy / 2, 3),
                            "x": round(center_x - dx / 2, 3), "y": round(center_y - dy / 2, 3),
                            "w": round(dx, 3), "h": round(dy, 3), "thickness_cm": round(thickness, 3)}
                actual_arrow = block_arrow_values(shape)
                baseline_arrow = block_arrow_values(baseline)
                endpoint_form = any(key in item for key in ("x1", "y1", "x2", "y2"))
                keys = ("x1", "y1", "x2", "y2", "thickness_cm") if endpoint_form else ("x", "y", "w", "h", "thickness_cm")
                values = {key: actual_arrow[key] for key in keys}
                baseline_values = {key: baseline_arrow[key] for key in keys}
            if item.get("type") in {"line", "arrow"} and not (item.get("type") == "arrow" and item.get("arrow_style", "block") == "block"):
                xfrm = shape._element.spPr.xfrm if shape._element.spPr is not None else None
                flip_h = xfrm is not None and xfrm.get("flipH") == "1"
                flip_v = xfrm is not None and xfrm.get("flipV") == "1"
                start_x = round(values["x"] + (values["w"] if flip_h else 0), 3)
                start_y = round(values["y"] + (values["h"] if flip_v else 0), 3)
                end_x = round(values["x"] + (0 if flip_h else values["w"]), 3)
                end_y = round(values["y"] + (0 if flip_v else values["h"]), 3)
                baseline_xfrm = baseline._element.spPr.xfrm if baseline._element.spPr is not None else None
                baseline_flip_h = baseline_xfrm is not None and baseline_xfrm.get("flipH") == "1"
                baseline_flip_v = baseline_xfrm is not None and baseline_xfrm.get("flipV") == "1"
                baseline_geometry = dict(baseline_values)
                baseline_values = {
                    "x1": baseline_values["x"] + (baseline_values["w"] if baseline_flip_h else 0),
                    "y1": baseline_values["y"] + (baseline_values["h"] if baseline_flip_v else 0),
                    "x2": baseline_values["x"] + (0 if baseline_flip_h else baseline_values["w"]),
                    "y2": baseline_values["y"] + (0 if baseline_flip_v else baseline_values["h"]),
                }
                if any(key in item for key in ("x1", "y1", "x2", "y2")):
                    values = {"x1": start_x, "y1": start_y, "x2": end_x, "y2": end_y}
                else:
                    values = {key: values[key] for key in ("x", "y", "w", "h")}
                    baseline_values = baseline_geometry
            for key, value in values.items():
                if abs(float(baseline_values.get(key, value)) - value) <= 0.001:
                    continue
                target_key = key
                if key == "w" and "w" not in item and "width" in item:
                    target_key = "width"
                elif key == "h" and "h" not in item and "height" in item:
                    target_key = "height"
                if target_key in item and isinstance(item[target_key], (int, float)) and abs(float(item[target_key]) - value) > 0.001:
                    changes[target_key] = value

            kind = item.get("type")
            if kind in {"text", "shape"} and getattr(shape, "has_text_frame", False):
                text_value = shape.text_frame.text
                if text_value != baseline.text_frame.text:
                    if text_value != str(item.get("text", "")):
                        changes["text"] = text_value
                size, size_issue = _uniform_font_size(shape)
                baseline_size, baseline_size_issue = _uniform_font_size(baseline)
                qmd_size = item.get("font_size", 18)
                if size_issue:
                    if not baseline_size_issue or size_issue != baseline_size_issue:
                        element_issues.append(size_issue)
                elif size is not None and baseline_size is not None and size != baseline_size and size != float(qmd_size):
                    changes["font_size"] = size
                color, color_issue = _uniform_text_color(shape)
                baseline_color, baseline_color_issue = _uniform_text_color(baseline)
                if color_issue:
                    if not baseline_color_issue or color_issue != baseline_color_issue:
                        element_issues.append(color_issue)
                elif color is not None and color != baseline_color and color != item.get("color"):
                    changes["color"] = color
            if kind == "shape":
                fill, fill_issue = _fill_color(shape)
                baseline_fill, baseline_fill_issue = _fill_color(baseline)
                if fill_issue:
                    if not baseline_fill_issue or fill_issue != baseline_fill_issue:
                        element_issues.append(fill_issue)
                elif fill != baseline_fill and fill != item.get("fill"):
                    changes["fill"] = fill
                line_color, line_issue = _line_color(shape)
                baseline_line, baseline_line_issue = _line_color(baseline)
                if line_issue:
                    if not baseline_line_issue or line_issue != baseline_line_issue:
                        element_issues.append(line_issue)
                elif line_color != baseline_line and line_color != item.get("line_color"):
                    changes["line_color"] = line_color
            elif kind in {"line", "arrow"}:
                line_color, line_issue = _line_color(shape)
                baseline_line, baseline_line_issue = _line_color(baseline)
                if line_issue:
                    if not baseline_line_issue or line_issue != baseline_line_issue:
                        element_issues.append(line_issue)
                elif line_color != baseline_line and line_color != item.get("color"):
                    changes["color"] = line_color
            elif kind == "image":
                if _image_content_changed(shape, baseline):
                    element_issues.append("image contents or crop")
                if _image_effect_signature(shape) != _image_effect_signature(baseline):
                    element_issues.append("image effects")

            # Supported properties are imported even when another property needs
            # whole-shape preservation in the next generated deck.
            if kind := item.get("type"):
                if kind == "shape" and shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                    shape_name = str(shape.auto_shape_type).lower()
                    supported = {"rounded_rectangle": "round_rect", "rectangle": "rectangle", "oval": "ellipse"}
                    mapped = next((value for key, value in supported.items() if key in shape_name), None)
                    if mapped:
                        changes["shape"] = mapped
                    else:
                        element_issues.append("unsupported shape kind")
                if kind in {"shape", "line", "arrow"}:
                    try:
                        width = round(float(shape.line.width.pt), 2)
                        baseline_width = round(float(baseline.line.width.pt), 2)
                        if width != baseline_width:
                            changes["line_width"] = width
                    except (AttributeError, TypeError, ValueError):
                        pass
            if element_issues:
                reasons = list(dict.fromkeys(element_issues))
                if "text" in changes:
                    reasons.append("text change remains in preserved manual design until unlock")
                origin_uncertain = (slide_id, element_id) in duplicate_aliases
                # A preserved shape is the authoritative source for all of its
                # text as well; keep the QMD text baseline until explicit unlock.
                changes.pop("text", None)
                preserved_elements.append({"page": index, "slide_id": slide_id, "element_id": element_id,
                                           "kind": "element", "reasons": reasons, "origin_uncertain": origin_uncertain})
                warnings.append(f"UNREPRESENTABLE / PRESERVED: slide {slide_id} element {element_id}: {', '.join(reasons)}")
                if not snapshot_path.exists():
                    _safe_deck_child(qmd_path.parent, "preserved").mkdir(parents=True, exist_ok=True)
                    snapshot_path = _safe_deck_child(qmd_path.parent, snapshot_rel)
                    shutil.copy2(pptx_path, snapshot_path)
                manifest["entries"] = [entry for entry in manifest["entries"]
                                       if not (entry.get("slide_id") == slide_id and entry.get("element_id") == element_id)]
                current_shapes = list(slide.shapes)
                shape_position = current_shapes.index(shape)
                occurrence = sum(1 for candidate in current_shapes[:shape_position] if candidate.name == shape.name)
                manifest["entries"].append({"slide_id": slide_id, "element_id": element_id, "kind": "element",
                    "reasons": reasons, "z_index": list(slide.shapes).index(shape), "shape_name": shape.name,
                    "occurrence": occurrence, "snapshot": snapshot_rel,
                    "text": getattr(shape, "text", ""), "origin_uncertain": origin_uncertain})
                changes["locked"] = True
            # Import serialization must never turn an unknown/null value into a
            # QMD property. Omit it and keep the existing supported value.
            changes = {key: value for key, value in changes.items() if value is not None}
            if changes:
                by_slide_updates.setdefault(slide_id, {})[element_id] = changes
                if element_id in duplicate_new_records.get(slide_id, {}):
                    duplicate_new_records[slide_id][element_id].update(changes)

    new_body = body
    for slide_id, start, end, block in reversed(ranges):
        changes = by_slide_updates.get(slide_id or "", {})
        additions = duplicate_new_records.get(slide_id or "", {})
        if changes or additions:
            filtered = {key: value for key, value in changes.items() if key != "__delete__"}
            updated_block = _patch_block(block, filtered) if filtered else block
            if additions:
                records = _records(updated_block)
                known = {record.get("id") for record in records}
                records.extend(record for copy_id, record in additions.items() if copy_id not in known)
                updated_block = "\n" + yaml.safe_dump(records, sort_keys=False, allow_unicode=True).rstrip() + "\n"
            deletions = changes.get("__delete__", {}) if not slide_order_changed else {}
            if deletions:
                records = _records(updated_block)
                kept = [item for item in records if item.get("id") not in deletions]
                if len(kept) != len(records):
                    updated_block = "\n" + yaml.safe_dump(kept, sort_keys=False, allow_unicode=True).rstrip() + "\n"
                    manifest.setdefault("deleted_elements", []).extend({"slide_id": slide_id, "element_id": key} for key in deletions)
                    manifest["entries"] = [
                        entry for entry in manifest.get("entries", [])
                        if not (entry.get("slide_id") == slide_id and entry.get("element_id") in deletions)
                    ]
            if shape_z_orders.get(slide_id):
                records = _records(updated_block)
                indexed = list(enumerate(records))
                indexed.sort(key=lambda pair: (shape_z_orders[slide_id].get(str(pair[1].get("id")), 10**9 + pair[0]), pair[0]))
                updated_block = "\n" + yaml.safe_dump([item for _, item in indexed], sort_keys=False, allow_unicode=True).rstrip() + "\n"
            new_body = new_body[:start] + updated_block + new_body[end:]
    for slide_id, new_title in title_text_updates.items():
        new_body = _replace_heading_title(new_body, slide_level, slide_id, new_title)
    if new_body != body:
        front_match = re.match(r"\A\ufeff?---[ \t]*\r?\n.*?\r?\n---[ \t]*(?:\r?\n|\Z)", text, re.DOTALL)
        prefix = text[:front_match.end()] if front_match else ""
        result = prefix + new_body
        bom = b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b""
        qmd_path.write_bytes(bom + result.encode("utf-8"))
    if preserved_elements or manifest_modified or manifest.get("deleted_elements"):
        manifest_path.write_text(yaml.safe_dump(manifest, sort_keys=False, allow_unicode=True), encoding="utf-8")
    reported_preserved = {(item.get("slide_id"), item.get("element_id")) for item in preserved_elements}
    for entry in manifest.get("entries", []):
        key = (entry.get("slide_id"), entry.get("element_id"))
        if key in reported_preserved:
            continue
        preserved_elements.append({
            "page": pptx_slide_ids.index(entry["slide_id"]) + 1 if entry.get("slide_id") in pptx_slide_ids else None,
            "slide_id": entry.get("slide_id"), "element_id": entry.get("element_id"),
            "kind": entry.get("kind"), "reasons": entry.get("reasons", []),
            "origin_uncertain": bool(entry.get("origin_uncertain", False)),
        })
    return {
        "updated_elements": sum(len(elements) for elements in by_slide_updates.values()),
        "warnings": warnings,
        "matched_elements": len(matched),
        "updated_element_ids": [f"{sid}:{eid}" for sid, values in by_slide_updates.items() for eid in values if eid != "__delete__"],
        "deleted_elements": manifest.get("deleted_elements", []),
        "added_elements": [f"{slide_id}:{copy_id}" for slide_id, values in duplicate_new_records.items() for copy_id in values],
        "duplicated_elements": new_duplicated_elements,
        "preserved_elements": preserved_elements,
        **({"recovery_snapshot": recovery_snapshot} if recovery_snapshot else {}),
    }
