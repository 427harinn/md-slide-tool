"""Import supported manual PowerPoint edits into freeform slide-elements."""

from __future__ import annotations

import math
import re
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


def _element_unsupported_edits(shape, item: dict[str, Any], baseline) -> list[str]:
    """Detect changed PPTX properties that freeform QMD cannot express."""
    issues: list[str] = []
    element_id = item.get("id", "?")
    if shape.shape_type != baseline.shape_type or (shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and shape.auto_shape_type != baseline.auto_shape_type):
        issues.append("shape kind changed")
    if abs(float(getattr(shape, "rotation", 0) or 0) - float(getattr(baseline, "rotation", 0) or 0)) > 0.01:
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
            actual_width = round(shape.line.width.pt, 2)
            expected_width = round(float(item.get("line_width", 1.5)), 2)
            if actual_width != round(baseline.line.width.pt, 2):
                issues.append("line width")
        except (AttributeError, TypeError, ValueError):
            issues.append("line width")
    if kind in {"line", "arrow"}:
        try:
            if round(shape.line.width.pt, 2) != round(baseline.line.width.pt, 2):
                issues.append("line width")
        except (AttributeError, TypeError, ValueError):
            issues.append("line width")
    if _fill_alpha_signature(shape) != _fill_alpha_signature(baseline):
        issues.append("fill transparency")
    if kind in {"shape", "line", "arrow"} and _line_alpha_signature(shape) != _line_alpha_signature(baseline):
        issues.append("line transparency")
    if kind in {"text", "shape"} and getattr(shape, "has_text_frame", False):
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
    if _normalized_text_style_signatures(shape) != _normalized_text_style_signatures(baseline):
        issues.append("unsupported paragraph or run style property")
    if _normalized_style_xml(shape) != _normalized_style_xml(baseline):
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
        if local_name == "off":
            child.attrib.pop("x", None)
            child.attrib.pop("y", None)
        elif local_name == "ext":
            child.attrib.pop("cx", None)
            child.attrib.pop("cy", None)
        elif local_name == "t":
            child.text = None
            child.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
        elif local_name == "srgbClr":
            child.attrib.pop("val", None)
        elif local_name in {"rPr", "defRPr", "endParaRPr"}:
            child.attrib.pop("sz", None)
        elif local_name == "cNvPr":
            child.attrib.pop("id", None)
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
    for start, end, replacement in sorted(replacements, reverse=True):
        block = block[:start] + replacement + block[end:]
    for offset, addition in sorted(additions, reverse=True):
        block = block[:offset] + addition + block[offset:]
    return block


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
        freeform_pptx.generate(baseline_path, qmd_path)
        baseline_prs = Presentation(str(baseline_path))
        baseline_shapes = {
            (slide.name, shape.name): shape
            for slide in baseline_prs.slides
            for shape in slide.shapes
            if shape.name.startswith(ELEMENT_PREFIX)
        }
        baseline_titles = {
            slide.name: next((shape.text for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3)), "")
            for slide in baseline_prs.slides
        }

    prs = Presentation(str(pptx_path))
    pptx_slide_ids = [slide.name for slide in prs.slides]
    warnings: list[str] = []
    duplicate_slide_ids = {slide_id for slide_id in pptx_slide_ids if pptx_slide_ids.count(slide_id) > 1}
    for slide_id in sorted(duplicate_slide_ids):
        warnings.append(f"STRUCTURE: duplicate PPTX slide-id/name {slide_id!r}; all slides with this name and their elements were skipped as ambiguous")
    for slide in prs.slides:
        title = next((shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3)), None)
        expected_title = baseline_titles.get(slide.name)
        if title is not None and expected_title is not None and title.text != expected_title:
            warnings.append(f"UNREPRESENTABLE: slide {slide.name}: title placeholder edit is outside slide-elements and was not imported")
    if len(prs.slides) != len(qmd_slides):
        warnings.append(f"STRUCTURE: slide count changed from {len(qmd_slides)} to {len(prs.slides)}; added or deleted slides remain outside QMD")
    if pptx_slide_ids != qmd_slide_ids:
        warnings.append("STRUCTURE: slide IDs are missing, added, or reordered; import is limited to slides whose IDs still match")

    by_slide_updates: dict[str, dict[str, dict[str, Any]]] = {}
    matched: set[tuple[str, str]] = set()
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
        for shape in slide.shapes:
            if shape.name == "mdst-freeform-body":
                continue
            if shape.name.startswith(ELEMENT_PREFIX):
                element_id = shape.name[len(ELEMENT_PREFIX):]
                if element_id in duplicate_element_ids:
                    continue
                if element_id in actual:
                    warnings.append(f"STRUCTURE: slide {slide_id}: duplicate shape ID {element_id!r}; all shapes with this ID were skipped as ambiguous")
                    actual.pop(element_id, None)
                    duplicate_element_ids.add(element_id)
                    continue
                actual[element_id] = shape
            elif shape.is_placeholder or shape.name in {"mdst-freeform-body", "body"}:
                continue
            else:
                warnings.append(f"STRUCTURE: slide {slide_id}: added shape {shape.name!r} remains outside QMD")
        for element_id in expected.keys() - actual.keys():
            if element_id in duplicate_element_ids:
                continue
            warnings.append(f"STRUCTURE: slide {slide_id}: deleted element {element_id!r} remains in QMD")
        for element_id in actual.keys() - expected.keys():
            warnings.append(f"STRUCTURE: slide {slide_id}: added element {element_id!r} remains outside QMD")
        for element_id in expected.keys() & actual.keys():
            item = expected[element_id]
            shape = actual[element_id]
            baseline = baseline_shapes.get((slide_id, f"{ELEMENT_PREFIX}{element_id}"))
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
            if item.get("type") in {"line", "arrow"}:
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
                elif baseline_size is not None and size != baseline_size and size != float(qmd_size):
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
            elif kind == "image" and _image_content_changed(shape, baseline):
                element_issues.append("image contents or crop")

            if element_issues:
                fields = ", ".join(dict.fromkeys(element_issues))
                warnings.append(f"UNREPRESENTABLE: slide {slide_id} element {element_id}: {fields}; element was not imported")
                continue
            if changes:
                by_slide_updates.setdefault(slide_id, {})[element_id] = changes

    new_body = body
    for slide_id, start, end, block in reversed(ranges):
        changes = by_slide_updates.get(slide_id or "", {})
        if changes:
            new_body = new_body[:start] + _patch_block(block, changes) + new_body[end:]
    if new_body != body:
        front_match = re.match(r"\A\ufeff?---[ \t]*\r?\n.*?\r?\n---[ \t]*(?:\r?\n|\Z)", text, re.DOTALL)
        prefix = text[:front_match.end()] if front_match else ""
        result = prefix + new_body
        bom = b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b""
        qmd_path.write_bytes(bom + result.encode("utf-8"))
    return {
        "updated_elements": sum(len(elements) for elements in by_slide_updates.values()),
        "warnings": warnings,
        "matched_elements": len(matched),
    }
