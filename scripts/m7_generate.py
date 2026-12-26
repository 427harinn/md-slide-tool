"""M7 generation entry point for post-render guarantees."""

from __future__ import annotations

import ast
import contextlib
import io
import math
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.dml.color import RGBColor
from pptx.util import Cm, Pt


TITLE_TYPES = {1, 3}  # TITLE and CENTER_TITLE
SUBTITLE_TYPE = 4
BODY_X, BODY_Y, BODY_W, BODY_H = 2.0, 2.4, 29.6, 14.6
BODY_WITH_TEXT_Y, BODY_WITH_TEXT_H = 3.8, 13.2
FONT_NAME = "Noto Sans JP"
KNOWN_BLOCKS = {"flowv", "flowh", "grid", "cols3h", "cols3v", "compare", "band", "slot"}
PREPARE_REMOVED_BLOCKS = KNOWN_BLOCKS | {"triangle"}
BLOCK_OPEN = re.compile(r"^\s*:::\s*\{(?P<attrs>[^{}]*)\}\s*$")
CLASS_TOKEN = re.compile(r"\.([A-Za-z_][\w-]*)")
ITEM_LINE = re.compile(r"^\s*(?:[-+*]|\d+[.)])\s+(.*)$")
IMAGE_LINE = re.compile(r"^\s*!\[(?:\\.|[^\]])*\]\((?P<target><[^>]+>|(?:\\.|[^)])+)\)(?:\s*\{[^}]*\})?\s*$")
UNSUPPORTED_IMAGE_WARNING = "画像記法は未対応です。画像はスロットで指定してください"


def _attrs(raw: str) -> Dict[str, str]:
    result: Dict[str, str] = {}
    for match in re.finditer(r"([\w-]+)\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|([^\s]+))", raw):
        result[match.group(1)] = next(value for value in match.groups()[1:] if value is not None)
    return result


def _parse_qmd_blocks(qmd_path: Path, style_path: Path) -> List[dict]:
    """Read only known divs that prepare-qmd-for-pptx removes for M7 drawing."""
    try:
        from m6_style import parse_style, part_is_usable

        style = parse_style(style_path.read_text(encoding="utf-8")) if style_path.is_file() else {}
    except (ImportError, OSError, ValueError):
        style = {}
        part_is_usable = lambda _style, _part: False

    lines = qmd_path.read_text(encoding="utf-8").splitlines()
    blocks: List[dict] = []
    slide_index = -1
    front_matter = bool(lines and lines[0].strip() == "---")
    in_fence = False
    fence_char = ""
    fence_size = 0
    index = 0
    while index < len(lines):
        line = lines[index]
        if front_matter:
            if index and line.strip() == "---":
                front_matter = False
            index += 1
            continue
        fence = re.match(r"^\s*(`{3,}|~{3,})", line)
        if in_fence:
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_size:
                in_fence = False
            index += 1
            continue
        if fence:
            in_fence, fence_char, fence_size = True, fence.group(1)[0], len(fence.group(1))
            index += 1
            continue
        if re.match(r"^\s*##\s+", line):
            slide_index += 1
            index += 1
            continue
        opening = BLOCK_OPEN.match(line)
        if not opening:
            index += 1
            continue
        raw_attrs = opening.group("attrs")
        classes = CLASS_TOKEN.findall(raw_attrs)
        kind = next((name for name in classes if name in PREPARE_REMOVED_BLOCKS), None)
        attrs = _attrs(raw_attrs)
        # These are the only blocks prepare removes. Unknown/unusable divs stay
        # in the render QMD and remain Pandoc-owned.
        if kind is None or (kind != "slot" and not part_is_usable(style, kind)):
            # Leave the whole retained div to Pandoc; never discover and draw
            # its nested Markdown as an independent M7 block.
            if opening and line.lstrip().startswith(":::"):
                index += 1
                while index < len(lines):
                    if lines[index].strip() == ":::":
                        index += 1
                        break
                    index += 1
            else:
                index += 1
            continue
        content: List[str] = []
        depth = 1
        index += 1
        while index < len(lines) and depth:
            if lines[index].strip().startswith(":::"):
                if BLOCK_OPEN.match(lines[index]):
                    depth += 1
                else:
                    depth -= 1
                    if depth == 0:
                        break
            content.append(lines[index])
            index += 1
        blocks.append({"kind": kind, "classes": classes, "attrs": attrs,
                       "content": content, "slide_index": max(0, slide_index)})
        index += 1
    return blocks


def _ordinary_body_line_counts(qmd_path: Path) -> Dict[int, int]:
    """Count non-empty slide-body source lines outside divs."""
    lines = Path(qmd_path).read_text(encoding="utf-8").splitlines()
    counts: Dict[int, int] = {}
    front_matter = bool(lines and lines[0].strip() == "---")
    slide_index = -1
    fence_char = ""
    fence_size = 0
    div_depth = 0
    for index, line in enumerate(lines):
        if front_matter:
            if index and line.strip() == "---":
                front_matter = False
            continue
        fence = re.match(r"^\s*(`{3,}|~{3,})", line)
        if fence_char:
            if not div_depth and line.strip():
                slide = max(0, slide_index)
                counts[slide] = counts.get(slide, 0) + 1
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_size:
                fence_char, fence_size = "", 0
            continue
        if fence:
            fence_char, fence_size = fence.group(1)[0], len(fence.group(1))
            if not div_depth and line.strip():
                slide = max(0, slide_index)
                counts[slide] = counts.get(slide, 0) + 1
            continue
        if div_depth:
            if BLOCK_OPEN.match(line):
                div_depth += 1
            elif line.strip() == ":::":
                div_depth -= 1
            continue
        if BLOCK_OPEN.match(line):
            div_depth = 1
            continue
        if re.match(r"^\s*##\s+", line):
            slide_index += 1
            continue
        if not line.strip():
            continue
        counts[max(0, slide_index)] = counts.get(max(0, slide_index), 0) + 1
    return counts


def _parse_item(raw: str) -> Tuple[str, str, Optional[str], str, bool]:
    """Return label, body, image filename/description, and malformed-image flag."""
    match = ITEM_LINE.match(raw)
    value = match.group(1).strip() if match else raw.strip()
    fields = value.split("|")
    if len(fields) < 2:
        return "", value, None, "", False
    label, body = fields[0].strip(), fields[1].strip()
    if len(fields) >= 3 and fields[2].strip().startswith("img:"):
        spec = fields[2].strip()[4:].strip()
        filename_parts = spec.split(maxsplit=1)
        filename = filename_parts[0] if filename_parts else ""
        description = filename_parts[1] if len(filename_parts) > 1 else ""
        description = " | ".join(part.strip() for part in [description, *fields[3:]] if part.strip())
        if not filename:
            return label, body, None, "", True
        return label, body, filename, description, False
    return label, "|".join(fields[1:]).strip(), None, "", False


def _item_text(raw: str) -> Tuple[str, str]:
    label, body, _filename, _description, _malformed = _parse_item(raw)
    return label, body


def _items(block: dict) -> List[Tuple[str, str]]:
    return [_item_text(line) for line in block.get("content", []) if line.strip()]


def _items_with_images(block: dict) -> List[Tuple[str, str, Optional[str], str, bool]]:
    return [_parse_item(line) for line in block.get("content", []) if line.strip()]


def _pattern_has_m7_card_image(pattern) -> bool:
    if (pattern.part not in {"flowh", "cols3h"}
            or pattern.attrs.get("variant", "cards") != "cards"):
        return False
    return any(filename or malformed
               for _label, _body, filename, _description, malformed
               in (_parse_item(row) for row in pattern.rows))


def _strip_item_image_fields(block: dict) -> dict:
    """Remove img metadata from list items before ordinary fallback rendering."""
    content = []
    for line in block.get("content", []):
        match = ITEM_LINE.match(line)
        if not match:
            content.append(line)
            continue
        label, body, _filename, _description, malformed = _parse_item(line)
        if "|" not in match.group(1):
            content.append(line)
        else:
            content.append(f"{line[:match.start(1)]}{label} | {body}")
    return {**block, "content": content}


def _card_image_label_height(filename: str, description: str, width_cm: float) -> float:
    height = _estimate_text_height(filename, width_cm, 12)
    if description:
        height += _estimate_text_height(description, width_cm, 10)
    return height


def _find_deck_image(deck_dir: Optional[Path], source: str, *, images_only: bool = False) -> Optional[Path]:
    """Resolve a deck-relative image without allowing it to escape the deck."""
    if deck_dir is None or not source:
        return None
    root = Path(deck_dir).resolve()
    relative = Path(source.replace("\\", "/"))
    if relative.is_absolute():
        return None
    parts = relative.parts
    if parts and parts[0].lower() == "images":
        relative = Path(*parts[1:])
    if not relative.parts or any(part in {".", ".."} for part in relative.parts):
        return None
    candidate = (root / "images" / relative).resolve()
    try:
        candidate.relative_to((root / "images").resolve())
    except ValueError:
        return None
    if candidate.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
        return None
    return candidate if candidate.is_file() else None


def _add_cropped_picture(slide, image_path: Path, left: int, top: int, width: int, height: int):
    """Fill a target rectangle using the same centered crop as deck_fill_images."""
    from PIL import Image

    with Image.open(image_path) as image:
        source_width, source_height = image.size
        image.verify()
    if source_width <= 0 or source_height <= 0 or width <= 0 or height <= 0:
        raise ValueError(f"invalid image or target dimensions: {image_path}")
    picture = slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)
    source_aspect = source_width / source_height
    target_aspect = width / height
    if source_aspect > target_aspect:
        cropped = 1 - target_aspect / source_aspect
        picture.crop_left = cropped / 2
        picture.crop_right = cropped / 2
    elif source_aspect < target_aspect:
        cropped = 1 - source_aspect / target_aspect
        picture.crop_top = cropped / 2
        picture.crop_bottom = cropped / 2
    return picture


def _delete_shape(shape) -> None:
    shape._element.getparent().remove(shape._element)


def _draw_card_image_slot(slide, x: float, y: float, w: float, h: float,
                          filename: str, description: str, accent: RGBColor,
                          image_path: Optional[Path] = None,
                          warnings: Optional[List[str]] = None, slide_no: int = 1) -> List[Any]:
    if image_path is not None:
        try:
            return [_add_cropped_picture(slide, image_path, Cm(x), Cm(y), Cm(w), Cm(h))]
        except Exception as exc:
            # Keep the labeled placeholder when an image cannot be decoded or embedded.
            if warnings is not None:
                _warn(warnings, slide_no, "img", f"画像を埋め込めませんでした: images/{filename} ({exc})")
    slot = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    slot.fill.solid()
    slot.fill.fore_color.rgb = _lighten(accent)
    slot.line.color.rgb = accent
    slot.line.width = Pt(1.5)
    try:
        slot.adjustments[0] = 0.08
    except (IndexError, ValueError):
        pass
    label = _textbox(slide, x + .12, y + .06, max(.1, w - .24), max(.1, h - .12))
    label.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    label.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    run = label.text_frame.paragraphs[0].add_run()
    run.text = filename
    _font(run, 12, True, accent)
    if description:
        paragraph = label.text_frame.add_paragraph()
        paragraph.alignment = PP_ALIGN.CENTER
        run = paragraph.add_run()
        run.text = description
        _font(run, 10)
    return [slot, label]


def _has_non_item_content(block: dict) -> bool:
    return any(line.strip() and not ITEM_LINE.match(line) for line in block.get("content", []))


def _theme_rgb(presentation, theme_name: str, selected_master=None) -> Optional[RGBColor]:
    theme = None
    masters = [selected_master] if selected_master is not None else presentation.slide_masters
    for master in masters:
        relationship = next((rel for rel in master.part.rels.values() if rel.reltype == RT.THEME), None)
        if relationship is not None:
            theme = parse_xml(relationship.target_part.blob)
            break
    if theme is None:
        return None
    scheme = theme.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}clrScheme")
    if scheme is None:
        return None
    slot = scheme.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{theme_name}")
    if slot is None or not len(slot):
        return None
    color = slot[0]
    value = color.get("val") or color.get("lastClr")
    if not value or not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
        return None
    return RGBColor.from_string(value)


def _accent_color(presentation, selected_master=None) -> Optional[RGBColor]:
    # A broad, shallow master/layout shape is treated as the template's band.
    masters = [selected_master] if selected_master is not None else presentation.slide_masters
    for master in masters:
        candidates = list(master.shapes)
        for layout in master.slide_layouts:
            candidates.extend(layout.shapes)
        for shape in candidates:
            if shape.height > 0 and shape.width / shape.height >= 5:
                try:
                    fill = shape.fill
                    if fill.type is None:
                        continue
                    try:
                        rgb = fill.fore_color.rgb
                    except (AttributeError, ValueError):
                        rgb = None
                    if rgb is not None:
                        return RGBColor.from_string(str(rgb))
                    theme_color = fill.fore_color.theme_color
                    if theme_color is not None:
                        theme_name = {
                            int(MSO_THEME_COLOR.ACCENT_1): "accent1",
                            int(MSO_THEME_COLOR.ACCENT_2): "accent2",
                            int(MSO_THEME_COLOR.ACCENT_3): "accent3",
                            int(MSO_THEME_COLOR.ACCENT_4): "accent4",
                            int(MSO_THEME_COLOR.ACCENT_5): "accent5",
                            int(MSO_THEME_COLOR.ACCENT_6): "accent6",
                            int(MSO_THEME_COLOR.BACKGROUND_1): "lt1",
                            int(MSO_THEME_COLOR.TEXT_1): "dk1",
                            int(MSO_THEME_COLOR.BACKGROUND_2): "lt2",
                            int(MSO_THEME_COLOR.TEXT_2): "dk2",
                        }.get(int(theme_color), "")
                        theme_rgb = _theme_rgb(presentation, theme_name, selected_master or master)
                        if theme_rgb:
                            return theme_rgb
                except (AttributeError, ValueError, TypeError):
                    pass
    return _theme_rgb(presentation, "accent1", selected_master)


def _lighten(color: RGBColor) -> RGBColor:
    return RGBColor(*(round(channel + (255 - channel) * 0.92) for channel in color))


def _font(run, size: float, bold: bool = False, color: Optional[RGBColor] = None) -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def _rounded_card(slide, x: float, y: float, w: float, h: float, accent: RGBColor):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(255, 255, 255)
    shape.line.color.rgb = accent
    shape.line.width = Pt(2.25)
    try:
        shape.adjustments[0] = 0.08
    except (IndexError, ValueError):
        pass
    return shape


def _textbox(slide, x: float, y: float, w: float, h: float, text: str = ""):
    shape = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = Cm(0.18)
    frame.margin_right = Cm(0.18)
    frame.margin_top = Cm(0.12)
    frame.margin_bottom = Cm(0.12)
    if text:
        frame.text = text
    return shape


def _estimate_text_height(text: str, width_cm: float, font_pt: float) -> float:
    chars_per_line = max(1, int(width_cm * 28.35 / (font_pt * 0.95)))
    line_count = sum(max(1, math.ceil(len(line) / chars_per_line)) for line in text.splitlines() or [""])
    return line_count * font_pt * 1.25 / 28.35 + 0.24


def _estimate_overflow(text: str, width_cm: float, height_cm: float, font_pt: float) -> bool:
    return _estimate_text_height(text, width_cm, font_pt) > height_cm


def _estimated_item_height(
    label: str,
    body: str,
    width_cm: float,
    label_pt: float,
    body_pt: float,
    single_pt: Optional[float] = None,
) -> float:
    text = f"{label}\n{body}" if label else body
    font_pt = max(label_pt, body_pt) if label else (single_pt or body_pt)
    return _estimate_text_height(text, width_cm, font_pt)


def _text_variant_height(items, width_cm: float, label_pt: float, body_pt: float, sep: str) -> float:
    height = sum(_estimated_item_height(label, body, width_cm, label_pt, body_pt)
                 for label, body in items)
    if sep and len(items) > 1:
        height += sum(_estimate_text_height(sep, width_cm, body_pt) for _ in items[:-1])
    return height


def _draw_text_flowv(slide, items, accent: RGBColor, sep: str, warnings: List[str], slide_no: int,
                     body_y: float, body_h: float):
    estimated = _text_variant_height(items, BODY_W, 20, 17, sep)
    if estimated > body_h:
        _warn(warnings, slide_no, "flowv", "文字フローが本文エリアを超える見込みです")
    top = body_y + max(0, (body_h - estimated) / 2)
    box = _textbox(slide, BODY_X, top, BODY_W, max(0.25, min(body_h, estimated)))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    for index, (label, body) in enumerate(items):
        if index and sep:
            paragraph = frame.add_paragraph()
            paragraph.text = sep
            paragraph.alignment = PP_ALIGN.CENTER
            for run in paragraph.runs:
                _font(run, 17, color=accent)
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        if label:
            run = paragraph.add_run()
            run.text = label
            _font(run, 20, True, accent)
            paragraph = frame.add_paragraph()
        run = paragraph.add_run()
        run.text = body
        _font(run, 17)
    return [box]


def _draw_text_flowh(slide, items, accent: RGBColor, sep: str, warnings: List[str], slide_no: int,
                     body_y: float, body_h: float):
    n = len(items)
    gap = 1.2
    card_w = max(1.0, (BODY_W - gap * max(0, n - 1)) / max(1, n))
    estimated = max((_estimated_item_height(label, body, card_w - .3, 20, 17)
                     for label, body in items), default=0) + .24
    group_h = min(body_h, max(0.25, estimated))
    if estimated > body_h:
        _warn(warnings, slide_no, "flowh", "文字フローが本文エリアを超える見込みです")
    y = body_y + max(0, (body_h - group_h) / 2)
    shapes = []
    for i, (label, body) in enumerate(items):
        x = BODY_X + i * (card_w + gap)
        box = _textbox(slide, x, y, card_w, group_h)
        frame = box.text_frame
        frame.clear()
        if label:
            paragraph = frame.paragraphs[0]
            run = paragraph.add_run()
            run.text = label
            _font(run, 20, True, accent)
            paragraph = frame.add_paragraph()
        else:
            paragraph = frame.paragraphs[0]
        run = paragraph.add_run()
        run.text = body
        _font(run, 17)
        shapes.append(box)
        if i < n - 1 and sep:
            separator = _textbox(slide, x + card_w, y, gap, group_h, sep)
            separator.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            for paragraph in separator.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.CENTER
                for run in paragraph.runs:
                    _font(run, 17, color=accent)
            shapes.append(separator)
    return shapes


def _draw_slot(slide, block: dict, accent: RGBColor, warnings: List[str], slide_no: int,
               body_y: float = BODY_Y, body_h: float = BODY_H,
               deck_dir: Optional[Path] = None) -> List[Any]:
    attrs = block.get("attrs", {})
    name = attrs.get("name", "").strip()
    try:
        x, y, w, h = (float(attrs[key]) for key in ("x", "y", "w", "h"))
        valid = all(math.isfinite(value) for value in (x, y, w, h)) and w > 0 and h > 0
    except (KeyError, TypeError, ValueError):
        valid = False
    if not name or not valid:
        _warn(warnings, slide_no, "slot", "name と数値の x/y/w/h が必要です。通常本文へフォールバックします")
        return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
    src = attrs.get("src", "").strip()
    if src:
        image_path = _find_deck_image(deck_dir, src)
        if image_path is None:
            _warn(warnings, slide_no, "slot", f"画像ファイルが見つからないか、デッキ外のパスです: {src}")
        else:
            try:
                picture = _add_cropped_picture(slide, image_path, Cm(x), Cm(y), Cm(w), Cm(h))
                if x < 0 or y < 0 or x + w > 33.87 or y + h > 19.05:
                    _warn(warnings, slide_no, "slot", "指定範囲がスライド範囲（33.87 × 19.05cm）を超えています")
                return [picture]
            except Exception as exc:
                _warn(warnings, slide_no, "slot", f"画像を埋め込めませんでした: {src} ({exc})")
    slot = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    slot.fill.solid()
    slot.fill.fore_color.rgb = _lighten(accent)
    slot.line.color.rgb = accent
    slot.line.width = Pt(2.25)
    try:
        slot.adjustments[0] = 0.08
    except (IndexError, ValueError):
        pass
    box = _textbox(slide, x + .15, y + .12, max(.1, w - .3), max(.1, h - .24))
    box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    box.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    run = box.text_frame.paragraphs[0].add_run()
    run.text = f"画像スロット：{name}"
    _font(run, 17, True, accent)
    for line in block.get("content", []):
        if not line.strip():
            continue
        paragraph = box.text_frame.add_paragraph()
        paragraph.text = line.strip()
        paragraph.alignment = PP_ALIGN.CENTER
        for run in paragraph.runs:
            _font(run, 17)
    shapes = [slot, box]
    if x < 0 or y < 0 or x + w > 33.87 or y + h > 19.05:
        _warn(warnings, slide_no, "slot", "指定範囲がスライド範囲（33.87 × 19.05cm）を超えています")
    return shapes


def _warn(warnings: List[str], slide_no: int, kind: str, message: str) -> None:
    warnings.append(f"スライド{slide_no}・{kind}: {message}")


def _draw_fallback(slide, block: dict, warnings: List[str], slide_no: int,
                   body_y: float = BODY_Y, body_h: float = BODY_H) -> List[Any]:
    """Render a passed-through unsupported block as ordinary paragraphs/lists."""
    kind = block.get("kind", "unknown")
    _warn(warnings, slide_no, kind, "対応できないブロックを通常本文としてフォールバック描画しました")
    shapes = []
    y = body_y
    for line in block.get("content", []):
        if not line.strip():
            y += 0.18
            continue
        match = ITEM_LINE.match(line)
        bullet = match.group(1) if match else line.strip()
        box_height = max(0.8, math.ceil(max(1, len(bullet)) / 42) * 0.75)
        box = _textbox(slide, BODY_X + (0.45 if match else 0), y, BODY_W - (0.45 if match else 0), box_height)
        para = box.text_frame.paragraphs[0]
        if match:
            para.text = "• " + bullet
        else:
            para.text = bullet
        para.font.name = FONT_NAME
        para.font.size = Pt(17)
        shapes.append(box)
        y += box_height + 0.08
        if y > body_y + body_h:
            _warn(warnings, slide_no, kind, f"フォールバック本文が本文エリアを超過し、内容は残っています: {bullet}")
    return shapes


def _block_content_text(block: dict) -> str:
    return "\n".join(line.strip() for line in block.get("content", []) if line.strip())


def _draw_block(slide, block: dict, accent: RGBColor, warnings: List[str], slide_no: int,
                body_y: float = BODY_Y, body_h: float = BODY_H,
                deck_dir: Optional[Path] = None) -> List[Any]:
    kind = block.get("kind", "unknown")
    attrs = block.get("attrs", {})
    variant = attrs.get("variant", "cards")
    if variant not in {"cards", "text"}:
        _warn(warnings, slide_no, kind, f"variant={variant} は未対応です。cards として描画します")
        variant = "cards"
    if variant == "text" and kind not in {"flowv", "flowh"}:
        _warn(warnings, slide_no, kind, "variant=text は flowv / flowh のみ対応です。通常の描画を行います")
        variant = "cards"
    if "size" in attrs and kind not in {"flowh", "cols3h"}:
        _warn(warnings, slide_no, kind, "size は flowh / cols3h のみ対応です。指定を無視します")
    size = attrs.get("size", "fill")
    if kind in {"flowh", "cols3h"} and size not in {"auto", "fill"}:
        _warn(warnings, slide_no, kind, f"size={size} は未対応です。size=auto として描画します")
        size = "auto"
    image_items = _items_with_images(block)
    card_image_paths: Dict[int, Optional[Path]] = {}
    if deck_dir is not None:
        for index, item in enumerate(image_items):
            filename = item[2]
            if filename and kind in {"flowh", "cols3h"} and variant == "cards":
                image_path = _find_deck_image(deck_dir, filename, images_only=True)
                card_image_paths[index] = image_path
                if image_path is None:
                    _warn(warnings, slide_no, kind,
                          f"画像ファイルが見つかりません: images/{filename}")
    has_image_fields = any(filename or malformed for _, _, filename, _, malformed in image_items)
    if has_image_fields:
        if (kind not in {"flowh", "cols3h"} or variant != "cards"
                or _has_non_item_content(block)):
            _warn(warnings, slide_no, kind,
                  "img 指定は flowh / cols3h の variant=cards でのみ描画できます。指定を無視します")
        for index, (label, body, filename, description, malformed) in enumerate(image_items, start=1):
            if malformed:
                _warn(warnings, slide_no, kind, f"アイテム{index}の img: にファイル名がありません。画像なしで描画します")
            elif filename and kind in {"flowh", "cols3h"} and variant == "cards":
                continue
            elif filename:
                continue
        block = _strip_item_image_fields(block)
    if kind == "slot":
        return _draw_slot(slide, block, accent, warnings, slide_no, body_y, body_h, deck_dir)
    raw = _block_content_text(block)
    items = [(label, body) for label, body, _filename, _description, _malformed in image_items]
    if kind not in KNOWN_BLOCKS:
        return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
    if kind in {"flowv", "flowh", "grid", "cols3h", "cols3v"} and _has_non_item_content(block):
        return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
    if kind in {"flowv", "flowh", "grid", "cols3h", "cols3v"} and not items:
        return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
    if kind == "compare" and len(re.findall(r"^\s*###\s+", raw, re.M)) != 2:
        return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
    if kind == "band" and not raw:
        return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)

    shapes = []
    start_y = body_y
    if kind == "flowv":
        n = len(items)
        if variant == "text":
            sep = attrs.get("sep", "↓")
            return _draw_text_flowv(slide, items, accent, sep, warnings, slide_no, body_y, body_h)
        if n >= 6:
            gap = 0.5
            card_h = max(0.25, (body_h - gap * (n - 1)) / n)
            if card_h < 1.2:
                _warn(warnings, slide_no, kind, "カード高さが下限を下回ります。文字フロー（variant=text）が向いています")
        else:
            card_h = 2.2
            gap = min(1.2, max(0.5, (body_h - n * card_h) / (n - 1))) if n > 1 else 0
        total = n * card_h + gap * (n - 1)
        top = body_y + max(0, (body_h - total) / 2)
        for i, (label, body) in enumerate(items):
            y = top + i * (card_h + gap)
            card = _rounded_card(slide, BODY_X, y, BODY_W, card_h, accent)
            shapes.append(card)
            box = _textbox(slide, BODY_X + 0.2, y + 0.05, BODY_W - 0.4, max(0.25, card_h - 0.1))
            box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = box.text_frame.paragraphs[0]
            if label:
                run = p.add_run(); run.text = label + "  "; _font(run, 20, True)
            run = p.add_run(); run.text = body; _font(run, 17)
            shapes.append(box)
            if i < n - 1:
                arrow = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Cm(BODY_X + (BODY_W - 2.0) / 2), Cm(y + card_h), Cm(2.0), Cm(gap))
                arrow.fill.solid(); arrow.fill.fore_color.rgb = accent; arrow.line.fill.background(); shapes.append(arrow)
            if _estimate_overflow(f"{label} {body}", BODY_W - 0.4, card_h - 0.1, 20 if label else 17):
                _warn(warnings, slide_no, kind, f"カード内テキストが高さを超える見込みです ({len(label + body)}文字)")
    elif kind == "flowh":
        n = len(items); gap = 1.2
        card_w = max(1.0, (BODY_W - gap * max(0, n - 1)) / max(1, n))
        if variant == "text":
            return _draw_text_flowh(slide, items, accent, attrs.get("sep", "→"), warnings, slide_no,
                                    body_y, body_h)
        item_heights = [_estimated_item_height(label, body, card_w - .3, 20, 17, 20)
                        for label, body in items]
        estimated = max(item_heights, default=0) + .24
        if size == "auto" and variant == "cards":
            image_required = [item_heights[i] + .48 + max(
                1.2, _card_image_label_height(item[2], item[3], card_w - .54) + .12)
                for i, item in enumerate(image_items) if i < len(item_heights) and item[2]]
            estimated = max(estimated, max(image_required, default=0))
        card_h = 7.2 if size == "fill" else min(7.2, max(3.4, estimated))
        start_y = body_y + (body_h - card_h) / 2
        for i, (label, body) in enumerate(items):
            x = BODY_X + i * (card_w + gap)
            card = _rounded_card(slide, x, start_y, card_w, card_h, accent); shapes.append(card)
            image = image_items[i] if i < len(image_items) else (label, body, None, "", False)
            filename, description = image[2], image[3]
            content_height = _estimated_item_height(label, body, card_w - .3, 20, 17, 20)
            box_height = card_h - .24
            slot_height = card_h - .12 - (.12 + content_height + .2)
            required_slot_height = max(1.2, _card_image_label_height(filename or "", description, card_w - .54) + .12)
            if filename and slot_height >= required_slot_height:
                box_height = min(box_height, content_height + .04)
            elif filename:
                _warn(warnings, slide_no, kind,
                      f"{filename} の画像枠を置く空きが必要な高さの空きがありません。テキストを優先して画像なしで描画します")
                filename = None
            box = _textbox(slide, x + .15, start_y + .12, card_w - .3, box_height)
            p = box.text_frame.paragraphs[0]; p.text = label or body
            for run in p.runs: _font(run, 20, True)
            if label:
                p2 = box.text_frame.add_paragraph(); p2.text = body
                for run in p2.runs: _font(run, 17)
            shapes.append(box)
            if filename:
                slot_y = start_y + .12 + box_height + .2
                slot_h = start_y + card_h - .12 - slot_y
                shapes.extend(_draw_card_image_slot(slide, x + .15, slot_y, card_w - .3, slot_h,
                                                    filename, description, accent,
                                                    card_image_paths.get(i), warnings, slide_no))
            if i < n - 1:
                arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Cm(x + card_w + (gap - 1.0) / 2), Cm(start_y + (card_h - 1.8) / 2), Cm(1.0), Cm(1.8))
                arrow.fill.solid(); arrow.fill.fore_color.rgb = accent; arrow.line.fill.background(); shapes.append(arrow)
            if _estimate_overflow(f"{label}\n{body}", card_w - .3, card_h - .24, 20): _warn(warnings, slide_no, kind, f"カード内テキストが高さを超える見込みです ({len(label + body)}文字)")
    elif kind == "grid":
        try: cols = max(1, int(attrs.get("cols", "2")))
        except ValueError: return _draw_fallback(slide, block, warnings, slide_no)
        if "cols" in attrs and int(attrs["cols"]) < 1:
            return _draw_fallback(slide, block, warnings, slide_no)
        rows = math.ceil(len(items) / cols)
        gap_x, gap_y = (1.5, 1.2) if cols == 2 else (1.0, 0.6)
        card_w = 14.05 if cols == 2 else max(1.0, (BODY_W - gap_x * (cols - 1)) / cols)
        card_h = 5.9 if cols == 2 else max(.5, min(5.9, (body_h - gap_y * (rows - 1)) / rows))
        for i, (label, body) in enumerate(items):
            row, col = divmod(i, cols); x = BODY_X + col * (card_w + gap_x); y = body_y + row * (card_h + gap_y)
            card = _rounded_card(slide, x, y, card_w, card_h, accent); shapes.append(card)
            box = _textbox(slide, x + .25, y + .25, card_w - .5, card_h - .5); box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = box.text_frame.paragraphs[0]; p.text = label or body
            if label:
                p.alignment = PP_ALIGN.CENTER
            for run in p.runs: _font(run, 17)
            if label:
                p2 = box.text_frame.add_paragraph(); p2.alignment = PP_ALIGN.CENTER; p2.text = body
                for run in p2.runs: _font(run, 34)
            shapes.append(box)
            if _estimate_overflow(f"{label}\n{body}", card_w - .5, card_h - .5, 34): _warn(warnings, slide_no, kind, f"カード内テキストが高さを超える見込みです ({len(label + body)}文字)")
    elif kind == "cols3h":
        n = len(items); gap = .85; card_w = 9.3 if n == 3 else max(1.0, (BODY_W - gap * max(0,n-1))/max(1,n))
        item_heights = [_estimated_item_height(label, body, card_w - .4, 22, 17, 22)
                        for label, body in items]
        estimated = max(item_heights, default=0) + .3
        if size == "auto" and variant == "cards":
            image_required = [item_heights[i] + .54 + max(
                1.2, _card_image_label_height(item[2], item[3], card_w - .64) + .12)
                for i, item in enumerate(image_items) if i < len(item_heights) and item[2]]
            estimated = max(estimated, max(image_required, default=0))
        card_h = 9.0 if size == "fill" else min(9.0, max(4.2, estimated))
        for i, (label, body) in enumerate(items):
            y = body_y + (body_h - card_h) / 2
            x = BODY_X + i * (card_w + gap); card = _rounded_card(slide, x, y, card_w, card_h, accent); shapes.append(card)
            image = image_items[i] if i < len(image_items) else (label, body, None, "", False)
            filename, description = image[2], image[3]
            content_height = _estimated_item_height(label, body, card_w - .4, 22, 17, 22)
            box_height = card_h - .3
            slot_height = card_h - .15 - (.15 + content_height + .2)
            required_slot_height = max(1.2, _card_image_label_height(filename or "", description, card_w - .64) + .12)
            if filename and slot_height >= required_slot_height:
                box_height = min(box_height, content_height + .04)
            elif filename:
                _warn(warnings, slide_no, kind,
                      f"{filename} の画像枠を置く空きが必要な高さの空きがありません。テキストを優先して画像なしで描画します")
                filename = None
            box = _textbox(slide, x + .2, y + .15, card_w - .4, box_height)
            p = box.text_frame.paragraphs[0]; p.text = label or body
            for run in p.runs: _font(run, 22, True)
            if label:
                p2 = box.text_frame.add_paragraph(); p2.text = body
                for run in p2.runs: _font(run, 17)
            shapes.append(box)
            if filename:
                slot_y = y + .15 + box_height + .2
                slot_h = y + card_h - .15 - slot_y
                shapes.extend(_draw_card_image_slot(slide, x + .2, slot_y, card_w - .4, slot_h,
                                                    filename, description, accent,
                                                    card_image_paths.get(i), warnings, slide_no))
            if _estimate_overflow(f"{label}\n{body}", card_w - .4, card_h - .3, 22): _warn(warnings, slide_no, kind, f"カード内テキストが高さを超える見込みです ({len(label + body)}文字)")
    elif kind == "cols3v":
        pitch = body_h / len(items)
        row_h = max(2.0, pitch - 0.9)
        for i, (label, body) in enumerate(items):
            y = body_y + i * pitch + (pitch - row_h) / 2
            left = _textbox(slide, BODY_X, y, 7.8, row_h, label); right = _textbox(slide, BODY_X + 7.8, y, 21.2, row_h, body)
            left.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            right.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in left.text_frame.paragraphs:
                for run in p.runs: _font(run, 20, True)
            for p in right.text_frame.paragraphs:
                for run in p.runs: _font(run, 17)
            shapes.extend((left, right))
            if _estimate_overflow(label, 7.8, row_h, 20) or _estimate_overflow(body, 21.2, row_h, 17): _warn(warnings, slide_no, kind, f"行内テキストが高さを超える見込みです ({len(label + body)}文字)")
    elif kind == "compare":
        sections = []
        heading = None; bullets: List[str] = []
        for line in block.get("content", []):
            match = re.match(r"^\s*###\s+(.*)$", line)
            if match:
                if heading is not None: sections.append((heading, bullets))
                heading, bullets = match.group(1).strip(), []
            elif heading is not None and line.strip():
                item = ITEM_LINE.match(line)
                if not item:
                    return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
                bullets.append(item.group(1))
            elif heading is None and line.strip():
                return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
        if heading is not None: sections.append((heading, bullets))
        if len(sections) != 2:
            return _draw_fallback(slide, block, warnings, slide_no, body_y, body_h)
        for i, (title, bullet_lines) in enumerate(sections):
            x = BODY_X + i * 15.55
            band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(body_y), Cm(14.05), Cm(1.1))
            band.fill.solid(); band.fill.fore_color.rgb = accent; band.line.fill.background(); shapes.append(band)
            box = _textbox(slide, x + .15, body_y + .05, 13.75, 1.0, title); box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in box.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER
                for run in p.runs: _font(run, 20, True, RGBColor(255,255,255))
            shapes.append(box)
            content_height = min(body_h - 1.3, max(.8, len(bullet_lines) * .75))
            bullet_text = "\n".join(bullet_lines)
            if _estimate_text_height(bullet_text, 13.85, 17) > body_h - 1.3:
                _warn(warnings, slide_no, kind,
                      f"カード内テキストが高さを超える見込みです ({len(bullet_text)}文字)")
            content = _textbox(slide, x + .1, body_y + 1.2, 13.85, content_height)
            for j, text in enumerate(bullet_lines):
                p = content.text_frame.paragraphs[0] if j == 0 else content.text_frame.add_paragraph()
                p.text = "• " + text; p.font.name = FONT_NAME; p.font.size = Pt(17)
            shapes.append(content)
    elif kind == "band":
        y, h = body_y + body_h - 1.6, 1.6
        band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(BODY_X), Cm(y), Cm(BODY_W), Cm(h))
        band.fill.solid(); band.fill.fore_color.rgb = accent; band.line.fill.background(); shapes.append(band)
        box = _textbox(slide, BODY_X + .2, y + .1, BODY_W - .4, h - .2, raw); box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in box.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for run in p.runs: _font(run, 20, True, RGBColor(255,255,255))
        shapes.append(box)

    for shape in shapes:
        left, top = shape.left / 360000, shape.top / 360000
        right, bottom = (shape.left + shape.width) / 360000, (shape.top + shape.height) / 360000
        if left < BODY_X - .01 or top < body_y - .01 or right > BODY_X + BODY_W + .01 or bottom > body_y + body_h + .01:
            _warn(warnings, slide_no, kind, "描画内容が本文エリアを超過しています")
            break
    return shapes


def _front_matter(qmd_path: Path) -> str:
    text = qmd_path.read_text(encoding="utf-8")
    match = re.match(r"\A---[ \t]*\r?\n(.*?)\r?\n---[ \t]*(?:\r?\n|\Z)", text, re.DOTALL)
    return match.group(1) if match else ""


def _yaml_scalar(front: str, key: str) -> Optional[str]:
    match = re.search(rf"(?m)^{re.escape(key)}\s*:\s*(.*?)\s*$", front)
    if not match:
        return None
    raw = match.group(1).strip()
    if not raw or raw in {"|", ">", "|-", ">-"}:
        return None
    if raw.startswith('"'):
        try:
            value = ast.literal_eval(raw)
            return value if isinstance(value, str) and value.strip() else None
        except (SyntaxError, ValueError):
            return None
    if raw.startswith("'") and raw.endswith("'"):
        value = raw[1:-1].replace("''", "'")
    else:
        value = re.split(r"\s+#", raw, maxsplit=1)[0].strip()
    return value or None


def _shape_placeholder_type(shape) -> Optional[int]:
    if not getattr(shape, "is_placeholder", False):
        return None
    try:
        return int(shape.placeholder_format.type)
    except (AttributeError, TypeError, ValueError):
        return None


def _cover_slide(presentation):
    candidates = []
    for slide in presentation.slides:
        layout_types = {
            _shape_placeholder_type(shape)
            for shape in slide.slide_layout.shapes
        }
        if layout_types.intersection(TITLE_TYPES) and SUBTITLE_TYPE in layout_types:
            candidates.append(slide)
    return candidates[0] if len(candidates) == 1 else None


def _set_placeholder(
    slide,
    placeholder_type: int,
    text: Optional[str],
    label: str,
    warnings: List[str],
    explicit_dark_color: bool = False,
) -> None:
    placeholders = [
        shape for shape in slide.shapes
        if _shape_placeholder_type(shape) == placeholder_type
    ]
    if not placeholders:
        warnings.append(f"表紙{label}プレースホルダーがありません")
        return
    shape = placeholders[0]
    has_text = getattr(shape, "has_text_frame", False) and shape.text.strip()
    if not has_text:
        if not text:
            warnings.append(f"表紙{label}を取得できず置けませんでした")
            return
        shape.text = text
    if explicit_dark_color:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                # Preserve an intentional explicit color (including white),
                # while replacing inherited theme color that can resolve to
                # white on templates with a light cover background.
                if run.font.color.type is None:
                    run.font.color.theme_color = MSO_THEME_COLOR.DARK_1


def ensure_cover_title(presentation, title: Optional[str], subtitle: Optional[str]) -> List[str]:
    warnings: List[str] = []
    slide = _cover_slide(presentation)
    if slide is None:
        # A deck without an unambiguous Title Slide layout has nothing safe to
        # repair. Do not guess based on slide order.
        warnings.append("Title Slide レイアウトを特定できず表紙タイトルを置けませんでした")
        return warnings

    title_types = {
        _shape_placeholder_type(shape)
        for shape in slide.shapes
        if _shape_placeholder_type(shape) in TITLE_TYPES
    }
    if not title_types:
        warnings.append("表紙タイトルプレースホルダーがありません")
    for placeholder_type in sorted(title_types):
        _set_placeholder(
            slide,
            placeholder_type,
            title,
            "タイトル",
            warnings,
            explicit_dark_color=True,
        )
    _set_placeholder(slide, SUBTITLE_TYPE, subtitle, "サブタイトル", warnings)
    return warnings


def _unsupported_image_warnings(qmd_path: Path) -> List[str]:
    warnings: List[str] = []
    in_front_matter = False
    fence_char = ""
    fence_size = 0
    for index, line in enumerate(qmd_path.read_text(encoding="utf-8").splitlines()):
        stripped = line.strip()
        if index == 0 and stripped == "---":
            in_front_matter = True
            continue
        if in_front_matter:
            if stripped == "---":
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
        match = IMAGE_LINE.match(line)
        if not match:
            continue
        target = match.group("target").strip()
        if target.startswith("<") and target.endswith(">"):
            target = target[1:-1]
        else:
            target = target.split(None, 1)[0]
        target = re.sub(r"\\([ !#$%&'()*+,\-./:;<=>?@\[\\\]^_`{|}~])", r"\1", target)
        if target:
            warning = f"{UNSUPPORTED_IMAGE_WARNING}: {target}"
            if warning not in warnings:
                warnings.append(warning)
    return warnings


def generate(
    pptx_path: Path,
    qmd_path: Path,
    style_path: Path,
) -> List[str]:
    """Apply M7 post-render guarantees and return warnings."""
    pptx_path = Path(pptx_path)
    qmd_path = Path(qmd_path)
    style_path = Path(style_path)
    qmd_text = qmd_path.read_text(encoding="utf-8").removeprefix("\ufeff")
    front_match = re.match(r"\A---[ \t]*\r?\n(.*?)\r?\n---[ \t]*(?:\r?\n|\Z)", qmd_text, re.DOTALL)
    if front_match and re.search(r"(?m)^md-slide-tool-format\s*:\s*['\"]?freeform-v1['\"]?\s*(?:#.*)?$", front_match.group(1)):
        from freeform_pptx import generate as generate_freeform
        return generate_freeform(pptx_path, qmd_path)

    front = _front_matter(qmd_path)
    deck_metadata_path = qmd_path.parent / "deck.json"
    try:
        import json
        deck_metadata = json.loads(deck_metadata_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        deck_metadata = {}
    selection = deck_metadata.get("template_selection") if isinstance(deck_metadata, dict) else None
    if selection is not None and (_yaml_scalar(front, "title") or _yaml_scalar(front, "subtitle")):
        # Validate the selected cover on an in-memory presentation before M6
        # can save any added pattern shapes into the source PPTX.
        preflight = Presentation(str(pptx_path))
        from freeform_pptx import apply_template_selection
        apply_template_selection(preflight, selection)
        ensure_cover_title(
            preflight,
            _yaml_scalar(front, "title"),
            _yaml_scalar(front, "subtitle"),
        )
        if _cover_slide(preflight) is None:
            raise RuntimeError(
                "表紙レイアウトを一意に特定できず、title/subtitle と本文ページを安全に配置できません"
            )

    # Pattern divs are removed from the temporary Quarto input. Rebuild them
    # with the existing style-driven M6 renderer so plain `label | body` rows
    # retain their card/text/arrow roles and template colors.
    m6_parts: set[str] = set()
    m6_warnings: List[str] = []
    try:
        import m6_generate
        from m6_style import PARTS, ROLES, parse_style, part_is_usable

        style = parse_style(style_path.read_text(encoding="utf-8")) if style_path.is_file() else {}
        parsed_slides = m6_generate.parse_qmd(qmd_text)
        m7_image_parts = {
            pattern.part
            for source in parsed_slides
            for pattern in source.patterns
            if _pattern_has_m7_card_image(pattern)
        }
        usable_parts = {
            pattern.part
            for source in parsed_slides
            for pattern in source.patterns
            if pattern.part in PARTS and pattern.part not in m7_image_parts
            and part_is_usable(style, pattern.part)
        }
        complete_layout = bool(style.get("frame")) and all(
            all(key in style.get(f"{part}.{role}", {}) for key in ("x", "y", "w", "h"))
            for part in usable_parts
            for role in ROLES[part]
            if role not in {"image", "icon", "underline"}
        )
        if not complete_layout:
            usable_parts.clear()
        for source in parsed_slides:
            for pattern in source.patterns:
                if pattern.part in usable_parts:
                    m6_parts.add(pattern.part)
        uses_auto_band = any("band-text" in source.attrs for source in parsed_slides)
        if m6_parts or (uses_auto_band and complete_layout and "band" in PARTS
                        and part_is_usable(style, "band")):
            captured = io.StringIO()
            with contextlib.redirect_stdout(captured):
                m6_generate.generate(pptx_path, qmd_path, style_path, skip_parts=m7_image_parts)
            m6_warnings = [
                line.removeprefix("[WARN] ")
                for line in captured.getvalue().splitlines()
                if line.startswith("[WARN] ")
            ]
    except (ImportError, OSError, ValueError) as exc:
        raise RuntimeError(f"Could not render M6 pattern content: {exc}") from exc

    presentation = Presentation(str(pptx_path))
    try:
        deck_metadata = json.loads(deck_metadata_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        deck_metadata = {}
    selection = deck_metadata.get("template_selection") if isinstance(deck_metadata, dict) else None
    if selection is not None:
        from freeform_pptx import apply_template_selection
        apply_template_selection(presentation, selection)
    selected_master = (presentation.slide_masters[selection["master_index"]]
                       if isinstance(selection, dict) and isinstance(selection.get("master_index"), int)
                       and 0 <= selection["master_index"] < len(presentation.slide_masters) else None)
    warnings = list(m6_warnings)
    warnings.extend(ensure_cover_title(
        presentation,
        _yaml_scalar(front, "title"),
        _yaml_scalar(front, "subtitle"),
    ))
    if (selection is not None
            and (_yaml_scalar(front, "title") or _yaml_scalar(front, "subtitle"))
            and _cover_slide(presentation) is None):
        raise RuntimeError(
            "表紙レイアウトを一意に特定できず、title/subtitle と本文ページを安全に配置できません"
        )
    blocks = [block for block in _parse_qmd_blocks(qmd_path, style_path)
              if block["kind"] not in m6_parts]
    ordinary_lines = _ordinary_body_line_counts(qmd_path)
    if blocks:
        accent = _accent_color(presentation, selected_master)
        cover = _cover_slide(presentation)
        # Quarto may add a cover slide before the QMD's first ## slide.
        offset = 1 if cover is not None else 0
        by_slide: Dict[int, List[dict]] = {}
        for block in blocks:
            by_slide.setdefault(block["slide_index"] + offset, []).append(block)
        for slide_index, slide_blocks in by_slide.items():
            if slide_index >= len(presentation.slides):
                for block in slide_blocks:
                    _warn(warnings, slide_index + 1, block["kind"],
                          f"対応するスライドがなく本文を描画できませんでした。未配置内容: {_block_content_text(block)}")
                continue
            slide = presentation.slides[slide_index]
            if accent is None:
                for block in slide_blocks:
                    _warn(warnings, slide_index + 1, block["kind"],
                          "テンプレートのマスター帯色とテーマ accent1 を読めず描画できません。未配置内容: "
                          + _block_content_text(block))
                continue
            body_y, body_h = ((BODY_WITH_TEXT_Y, BODY_WITH_TEXT_H)
                              if ordinary_lines.get(slide_index - offset, 0) else (BODY_Y, BODY_H))
            line_count = ordinary_lines.get(slide_index - offset, 0)
            if line_count * 1.0 > BODY_WITH_TEXT_Y - BODY_Y:
                _warn(warnings, slide_index + 1, "本文", "通常本文が多く、ブロックと重なるおそれがあります")
            start_shape = len(slide.shapes)
            block_shapes = []
            for block in slide_blocks:
                shapes = _draw_block(slide, block, accent, warnings, slide_index + 1, body_y, body_h,
                                     deck_dir=qmd_path.parent)
                if shapes:
                    block_shapes.append((block, shapes))
            for slot_block, shapes in block_shapes:
                if slot_block["kind"] != "slot" or not shapes:
                    continue
                slot = shapes[0]
                for other, other_shapes in block_shapes:
                    if other is slot_block:
                        continue
                    candidates = other_shapes[:1] if other["kind"] == "slot" else other_shapes
                    if any(slot.left < shape.left + shape.width and slot.left + slot.width > shape.left
                           and slot.top < shape.top + shape.height and slot.top + slot.height > shape.top
                           for shape in candidates):
                        _warn(warnings, slide_index + 1, "slot", f"slot が {other['kind']} の図形と重なります")
            for band_block, band_shapes in block_shapes:
                if band_block["kind"] != "band":
                    continue
                left = min(s.left for s in band_shapes); top = min(s.top for s in band_shapes)
                right = max(s.left + s.width for s in band_shapes); bottom = max(s.top + s.height for s in band_shapes)
                for other, other_shapes in block_shapes:
                    if other is band_block:
                        continue
                    oleft = min(s.left for s in other_shapes); otop = min(s.top for s in other_shapes)
                    oright = max(s.left + s.width for s in other_shapes); obottom = max(s.top + s.height for s in other_shapes)
                    if left < oright and right > oleft and top < obottom and bottom > otop:
                        _warn(warnings, slide_index + 1, "band", f"band が {other['kind']} の描画と重なります")
            drawn_shapes = list(slide.shapes)[start_shape:]
            slide_width = int(presentation.slide_width)
            slide_height = int(presentation.slide_height)
            for shape in drawn_shapes:
                if (shape.left < 0 or shape.top < 0
                        or shape.left + shape.width > slide_width
                        or shape.top + shape.height > slide_height):
                    _warn(warnings, slide_index + 1, "図形",
                          f"{shape.name} がスライド範囲（{slide_width / 360000:.2f} × {slide_height / 360000:.2f}cm）を超過しています")
            tops = [shape.top for shape in drawn_shapes if shape.height > 0]
            bottom = max((shape.top + shape.height for shape in drawn_shapes if shape.height > 0), default=0)
            top = min(tops, default=0)
            content_height = (bottom - top) / 360000 if tops else 0
            if content_height < body_h * 0.4:
                names = ", ".join(block["kind"] for block in slide_blocks)
                _warn(warnings, slide_index + 1, names,
                      "描画範囲が本文エリアの40%未満で、大きな空白域があります。この空白は画像スロットの配置候補です")
    # Placeholder and generated drawings are persisted together.
    presentation.save(str(pptx_path))

    warnings.extend(_unsupported_image_warnings(qmd_path))
    return warnings
