"""Generate native PowerPoint shapes for M6 pattern divs."""

from __future__ import annotations

import re
import sys
import math
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Cm, Pt

try:
    from m6_style import PARTS, ROLES, parse_style, part_is_usable
except ImportError:
    from .m6_style import PARTS, ROLES, parse_style, part_is_usable

EMU_PER_CM = 360000
IMAGE_RE = re.compile(r"!\[(.*?)\]\(([^)]+)\)")
FENCE_RE = re.compile(r"^\s*(`{3,}|~{3,})")
DIV_RE = re.compile(r"^\s*:::\s*\{\.(?P<part>[\w-]+)(?P<attrs>[^}]*)\}\s*$")
HEADING_RE = re.compile(r"^##\s+(.+?)\s*$")
ATTR_RE = re.compile(r"([\w-]+)=(?:\"([^\"]*)\"|'([^']*)'|([^\s]+))")


@dataclass
class Pattern:
    part: str
    attrs: dict[str, str]
    rows: list[str]


@dataclass
class Slide:
    index: int
    title: str
    attrs: dict[str, str]
    patterns: list[Pattern] = field(default_factory=list)


def warn(slide: int, part: str, message: str) -> None:
    print(f"[WARN] slide {slide} {part}: {message}")


def attrs(text: str) -> dict[str, str]:
    return {m.group(1): next((v for v in m.groups()[1:] if v is not None), "") for m in ATTR_RE.finditer(text)}


def parse_qmd(text: str) -> list[Slide]:
    slides: list[Slide] = []
    current: Slide | None = None
    in_front = False
    fence = ""
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]
        if i == 0 and line.strip() == "---":
            in_front = True
            i += 1
            continue
        if in_front:
            if line.strip() == "---":
                in_front = False
            i += 1
            continue
        fm = FENCE_RE.match(line)
        if fence:
            if fm and fm.group(1)[0] == fence[0] and len(fm.group(1)) >= len(fence):
                fence = ""
            i += 1
            continue
        if fm:
            fence = fm.group(1)
            i += 1
            continue
        hm = HEADING_RE.match(line)
        if hm:
            raw = hm.group(1)
            am = re.search(r"\s+\{([^{}]*)\}\s*$", raw)
            current = Slide(len(slides) + 1, raw[:am.start()].strip() if am else raw,
                            attrs(am.group(1)) if am else {})
            slides.append(current)
            i += 1
            continue
        dm = DIV_RE.match(line)
        if dm and current:
            part = dm.group("part")
            block: list[str] = []
            j = i + 1
            while j < len(lines) and lines[j].strip() != ":::":
                block.append(lines[j])
                j += 1
            if j < len(lines):
                if part != "notes":
                    current.patterns.append(Pattern(part, attrs(dm.group("attrs")), block))
                i = j + 1
                continue
        i += 1
    return slides


def cm(value: float) -> int:
    return int(round(value * EMU_PER_CM))


def role_box(style: dict[str, dict[str, Any]], part: str, role: str) -> dict[str, float] | None:
    data = style.get(f"{part}.{role}")
    if not data or "w" not in data or "h" not in data:
        return None
    result = {k: float(data[k]) for k in ("x", "y", "w", "h") if k in data}
    if role in {"card", "bar", "band", "divider"}:
        result.setdefault("x", 0.0)
        result.setdefault("y", 0.0)
    return result


def baseline(style: dict[str, dict[str, Any]], part: str) -> tuple[float, float, float, float] | None:
    boxes = [role_box(style, part, role) for role in ROLES[part]]
    boxes = [b for b in boxes if b and "x" in b and "y" in b]
    if not boxes:
        return None
    left, top = min(b["x"] for b in boxes), min(b["y"] for b in boxes)
    right = max(b["x"] + b["w"] for b in boxes)
    bottom = max(b["y"] + b["h"] for b in boxes)
    return left, top, right - left, bottom - top


def placed_box(box: dict[str, float], frame_box: dict[str, float],
               frame_target: tuple[int, int, int, int], part: str,
               role: str, slide_no: int) -> tuple[int, int, int, int] | None:
    """Place an inner role at its reference offset and clip it on all sides."""
    x = frame_target[0] + cm(box["x"] - frame_box["x"])
    y = frame_target[1] + cm(box["y"] - frame_box["y"])
    w, h = cm(box["w"]), cm(box["h"])
    clipped = clamp_box((x, y, w, h), frame_target)
    if clipped != (x, y, w, h):
        warn(slide_no, part, f"{role} role clipped to fit its frame")
    if clipped is None:
        warn(slide_no, part, f"{role} role is outside its frame and was omitted")
        return None
    return clipped


def clamp_box(box: tuple[int, int, int, int], bounds: tuple[int, int, int, int]) -> tuple[int, int, int, int] | None:
    """Intersect a shape with bounds, moving its origin when it crosses the top or left edge."""
    x, y, w, h = box
    bx, by, bw, bh = bounds
    left, top = max(x, bx), max(y, by)
    right, bottom = min(x + w, bx + bw), min(y + h, by + bh)
    if right <= left or bottom <= top:
        return None
    return left, top, right - left, bottom - top


def style_value(style: dict[str, dict[str, Any]], part: str, role: str, key: str, default: Any = None) -> Any:
    return style.get(f"{part}.{role}", {}).get(key, default)


def set_shape_name(shape, name: str) -> None:
    try:
        shape.name = name[:240]
    except Exception:
        pass


def color(value: str) -> RGBColor:
    return RGBColor.from_string(value.lstrip("#"))


THEME_COLORS = {
    "dk1": MSO_THEME_COLOR.DARK_1, "lt1": MSO_THEME_COLOR.LIGHT_1,
    "dk2": MSO_THEME_COLOR.DARK_2, "lt2": MSO_THEME_COLOR.LIGHT_2,
    "tx1": MSO_THEME_COLOR.TEXT_1, "bg1": MSO_THEME_COLOR.BACKGROUND_1,
    "tx2": MSO_THEME_COLOR.TEXT_2, "bg2": MSO_THEME_COLOR.BACKGROUND_2,
    **{f"accent{i}": getattr(MSO_THEME_COLOR, f"ACCENT_{i}") for i in range(1, 7)},
    "hlink": MSO_THEME_COLOR.HYPERLINK, "folhlink": MSO_THEME_COLOR.FOLLOWED_HYPERLINK,
}


def apply_color(color_format, value: str) -> None:
    if value.startswith("theme:"):
        token = value[6:]
        scheme, marker, brightness = token.partition("@")
        color_format.theme_color = THEME_COLORS[scheme.lower()]
        if marker:
            color_format.brightness = float(brightness)
    else:
        color_format.rgb = color(value)


def shape_color(style, part: str, role: str) -> str:
    value = style_value(style, part, role, "fill")
    if not value or value == "none":
        value = style_value(style, part, role, "border-color", "#404040")
    return value


def draw_frame(slide, part: str, role: str, box: tuple[int, int, int, int], style, name: str):
    data = style.get(f"{part}.{role}", {})
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if data.get("radius", 0) else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, *box)
    set_shape_name(shape, name)
    if shape_type == MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE:
        try:
            shape.adjustments[0] = min(1.0, max(0.0, float(data["radius"])))
        except (IndexError, KeyError, TypeError, ValueError):
            pass
    if data.get("fill", "none") == "none":
        shape.fill.background()
    else:
        shape.fill.solid()
        apply_color(shape.fill.fore_color, data["fill"])
    width = float(data.get("border-width", 0))
    if width <= 0:
        shape.line.fill.background()
    else:
        apply_color(shape.line.color, data.get("border-color", "#404040"))
        shape.line.width = Pt(width)
    return shape


def draw_text(slide, text: str, part: str, role: str, box, style, name: str, slide_no: int) -> int:
    if not text.strip():
        return 0
    shape = slide.shapes.add_textbox(*box)
    set_shape_name(shape, name)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Cm(0.04)
    tf.margin_right = Cm(0.04)
    tf.margin_top = Cm(0.02)
    tf.margin_bottom = Cm(0.02)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    lines = text.split("\n")
    for index, line in enumerate(lines):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.text = line
        props = style.get(f"{part}.{role}", {})
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}.get(props.get("align", "left"), PP_ALIGN.LEFT)
        for run in p.runs:
            run.font.size = Pt(float(props.get("font-size", 28 if role == "title" else 24 if role == "heading" else 18)))
            run.font.bold = bool(props.get("font-bold", role in {"title", "heading"}))
            if props.get("font-name"):
                run.font.name = props["font-name"]
            if props.get("font-color"):
                apply_color(run.font.color, props["font-color"])
    font_size = float(style_value(style, part, role, "font-size", 28 if role == "title" else 24 if role == "heading" else 18))
    width_pt = box[2] / 12700
    line_count = 0
    for line in lines:
        text_width = sum(font_size if unicodedata.east_asian_width(char) in {"F", "W"} else font_size * 0.5
                         for char in line)
        line_count += max(1, math.ceil(text_width / max(0.01, width_pt)))
    line_height_emu = font_size * 1.2 * 12700
    fitted_lines = int(box[3] // line_height_emu)
    excess = max(0, int(line_count * line_height_emu - box[3])) if line_count > fitted_lines else 0
    if excess:
        warn(slide_no, part, f"{role} text may overflow its allocated box")
    return excess


def parse_image(text: str) -> tuple[str, str] | None:
    match = IMAGE_RE.search(text)
    return (match.group(1), match.group(2)) if match else None


def split_row(line: str) -> list[str]:
    line = re.sub(r"^\s*(?:[-*+]\s+|\d+[.)]\s+)", "", line.strip())
    return [v.strip() for v in line.split("|")]


def part_items(pattern: Pattern) -> list[tuple[str, str, str]]:
    rows = [line.strip() for line in pattern.rows if line.strip()]
    if pattern.part == "band":
        return [("", "", " ".join(rows))]
    result = []
    for line in rows:
        cols = split_row(line)
        if pattern.part in {"flowv", "flowh", "triangle"}:
            if len(cols) >= 1:
                result.append(("", cols[0], cols[1] if len(cols) > 1 else ""))
        elif pattern.part == "compare":
            continue
        else:
            img = parse_image(cols[0]) if cols else None
            title_col = 1 if img else 0
            body_col = title_col + 1
            result.append(((img[1] if img else ""), cols[title_col] if len(cols) > title_col else "",
                           cols[body_col] if len(cols) > body_col else ""))
    return result


def compare_columns(pattern: Pattern) -> list[tuple[str, str, str, str]]:
    columns = []
    heading = ""
    body: list[str] = []
    image = ""
    image_alt = ""
    def save():
        if heading or body or image:
            columns.append((heading, "\n".join(body), image, image_alt))
    for raw in pattern.rows:
        line = raw.strip()
        if line.startswith("### "):
            save()
            heading, body, image, image_alt = line[4:].strip(), [], "", ""
        elif (im := parse_image(line)):
            image_alt, image = im
        elif line.startswith(("- ", "* ", "+ ")):
            body.append(line[2:].strip())
        elif line:
            body.append(line)
    save()
    return columns[:2]


def element_counts(part: str, count: int, slide_no: int) -> int:
    if part in {"cols3v", "cols3h", "flowh", "triangle"} and count != 3:
        warn(slide_no, part, f"expected 3 elements; rendering first 3")
        return min(count, 3)
    if part == "flowv" and not 2 <= count <= 6:
        warn(slide_no, part, "flowv accepts 2 to 6 elements; truncating to that range")
        return min(count, 6)
    return count


def grid_shape(count: int, override: int | None = None) -> tuple[int, int]:
    if override is not None:
        return override, (count + override - 1) // override
    if count == 2: return 2, 1
    if count == 3: return 3, 1
    if count == 4: return 2, 2
    if count <= 6: return 3, 2
    if count <= 8: return 4, 2
    if count == 9: return 3, 3
    return 4, (count + 3) // 4


def draw_pattern(ppt_slide, pattern: Pattern, style, target, qmd_dir: Path, slide_no: int) -> bool:
    part = pattern.part
    if part not in PARTS or part in {"cover", "toc"}:
        warn(slide_no, part, "unknown pattern; rendered as ordinary content")
        return False
    if "frame" not in style:
        warn(slide_no, part, "frame selector is missing; rendered as ordinary content")
        return False
    if not part_is_usable(style, part):
        warn(slide_no, part, "part or role selector / frame geometry is missing; rendered as ordinary content")
        return False
    items = part_items(pattern)
    columns_data = compare_columns(pattern) if part == "compare" else []
    if part == "compare":
        count = 2
        if len(columns_data) != 2:
            warn(slide_no, part, "compare expects two ### columns; available columns will be rendered")
            count = len(columns_data)
    else:
        count = len(items)
    if count == 0 and part != "band":
        warn(slide_no, part, "no elements to render")
        return True
    count = element_counts(part, count, slide_no) if part != "compare" else count
    if part != "compare": items = items[:count]
    boxes = [role_box(style, part, r) for r in ROLES[part]]
    fixed = {"card", "bar", "band", "divider"}
    for role, box in zip(ROLES[part], boxes):
        if role in fixed and box is None:
            warn(slide_no, part, f"required frame role {role} lacks w/h; rendered as ordinary content")
            return False
        if role not in fixed and (box is None or not all(key in box for key in ("x", "y", "w", "h"))):
            warn(slide_no, part, f"role {role} lacks x/y/w/h; role omitted")
    base = baseline(style, part)
    if not base or base[2] <= 0 or base[3] <= 0:
        warn(slide_no, part, "no usable role geometry; rendered as ordinary content")
        return False
    gap = float(style.get(part, {}).get("gap-x", 0.8))
    gap_y = float(style.get(part, {}).get("gap-y", 0.8))
    tx, ty, tw, th = target
    count_for_layout = max(1, count)
    override = None
    if part == "grid" and "cols" in pattern.attrs:
        try:
            override = int(pattern.attrs["cols"])
            if override < 1:
                raise ValueError
        except ValueError:
            warn(slide_no, part, "cols must be a positive integer; using the default")
            override = None
    if part == "flowv":
        cols, rows = 1, count_for_layout
    elif part == "cols3h":
        cols, rows = 1, count_for_layout
    else:
        cols, rows = grid_shape(count_for_layout, override) if part == "grid" else (count_for_layout, 1)
    cell_w = tw if part == "cols3h" else (tw - cm(gap) * (cols - 1)) / cols
    cell_h = (th - cm(gap_y) * (rows - 1)) / rows if part in {"grid", "flowv", "cols3h"} else th
    frame_role = next((r for r in ("card", "bar", "band") if r in ROLES[part]), None)
    frame_style = role_box(style, part, frame_role) if frame_role else None
    triangle_scale = 1.0
    triangle_card_boxes: list[tuple[int, int, int, int]] = []
    if part == "triangle" and frame_style:
        triangle_scale = min(1.0, tw / max(1, 2 * cm(frame_style["w"])),
                             th / max(1, 2 * cm(frame_style["h"])))
        card_w, card_h = int(cm(frame_style["w"]) * triangle_scale), int(cm(frame_style["h"]) * triangle_scale)
        triangle_card_boxes = [
            (tx + (tw - card_w) // 2, ty, card_w, card_h),
            (tx, ty + th - card_h, card_w, card_h),
            (tx + tw - card_w, ty + th - card_h, card_w, card_h),
        ]
    triangle_centers: list[tuple[int, int]] = []
    for index in range(count):
        row, col = divmod(index, cols)
        cell = (tx + int(col * (cell_w + cm(gap))), ty + int(row * (cell_h + cm(gap_y))), int(cell_w), int(cell_h))
        if part == "triangle" and index < len(triangle_card_boxes):
            cell = triangle_card_boxes[index]
            triangle_centers.append((cell[0] + cell[2] // 2, cell[1] + cell[3] // 2))
        element = index + 1
        if part == "compare":
            heading, body, image_path, image_alt = columns_data[index]
            item = (image_path, heading, body)
        else:
            item = items[index] if index < len(items) else ("", "", "")
        image_path, title, body = item
        overflow_entries: list[tuple[float, int]] = []
        for role, rbox in zip(ROLES[part], boxes):
            if rbox is None or not all(k in rbox for k in ("x", "y", "w", "h")):
                continue
            if role == "arrow":
                if part == "triangle":
                    continue
                if index >= count - 1:
                    continue
                if part == "flowv":
                    rb = (cell[0] + (cell[2] - cm(rbox["w"])) // 2,
                          cell[1] + cell[3] + (cm(gap_y) - cm(rbox["h"])) // 2,
                          cm(rbox["w"]), cm(rbox["h"]))
                else:
                    rb = (cell[0] + cell[2] + (cm(gap) - cm(rbox["w"])) // 2,
                          cell[1] + (cell[3] - cm(rbox["h"])) // 2,
                          cm(rbox["w"]), cm(rbox["h"]))
            elif role in {"card", "bar", "band"}:
                rb = (cell[0], cell[1], cell[2], cell[3])
            elif part == "compare":
                col_width = (tw - cm(gap)) / 2
                col_x = tx + index * (col_width + cm(gap))
                if role == "divider":
                    rb = (tx + (tw - cm(rbox["w"])) // 2, ty, cm(rbox["w"]), th)
                else:
                    heading_box = role_box(style, part, "heading")
                    offset_x = rbox["x"] - (heading_box["x"] if heading_box else base[0])
                    rb = (col_x + cm(offset_x), ty + cm(rbox["y"] - base[1]),
                          min(cm(rbox["w"]), col_width), min(cm(rbox["h"]), th))
            elif frame_style:
                target_frame = (cell[0], cell[1], cell[2], cell[3])
                if part == "triangle":
                    transformed = (
                        cell[0] + int(cm(rbox["x"] - frame_style["x"]) * triangle_scale),
                        cell[1] + int(cm(rbox["y"] - frame_style["y"]) * triangle_scale),
                        int(cm(rbox["w"]) * triangle_scale), int(cm(rbox["h"]) * triangle_scale),
                    )
                    clipped = clamp_box(transformed, target_frame)
                    if clipped != transformed:
                        warn(slide_no, part, f"{role} role clipped to fit its frame")
                    if clipped is None:
                        warn(slide_no, part, f"{role} role is outside its frame and was omitted")
                        continue
                else:
                    clipped = placed_box(rbox, frame_style, target_frame, part, role, slide_no)
                if clipped is None:
                    continue
                rb = clipped
            else:
                # Unframed roles (arrows and compare decoration) retain reference size.
                rb = (cell[0] + cm(rbox["x"] - base[0]), cell[1] + cm(rbox["y"] - base[1]), cm(rbox["w"]), cm(rbox["h"]))
            if part == "compare" and role != "divider":
                col_bounds = (int(col_x), ty, int(col_width), th)
                clipped = clamp_box(rb, col_bounds)
                if clipped != rb:
                    warn(slide_no, part, f"{role} role clipped to fit its column")
                if clipped is None:
                    warn(slide_no, part, f"{role} role is outside its column and was omitted")
                    continue
                rb = clipped
            if role not in {"card", "bar", "band", "arrow", "underline", "divider"}:
                shift_y = sum(amount for anchor_y, amount in overflow_entries if rbox["y"] > anchor_y)
                if shift_y:
                    shifted_y = rb[1] + shift_y
                    if frame_style and part != "compare":
                        frame_bottom = cell[1] + cell[3]
                        if shifted_y + rb[3] > frame_bottom:
                            warn(slide_no, part, f"{role} shifted below its frame and was clipped")
                            rb = (rb[0], shifted_y, rb[2], max(0, frame_bottom - shifted_y))
                        else:
                            rb = (rb[0], shifted_y, rb[2], rb[3])
                    else:
                        rb = (rb[0], shifted_y, rb[2], rb[3])
                if rb[2] <= 0 or rb[3] <= 0:
                    continue
            if part == "compare" and role != "divider":
                col_bounds = (int(col_x), ty, int(col_width), th)
                clipped = clamp_box(rb, col_bounds)
                if clipped != rb:
                    warn(slide_no, part, f"{role} role clipped to fit its column")
                if clipped is None:
                    warn(slide_no, part, f"{role} role is outside its column and was omitted")
                    continue
                rb = clipped
            allocation = (tx, ty, tw, th)
            clipped = clamp_box(rb, allocation)
            if clipped != rb:
                warn(slide_no, part, f"{role} role clipped to fit its part allocation")
            if clipped is None:
                warn(slide_no, part, f"{role} role is outside its part allocation and was omitted")
                continue
            rb = clipped
            name = f"ms6:{part}:{role}" if part == "band" else f"ms6:{part}:{element}:{role}"
            if role in {"card", "bar", "band"}:
                draw_frame(ppt_slide, part, role, rb, style, name)
            elif role in {"title", "heading"}:
                excess = draw_text(ppt_slide, title, part, role, rb, style, name, slide_no)
                if excess:
                    overflow_entries.append((rbox["y"], excess))
            elif role in {"body", "text"}:
                contents = body.replace(" / ", "\n") if part == "cols3h" else body
                excess = draw_text(ppt_slide, contents, part, role, rb, style, name, slide_no)
                if excess:
                    overflow_entries.append((rbox["y"], excess))
            elif role in {"image", "icon"}:
                if image_path:
                    path = (qmd_dir / image_path).resolve()
                    if path.is_file():
                        pic = ppt_slide.shapes.add_picture(str(path), *rb)
                        set_shape_name(pic, name)
                    else:
                        warn(slide_no, part, f"image not found: {image_path}")
            elif role == "underline":
                draw_frame(ppt_slide, part, role, rb, style, name)
            elif role == "divider":
                if index > 0:
                    continue
                shape = ppt_slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, *rb)
                set_shape_name(shape, f"ms6:{part}:{role}")
                shape.fill.solid(); apply_color(shape.fill.fore_color, shape_color(style, part, role))
                shape.line.fill.background()
            elif role == "arrow" and index < count - 1:
                # The arrow's own style coordinates define a native chevron/arrow box.
                shape = ppt_slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW if part == "flowh" else MSO_AUTO_SHAPE_TYPE.DOWN_ARROW, *rb)
                set_shape_name(shape, name)
                shape.fill.solid(); apply_color(shape.fill.fore_color, shape_color(style, part, role))
                shape.line.fill.background()
    if part == "triangle" and len(triangle_centers) == 3:
        arrow_box = role_box(style, part, "arrow")
        if arrow_box:
            arrow_w, arrow_h = cm(arrow_box["w"]), cm(arrow_box["h"])
            for index, (start, end) in enumerate(((triangle_centers[0], triangle_centers[1]),
                                                   (triangle_centers[1], triangle_centers[2]),
                                                   (triangle_centers[2], triangle_centers[0])), 1):
                mid_x, mid_y = (start[0] + end[0]) // 2, (start[1] + end[1]) // 2
                angle = math.degrees(math.atan2(end[1] - start[1], end[0] - start[0]))
                arrow_box = clamp_box((mid_x - arrow_w // 2, mid_y - arrow_h // 2, arrow_w, arrow_h),
                                      (tx, ty, tw, th))
                if arrow_box is None:
                    warn(slide_no, part, f"arrow role is outside its part allocation and was omitted")
                    continue
                if arrow_box != (mid_x - arrow_w // 2, mid_y - arrow_h // 2, arrow_w, arrow_h):
                    warn(slide_no, part, "arrow role clipped to fit its part allocation")
                shape = ppt_slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW,
                                                   *arrow_box)
                shape.rotation = angle
                set_shape_name(shape, f"ms6:{part}:{index}:arrow")
                shape.fill.solid(); apply_color(shape.fill.fore_color, shape_color(style, part, "arrow"))
                shape.line.fill.background()
    return True


def generate(pptx_path: Path, qmd_path: Path, style_path: Path,
             skip_parts: set[str] | None = None) -> None:
    text = qmd_path.read_text(encoding="utf-8")
    slides = parse_qmd(text)
    skip_parts = skip_parts or set()
    front = text.split("---", 2)[1] if text.startswith("---") and "---" in text[3:] else ""
    slide_offset = 1 if re.search(r"(?m)^\s*title\s*:", front) else 0
    style = parse_style(style_path.read_text(encoding="utf-8")) if style_path.is_file() else {}
    ppt = Presentation(str(pptx_path))
    if not any(any(p.part not in skip_parts for p in s.patterns) or "band-text" in s.attrs for s in slides):
        return
    original_shape_counts = [len(slide.shapes) for slide in ppt.slides]
    for source in slides:
        ppt_index = source.index - 1 + slide_offset
        slide_no = source.index + slide_offset
        if ppt_index >= len(ppt.slides):
            continue
        slide = ppt.slides[ppt_index]
        frame = style.get("frame", {})
        left = float(frame.get("margin-left", 0))
        right = float(frame.get("margin-right", 0))
        top = float(frame.get("margin-top", 0))
        bottom = float(frame.get("margin-bottom", 0))
        x = left
        y = top
        width = max(0.1, int(ppt.slide_width) / EMU_PER_CM - left - right)
        height = max(0.1, int(ppt.slide_height) / EMU_PER_CM - top - bottom)
        source_patterns = [p for p in source.patterns if p.part not in skip_parts]
        automatic_band = ("band-text" in source.attrs and source.attrs.get("band", "true").lower() != "false"
                          and not any(p.part == "band" for p in source_patterns))
        band_h = baseline(style, "band")
        explicit_band = next((p for p in source_patterns if p.part == "band"), None)
        fixed_h = band_h[3] if automatic_band and band_h else 0
        if explicit_band:
            fixed_h = baseline(style, "band")[3] if baseline(style, "band") else 0
        parts = []
        for p in source_patterns:
            if p.part in PARTS and p.part not in {"cover", "toc"} and part_is_usable(style, p.part):
                b = baseline(style, p.part)
                if p.part == "band":
                    if b and b[3] > 0:
                        parts.append((p, b[3]))
                elif b and b[3] > 0:
                    parts.append((p, b[3]))
        gap_y = 0.8
        component_count = len(parts) + (1 if automatic_band else 0)
        available = max(0.1, height - fixed_h - gap_y * max(0, component_count - 1))
        variable_base = sum(v for p, v in parts if p.part != "band") or 1
        cy = y
        success_parts = set()
        for p, base_h in parts:
            allocated = base_h if p.part == "band" else available * base_h / variable_base
            ok = draw_pattern(slide, p, style, (cm(x), cm(cy), cm(width), cm(allocated)), qmd_path.parent, slide_no)
            if ok:
                success_parts.add(id(p))
            cy += allocated + gap_y
        for p in source_patterns:
            if id(p) not in success_parts:
                draw_pattern(slide, p, style, (cm(x), cm(y), cm(width), cm(height)), qmd_path.parent, slide_no)
        if automatic_band:
            pbox = baseline(style, "band")
            if pbox:
                target = (x, y + height - pbox[3], width, pbox[3])
                boxes = [role_box(style, "band", r) for r in ROLES["band"]]
                band_frame = role_box(style, "band", "band")
                band_target = (cm(x), cm(y + height - pbox[3]), cm(width), cm(pbox[3]))
                for role, rb in zip(ROLES["band"], boxes):
                    if not rb or not all(k in rb for k in ("x", "y", "w", "h")):
                        continue
                    if role == "band":
                        mapped = band_target
                    elif band_frame:
                        mapped = placed_box(rb, band_frame, band_target, "band", role, slide_no)
                        if mapped is None:
                            continue
                    else:
                        continue
                    clipped = clamp_box(mapped, band_target)
                    if clipped != mapped:
                        warn(slide_no, "band", f"{role} role clipped to fit its part allocation")
                    if clipped is None:
                        warn(slide_no, "band", f"{role} role is outside its part allocation and was omitted")
                        continue
                    mapped = clipped
                    if role == "band":
                        draw_frame(slide, "band", role, mapped, style, "ms6:band:band")
                    elif role == "text":
                        draw_text(slide, source.attrs.get("band-text", ""), "band", role, mapped, style, "ms6:band:text", slide_no)
            else:
                warn(slide_no, "band", "automatic highlight band has no usable style geometry")
    slide_width, slide_height = int(ppt.slide_width), int(ppt.slide_height)
    for slide_index, (slide, original_count) in enumerate(zip(ppt.slides, original_shape_counts), start=1):
        for shape in list(slide.shapes)[original_count:]:
            if (shape.left < 0 or shape.top < 0
                    or shape.left + shape.width > slide_width
                    or shape.top + shape.height > slide_height):
                warn(slide_index, "geometry",
                     f"{shape.name} extends beyond {slide_width / EMU_PER_CM:.2f} × {slide_height / EMU_PER_CM:.2f} cm slide bounds")
    if any(len(slide.shapes) != count for slide, count in zip(ppt.slides, original_shape_counts)):
        ppt.save(str(pptx_path))


def main() -> int:
    if len(sys.argv) != 4:
        print("usage: m6_generate.py <pptx> <qmd> <style.css>", file=sys.stderr)
        return 2
    generate(Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
