"""Extract an M6a style file from a slide-mapped PowerPoint sample deck."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import MSO_COLOR_TYPE
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN

from m6_style import PARTS, ROLES, write_style


EMU_PER_CM = 360000
EMU_PER_PT = 12700
FRAME_ROLES = {"card", "bar", "band"}
GAP_ROLES = {"card", "bar"}
TITLE_PLACEHOLDER_TYPES = {1, 3}  # TITLE, CENTER_TITLE


def _cm(emu: int) -> float:
    return round(emu / EMU_PER_CM, 6)


def _shape_type_name(shape: Any) -> str:
    try:
        value = shape.auto_shape_type
        name = getattr(value, "name", None)
        if name:
            return str(name)
        # python-pptx 0.6.x EnumValue stringifies as "RIGHT_ARROW (33)".
        return str(value).split(" (", 1)[0].upper()
    except Exception:
        return ""


def _is_placeholder(shape: Any) -> bool:
    try:
        return bool(shape.is_placeholder)
    except Exception:
        return False


def _is_title_placeholder(shape: Any) -> bool:
    try:
        return bool(shape.is_placeholder and int(shape.placeholder_format.type) in TITLE_PLACEHOLDER_TYPES)
    except Exception:
        return False


def _has_solid_or_picture_fill(shape: Any) -> bool:
    try:
        return bool(shape.fill.type not in (None, MSO_FILL.BACKGROUND))
    except Exception:
        return False


def _is_image(shape: Any) -> bool:
    try:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return True
    except Exception:
        pass
    try:
        return shape.fill.type == MSO_FILL.PICTURE
    except Exception:
        return False


def _has_line(shape: Any) -> bool:
    try:
        return shape.line.fill.type not in (None, MSO_FILL.BACKGROUND)
    except Exception:
        return False


def _is_rectangle(shape: Any) -> bool:
    return _shape_type_name(shape) in {"RECTANGLE", "ROUNDED_RECTANGLE"}


def _is_arrow(shape: Any) -> bool:
    name = _shape_type_name(shape)
    return "ARROW" in name


def _text(shape: Any) -> str:
    try:
        return shape.text.strip()
    except Exception:
        return ""


def _geometry(shape: Any) -> dict[str, float]:
    return {
        "x": _cm(shape.left), "y": _cm(shape.top),
        "w": _cm(shape.width), "h": _cm(shape.height),
        "right": _cm(shape.left + shape.width), "bottom": _cm(shape.top + shape.height),
    }


def _shape_records(slide: Any, part: str, slide_width: float) -> list[dict[str, Any]]:
    records = []
    for shape in slide.shapes:
        geom = _geometry(shape)
        records.append({
            "shape": shape, "name": shape.name, "text": _text(shape), "geom": geom,
            "assigned": None, "placeholder": _is_placeholder(shape),
            "title_placeholder": _is_title_placeholder(shape),
        })

    # Repeated bordered rectangles with the greatest area form the card/bar frame.
    groups: dict[tuple[Any, ...], list[dict[str, Any]]] = {}
    for record in records:
        shape = record["shape"]
        if record["placeholder"] and part not in {"cover", "toc"}:
            continue
        if not _is_rectangle(shape) or not _has_line(shape):
            continue
        g = record["geom"]
        key = _shape_type_name(shape)
        groups.setdefault(key, []).append(record)
    repeated = [(max(r["geom"]["w"] * r["geom"]["h"] for r in group), group)
                for group in groups.values() if len(group) > 1]
    frame_group = max(repeated, key=lambda pair: pair[0])[1] if repeated else []
    if part == "band":
        band_candidates = [
            record for record in records
            if not record["placeholder"]
            and _is_rectangle(record["shape"])
            and record["geom"]["w"] > slide_width / 2
            and (_has_solid_or_picture_fill(record["shape"]) or _has_line(record["shape"]))
        ]
        frame_group = [max(band_candidates, key=lambda item: item["geom"]["w"] * item["geom"]["h"])] if band_candidates else []

    text_records = [r for r in records if r["text"] and (not r["placeholder"] or part in {"cover", "toc"})]
    largest_text = max(
        (r for r in text_records if not r["text"].startswith("タイトル")),
        key=lambda r: r["geom"]["w"] * r["geom"]["h"], default=None,
    )
    compare_headings = sorted(
        text_records,
        key=lambda r: (r["geom"]["y"], r["geom"]["x"]),
    )[:2]

    for record in records:
        shape = record["shape"]
        if record["placeholder"] and part not in {"cover", "toc"}:
            continue
        name_match = re.fullmatch(rf"{re.escape(part)}\.([a-z][a-z0-9_-]*)", record["name"])
        if name_match and name_match.group(1) in ROLES[part]:
            record["assigned"] = name_match.group(1)
            continue

        if record["title_placeholder"] and part in {"cover", "toc"} and "title" in ROLES[part]:
            record["assigned"] = "title"
            continue

        if _is_image(shape):
            fits_icon = record["geom"]["w"] <= 4 and record["geom"]["h"] <= 4
            if fits_icon and "icon" in ROLES[part]:
                record["assigned"] = "icon"
            elif "image" in ROLES[part]:
                record["assigned"] = "image"
            continue

        if _is_arrow(shape) and "arrow" in ROLES[part]:
            record["assigned"] = "arrow"
            continue

        if part == "compare" and _is_rectangle(shape) and _has_solid_or_picture_fill(shape):
            g = record["geom"]
            headings_by_x = sorted(compare_headings, key=lambda item: item["geom"]["x"])
            between_headings = (
                len(headings_by_x) >= 2
                and headings_by_x[0]["geom"]["right"] <= g["x"]
                and g["right"] <= headings_by_x[1]["geom"]["x"]
            )
            if (
                "divider" in ROLES[part] and between_headings
                and g["h"] > max(r["geom"]["h"] for r in headings_by_x)
                and g["w"] < min(r["geom"]["w"] for r in headings_by_x)
            ):
                record["assigned"] = "divider"
                continue
            under_heading = any(
                g["y"] >= heading["geom"]["bottom"]
                and g["x"] <= (heading["geom"]["x"] + heading["geom"]["right"]) / 2 <= g["right"]
                and g["w"] >= heading["geom"]["w"]
                and g["h"] < heading["geom"]["h"]
                for heading in compare_headings
            )
            if "underline" in ROLES[part] and under_heading:
                record["assigned"] = "underline"
                continue

        if record in frame_group:
            frame_role = next((r for r in ROLES[part] if r in FRAME_ROLES), None)
            if frame_role:
                record["assigned"] = frame_role
                continue

        if record["text"]:
            content = record["text"]
            if content.startswith("タイトル") and "title" in ROLES[part]:
                record["assigned"] = "title"
            elif content.startswith(("文章", "内容")) and "body" in ROLES[part]:
                record["assigned"] = "body"
            elif part == "cover":
                if record is largest_text and "subtitle" in ROLES[part]:
                    record["assigned"] = "subtitle"
                elif "body" in ROLES[part]:
                    record["assigned"] = "body"
            elif part == "compare" and record in compare_headings and "heading" in ROLES[part]:
                record["assigned"] = "heading"
            elif part == "band" and "text" in ROLES[part]:
                record["assigned"] = "text"

    return records


def _color_value(color: Any, label: str, warnings: list[str], shape_name: str) -> str | None:
    try:
        if color.type == MSO_COLOR_TYPE.RGB and color.rgb is not None:
            return f"#{color.rgb}"
        if color.type is not None:
            warnings.append(f"テーマ色のため省略: {shape_name} ({label})")
    except Exception:
        pass
    return None


def _shape_style(record: dict[str, Any], warnings: list[str]) -> dict[str, Any]:
    shape = record["shape"]
    geom = record["geom"]
    values: dict[str, Any] = {key: geom[key] for key in ("x", "y", "w", "h")}
    try:
        if _has_line(shape):
            color = _color_value(shape.line.color, "border-color", warnings, record["name"])
            if color:
                values["border-color"] = color
            if shape.line.width is not None:
                values["border-width"] = shape.line.width / EMU_PER_PT
    except Exception:
        pass
    try:
        fill = shape.fill
        if fill.type == MSO_FILL.SOLID:
            color = _color_value(fill.fore_color, "fill", warnings, record["name"])
            if color:
                values["fill"] = color
        elif fill.type in (None, MSO_FILL.BACKGROUND):
            values["fill"] = "none"
    except Exception:
        pass
    if _shape_type_name(shape) == "ROUNDED_RECTANGLE":
        try:
            if len(shape.adjustments):
                values["radius"] = float(shape.adjustments[0])
        except Exception:
            pass

    try:
        paragraphs = shape.text_frame.paragraphs
        first_run = next((run for para in paragraphs for run in para.runs), None)
        if first_run is not None:
            font = first_run.font
            if font.name:
                values["font-name"] = font.name
            if font.size is not None:
                values["font-size"] = font.size.pt
            if font.bold is not None:
                values["font-bold"] = bool(font.bold)
            if font.color.type is not None:
                color = _color_value(font.color, "font-color", warnings, record["name"])
                if color:
                    values["font-color"] = color
        for paragraph in paragraphs:
            if paragraph.runs:
                if paragraph.alignment == PP_ALIGN.CENTER:
                    values["align"] = "center"
                elif paragraph.alignment == PP_ALIGN.RIGHT:
                    values["align"] = "right"
                break
    except Exception:
        pass
    return values


def _gaps(records: list[dict[str, Any]]) -> tuple[dict[str, float], list[str]]:
    result: dict[str, float] = {}
    warnings: list[str] = []
    slides: dict[int, list[dict[str, Any]]] = {}
    for record in records:
        slides.setdefault(record["slide_number"], []).append(record)

    horizontal: list[float] = []
    vertical: list[float] = []
    for same_slide in slides.values():
        for current in same_slide:
            same_row = [
                item for item in same_slide
                if item is not current
                and item["geom"]["x"] > current["geom"]["x"]
                and abs(current["geom"]["y"] - item["geom"]["y"]) <= 0.5
            ]
            if not same_row:
                continue
            following = min(same_row, key=lambda item: item["geom"]["x"])
            gap = following["geom"]["x"] - current["geom"]["right"]
            if gap >= 0:
                horizontal.append(gap)

        for current in same_slide:
            same_column = [
                item for item in same_slide
                if item is not current
                and item["geom"]["y"] > current["geom"]["y"]
                and abs(current["geom"]["x"] - item["geom"]["x"]) <= 0.5
            ]
            if not same_column:
                continue
            following = min(same_column, key=lambda item: item["geom"]["y"])
            gap = following["geom"]["y"] - current["geom"]["bottom"]
            if gap >= 0:
                vertical.append(gap)

    for name, values in (("gap-x", horizontal), ("gap-y", vertical)):
        if not values:
            continue
        rounded = {round(value, 2) for value in values}
        if len(rounded) > 1:
            warnings.append(f"{name} 不一致: 複数の隣接ペアがあり、最小値を採用")
        result[name] = round(min(values), 2)
    return result, warnings


def extract_style(deck_path: str | Path, slide_map: dict[str, str]) -> tuple[dict[str, dict[str, Any]], str]:
    """Return a typed style mapping and a human-readable extraction report."""
    if not isinstance(slide_map, dict):
        raise ValueError("map JSON must contain an object")
    normalized: dict[int, str] = {}
    for raw_slide, part in slide_map.items():
        try:
            number = int(raw_slide)
        except (TypeError, ValueError) as exc:
            raise ValueError(f"invalid slide number in map: {raw_slide!r}") from exc
        if number < 1:
            raise ValueError(f"slide numbers are 1-based: {raw_slide!r}")
        if part not in PARTS:
            raise ValueError(f"unknown part in map: {part!r}")
        normalized[number] = part

    presentation = Presentation(str(deck_path))
    if any(number > len(presentation.slides) for number in normalized):
        raise ValueError("map references a slide that is not in the deck")

    report: list[str] = []
    warnings: list[str] = []
    unassigned: list[str] = []
    style: dict[str, dict[str, Any]] = {}
    role_instances: dict[str, list[dict[str, Any]]] = {}
    frame_shapes: list[dict[str, Any]] = []

    for slide_number, slide in enumerate(presentation.slides, start=1):
        part = normalized.get(slide_number)
        if part is None:
            report.append(f"スライド {slide_number}: map にないためスキップ")
            continue
        records = _shape_records(slide, part, _cm(presentation.slide_width))
        for record in records:
            role = record["assigned"]
            if role is None:
                if record["placeholder"] and part not in {"cover", "toc"}:
                    continue
                unassigned.append(f"スライド {slide_number}: {record['name']}")
                continue
            record["slide_number"] = slide_number
            record["part"] = part
            record["style"] = _shape_style(record, warnings)
            role_instances.setdefault(f"{part}.{role}", []).append(record)
            if part not in {"cover", "toc"}:
                geom = record["geom"]
                slide_width = _cm(presentation.slide_width)
                slide_height = _cm(presentation.slide_height)
                if geom["x"] >= 0 and geom["y"] >= 0 and geom["right"] <= slide_width and geom["bottom"] <= slide_height:
                    frame_shapes.append(record)
                else:
                    report.append(f"frame 算出から除外: スライド {slide_number}: {record['name']}")

    for selector, instances in role_instances.items():
        representative = min(instances, key=lambda item: (item["geom"]["y"], item["geom"]["x"]))
        style[selector] = representative["style"].copy()
        role = selector.rsplit(".", 1)[-1]
        if len(instances) > 1:
            dimensions = {(round(item["geom"]["w"], 2), round(item["geom"]["h"], 2)) for item in instances}
            if role in FRAME_ROLES and len(dimensions) > 1:
                warnings.append(f"寸法不一致: {selector} の w/h は丸め後に一致しません。代表インスタンスの値を採用")
            gaps, gap_warnings = _gaps(instances) if role in GAP_ROLES else ({}, [])
            warnings.extend(f"{selector}: {warning}" for warning in gap_warnings)
            part = selector.split(".", 1)[0]
            style.setdefault(part, {}).update(gaps)

    if frame_shapes:
        style["frame"] = {
            "margin-left": min(r["geom"]["x"] for r in frame_shapes),
            "margin-right": round(_cm(presentation.slide_width) - max(r["geom"]["right"] for r in frame_shapes), 6),
            "margin-top": min(r["geom"]["y"] for r in frame_shapes),
            "margin-bottom": round(_cm(presentation.slide_height) - max(r["geom"]["bottom"] for r in frame_shapes), 6),
        }

    report.append("抽出結果:")
    for part in PARTS:
        counts = [f"{role}={len(role_instances.get(part + '.' + role, []))}" for role in ROLES[part]
                  if role_instances.get(part + "." + role)]
        if counts:
            report.append(f"  {part}: " + ", ".join(counts))
    report.append("未割り当て図形:")
    report.extend(f"  {item}" for item in unassigned) if unassigned else report.append("  なし")
    report.append("警告:")
    unique_warnings = list(dict.fromkeys(warnings))
    report.extend(f"  {item}" for item in unique_warnings) if unique_warnings else report.append("  なし")
    return style, "\n".join(report) + "\n"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="見本 PPTX から M6 スタイルを抽出します")
    parser.add_argument("deck", help="見本デッキの PPTX")
    parser.add_argument("--map", dest="map_path", required=True, help="スライド番号とパーツ名の JSON")
    parser.add_argument("--out", required=True, help="出力する CSS 風スタイルファイル")
    args = parser.parse_args(argv)
    try:
        mapping = json.loads(Path(args.map_path).read_text(encoding="utf-8"))
        style, report = extract_style(args.deck, mapping)
        Path(args.out).write_text(write_style(style), encoding="utf-8", newline="\n")
        sys.stdout.write(report)
        return 0
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
