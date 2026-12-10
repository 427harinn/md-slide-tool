"""M7 generation entry point for post-render guarantees."""

from __future__ import annotations

import ast
import json
import re
from pathlib import Path
from typing import List, Optional

from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR


TITLE_TYPES = {1, 3}  # TITLE and CENTER_TITLE
SUBTITLE_TYPE = 4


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


def _images_json_for_qmd(qmd_path: Path) -> Optional[Path]:
    candidates = (
        qmd_path.parent / f".{qmd_path.stem}.images.json",
        qmd_path.parent / f"{qmd_path.stem}.images.json",
    )
    return next((candidate for candidate in candidates if candidate.is_file()), None)


def _qmd_image_paths(qmd_path: Path) -> List[str]:
    text = qmd_path.read_text(encoding="utf-8")
    pattern = re.compile(r"!\[(?:\\.|[^\]])*\]\((?P<target><[^>]+>|(?:\\.|[^)])+)\)")
    paths = []
    for match in pattern.finditer(text):
        target = match.group("target").strip()
        if target.startswith("<") and target.endswith(">"):
            target = target[1:-1]
        else:
            target = target.split(None, 1)[0]
        target = re.sub(r"\\([ !#$%&'()*+,\-./:;<=>?@\[\\\]^_`{|}~])", r"\1", target)
        if target and not target.startswith(("http://", "https://", "data:")):
            paths.append(target)
    return paths


def _missing_image_warnings(qmd_path: Path) -> List[str]:
    images_json_path = _images_json_for_qmd(qmd_path)
    warnings: List[str] = []
    referenced_paths: List[str] = []
    if images_json_path is not None:
        try:
            slides = json.loads(images_json_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            slides = None
        if isinstance(slides, list):
            for slide in slides:
                if isinstance(slide, dict):
                    referenced_paths.extend(
                        str(image.get("path", "")).strip()
                        for image in slide.get("images", [])
                        if isinstance(image, dict)
                    )
    if not referenced_paths:
        referenced_paths = _qmd_image_paths(qmd_path)
    for raw_path in dict.fromkeys(path for path in referenced_paths if path):
        if not (qmd_path.parent / raw_path).resolve().is_file():
            warnings.append(f"QMD が参照する画像ファイルがありません: {raw_path}")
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
    # Keep the existing three-argument boundary for postprocess callers. M7
    # owns its generation behavior and does not delegate pattern generation to M6.
    del style_path

    presentation = Presentation(str(pptx_path))
    front = _front_matter(qmd_path)
    warnings = ensure_cover_title(
        presentation,
        _yaml_scalar(front, "title"),
        _yaml_scalar(front, "subtitle"),
    )
    # Placeholder writes must be persisted even when no warning was produced.
    presentation.save(str(pptx_path))

    warnings.extend(_missing_image_warnings(qmd_path))
    return warnings
