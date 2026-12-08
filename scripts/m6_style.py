"""Read and write the deterministic CSS-like style format used by M6a."""

from __future__ import annotations

import re
from decimal import Decimal, ROUND_HALF_EVEN
from typing import Any


PARTS = (
    "cover", "toc", "cols3v", "cols3h", "flowv", "triangle", "flowh",
    "compare", "band", "grid",
)
ROLES = {
    "cover": ("title", "subtitle", "body"),
    "toc": ("title", "body", "image"),
    "cols3v": ("card", "title", "image", "body"),
    "cols3h": ("bar", "image", "title", "body"),
    "flowv": ("bar", "title", "body", "arrow"),
    "triangle": ("card", "title", "body", "arrow"),
    "flowh": ("card", "title", "body", "arrow"),
    "compare": ("heading", "underline", "body", "image", "divider"),
    "band": ("band", "icon", "text"),
    "grid": ("card", "icon", "title", "body"),
}

PROPERTY_ORDER = (
    "x", "y", "w", "h", "gap-x", "gap-y", "margin-left", "margin-right",
    "margin-top", "margin-bottom", "border-color", "border-width", "fill",
    "radius", "font-name", "font-size", "font-bold", "font-color", "align",
)
_LENGTH_CM = {"x", "y", "w", "h", "gap-x", "gap-y", "margin-left", "margin-right", "margin-top", "margin-bottom"}
_SELECTOR_RE = re.compile(r"^(?:frame|[a-z][a-z0-9_-]*(?:\.[a-z][a-z0-9_-]*)?)$")
_THEME_COLOR_RE = re.compile(r"theme:([a-z][a-z0-9]*)(?:@([+-]?(?:\d+(?:\.\d*)?|\.\d+)))?", re.I)
_THEME_SCHEMES = {"accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
                  "dk1", "lt1", "dk2", "lt2", "tx1", "bg1", "tx2", "bg2", "hlink", "folhlink"}
FRAME_ROLES = {"cols3v": "card", "cols3h": "bar", "flowv": "bar", "triangle": "card",
               "flowh": "card", "compare": "divider", "band": "band", "grid": "card"}


def part_is_usable(style: dict[str, dict[str, Any]], part: str) -> bool:
    """Whether a mapped pattern has enough style data for pre/postprocessing."""
    frame_role = FRAME_ROLES.get(part)
    if not frame_role or "frame" not in style:
        return False
    has_part_or_role = part in style or any(f"{part}.{role}" in style for role in ROLES.get(part, ()))
    frame = style.get(f"{part}.{frame_role}", {})
    return has_part_or_role and all(key in frame for key in ("w", "h"))


def _color_token(prop: str, value: Any) -> str:
    if not isinstance(value, str):
        raise ValueError(f"{prop} must be #RRGGBB or a theme color")
    if re.fullmatch(r"#[0-9a-fA-F]{6}", value):
        return value.upper()
    match = _THEME_COLOR_RE.fullmatch(value)
    if not match:
        raise ValueError(f"{prop} must be #RRGGBB or theme:<scheme>[@<brightness>]")
    scheme, brightness = match.groups()
    if scheme.lower() not in _THEME_SCHEMES:
        raise ValueError(f"{prop} has an unknown theme scheme: {scheme}")
    if brightness is not None:
        number = _round(brightness, 2)
        if number < -1 or number > 1:
            raise ValueError(f"{prop} theme brightness must be between -1 and 1")
        return f"theme:{scheme.lower()}@{number:.2f}"
    return f"theme:{scheme.lower()}"


def _round(value: Any, places: int) -> Decimal:
    try:
        number = Decimal(str(value))
    except Exception as exc:
        raise ValueError(f"expected a number, got {value!r}") from exc
    if not number.is_finite():
        raise ValueError("numeric values must be finite")
    return number.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_EVEN)


def _selector_order(selector: str) -> tuple[int, int, int]:
    if selector == "frame":
        return (0, 0, 0)
    part, dot, role = selector.partition(".")
    if part not in PARTS:
        return (999, 999, 999)
    part_index = PARTS.index(part)
    if not dot:
        return (1 + part_index, 0, 0)
    return (1 + part_index, 1, ROLES[part].index(role))


def _valid_selector(selector: str) -> bool:
    if selector == "frame":
        return True
    part, dot, role = selector.partition(".")
    return part in ROLES and (not dot or role in ROLES[part])


def _valid_property(selector: str, prop: str) -> bool:
    if prop not in PROPERTY_ORDER:
        return False
    if prop in {"gap-x", "gap-y"}:
        return selector in PARTS
    if prop in {"margin-left", "margin-right", "margin-top", "margin-bottom"}:
        return selector == "frame"
    return selector != "frame" and (selector in PARTS or "." in selector)


def _format_value(prop: str, value: Any) -> str:
    if prop in _LENGTH_CM:
        return f"{_round(value, 2):.2f}cm"
    if prop == "border-width":
        return f"{_round(value, 1):.1f}pt"
    if prop == "font-size":
        number = _round(Decimal(str(value)) * 2, 0) / 2
        return f"{number:.1f}".removesuffix(".0") + "pt"
    if prop == "radius":
        return f"{_round(value, 3):.3f}"
    if prop in {"border-color", "font-color"}:
        return _color_token(prop, value)
    if prop == "fill":
        if value == "none":
            return "none"
        return _color_token(prop, value)
    if prop == "font-name":
        if not isinstance(value, str):
            raise ValueError("font-name must be a string")
        escaped = value.replace("\\", "\\\\").replace('"', '\\"')
        return f'"{escaped}"'
    if prop == "font-bold":
        if not isinstance(value, bool):
            raise ValueError("font-bold must be a boolean")
        return "true" if value else "false"
    if prop == "align":
        if value not in ("left", "center", "right"):
            raise ValueError("align must be left, center, or right")
        return value
    raise ValueError(f"unsupported property: {prop}")


def write_style(style: dict[str, dict[str, Any]]) -> str:
    """Serialize selector/property values in the specified canonical order."""
    if not isinstance(style, dict):
        raise TypeError("style must be a selector mapping")
    blocks: list[str] = []
    for selector in sorted(style, key=_selector_order):
        if not _valid_selector(selector):
            continue
        properties = style[selector]
        if not isinstance(properties, dict):
            raise TypeError(f"properties for {selector} must be a mapping")
        declarations = []
        for prop in PROPERTY_ORDER:
            if prop in properties and _valid_property(selector, prop):
                declarations.append(f"  {prop}: {_format_value(prop, properties[prop])};")
        if declarations:
            blocks.append(f"{selector} {{\n" + "\n".join(declarations) + "\n}")
    return "\n\n".join(blocks) + ("\n" if blocks else "")


def _parse_value(prop: str, token: str) -> Any:
    def numeric(raw: str) -> float:
        value = float(raw)
        if not value == value or value in (float("inf"), float("-inf")):
            raise ValueError(f"{prop} must be finite")
        return value

    if prop in _LENGTH_CM:
        match = re.fullmatch(r"([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*cm", token, re.I)
        if not match:
            raise ValueError(f"{prop} must be a cm value")
        return numeric(match.group(1))
    if prop == "border-width":
        match = re.fullmatch(r"([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*pt", token, re.I)
        if not match:
            raise ValueError("border-width must be a pt value")
        return numeric(match.group(1))
    if prop == "font-size":
        match = re.fullmatch(r"([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*pt", token, re.I)
        if not match:
            raise ValueError("font-size must be a pt value")
        return numeric(match.group(1))
    if prop == "radius":
        return numeric(token)
    if prop in {"border-color", "font-color"}:
        return _color_token(prop, token)
    if prop == "fill":
        if token.lower() == "none":
            return "none"
        return _color_token(prop, token)
    if prop == "font-name":
        if len(token) < 2 or token[0] != '"' or token[-1] != '"':
            raise ValueError("font-name must be quoted")
        return re.sub(r"\\([\\\"])", r"\1", token[1:-1])
    if prop == "font-bold":
        if token.lower() not in ("true", "false"):
            raise ValueError("font-bold must be true or false")
        return token.lower() == "true"
    if prop == "align":
        value = token.lower()
        if value not in ("left", "center", "right"):
            raise ValueError("align must be left, center, or right")
        return value
    raise ValueError(f"unsupported property: {prop}")


def _block_end(text: str, opening: int) -> int:
    quoted = False
    escaped = False
    for index in range(opening + 1, len(text)):
        char = text[index]
        if escaped:
            escaped = False
        elif char == "\\" and quoted:
            escaped = True
        elif char == '"':
            quoted = not quoted
        elif not quoted and char == "{":
            raise ValueError("malformed nested style block")
        elif not quoted and char == "}":
            return index
    raise ValueError("unclosed style block")


def _declarations(block: str) -> list[str]:
    chunks: list[str] = []
    quoted = False
    escaped = False
    start = 0
    for index, char in enumerate(block):
        if escaped:
            escaped = False
        elif char == "\\" and quoted:
            escaped = True
        elif char == '"':
            quoted = not quoted
        elif char == ";" and not quoted:
            chunks.append(block[start:index])
            start = index + 1
    if quoted:
        raise ValueError("unterminated quoted value")
    chunks.append(block[start:])
    if chunks[-1].strip():
        raise ValueError("malformed declaration: missing semicolon")
    return chunks[:-1]


def parse_style(text: str) -> dict[str, dict[str, Any]]:
    """Parse CSS-like blocks; ignore unknown selectors and properties."""
    if not isinstance(text, str):
        raise TypeError("style text must be a string")
    result: dict[str, dict[str, Any]] = {}
    pos = 0
    while pos < len(text):
        while pos < len(text) and text[pos].isspace():
            pos += 1
        if pos == len(text):
            break
        open_brace = text.find("{", pos)
        close_before = text.find("}", pos)
        if open_brace < 0 or (close_before >= 0 and close_before < open_brace):
            raise ValueError("malformed style block: expected selector and opening brace")
        selector = text[pos:open_brace].strip()
        if not selector or not _SELECTOR_RE.fullmatch(selector):
            raise ValueError(f"malformed selector: {selector!r}")
        try:
            close_brace = _block_end(text, open_brace)
        except ValueError as exc:
            raise ValueError(f"malformed style block for {selector}: {exc}") from exc
        declarations = text[open_brace + 1:close_brace]
        props: dict[str, Any] = {}
        for chunk in _declarations(declarations):
            if not chunk.strip():
                continue
            match = re.fullmatch(r"\s*([a-z][a-z0-9-]*)\s*:\s*(.*?)\s*", chunk, re.S)
            if not match:
                raise ValueError(f"malformed declaration in {selector}: {chunk.strip()!r}")
            prop, token = match.groups()
            if prop not in PROPERTY_ORDER:
                continue
            if not _valid_selector(selector) or not _valid_property(selector, prop):
                continue
            props[prop] = _parse_value(prop, token)
        if _valid_selector(selector) and props:
            result.setdefault(selector, {}).update(props)
        pos = close_brace + 1
    return result


__all__ = ["parse_style", "write_style", "PARTS", "ROLES", "PROPERTY_ORDER"]
