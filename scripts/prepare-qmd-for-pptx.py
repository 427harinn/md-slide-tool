#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import re
import sys
from pathlib import Path
from typing import List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
from m2_identity import (
    SLIDE_ID_GUIDANCE, atomic_write_text, canonical_slide_id,
    heading_slide_id, new_id, replace_heading_slide_id,
)
from m6_style import parse_style, part_is_usable


HEADING_PATTERN = re.compile(r'^\s*##\s+(.+?)\s*$')
IMAGE_ONLY_LINE_PATTERN = re.compile(
    r'^\s*!\[(?P<alt>(?:\\.|[^\]])*)\]\((?P<path>[^)]+)\)\s*(?:\{(?P<attrs>[^}]*)\})?\s*$'
)
FENCE_PATTERN = re.compile(r"^\s*(`{3,}|~{3,})")
MARKDOWN_ESCAPED_PUNCTUATION = re.compile(r"\\([!\"#$%&'()*+,\-./:;<=>?@\[\\\]^_`{|}~])")


def parse_attrs(attr_text: Optional[str]) -> dict:
    attrs = {}
    if not attr_text:
        return attrs

    for token in attr_text.split():
        token = token.strip()
        if not token:
            continue
        if "=" in token:
            key, value = token.split("=", 1)
            value = value.strip()
            if len(value) >= 2 and value[0] == value[-1] and value[0] in ('"', "'"):
                value = value[1:-1]
            attrs[key.strip()] = value

    return attrs


def set_attr(line: str, key: str, value: str) -> str:
    ending = "\r\n" if line.endswith("\r\n") else "\n" if line.endswith("\n") else ""
    body = line[:-len(ending)] if ending else line
    match = re.search(r"\s*\{([^{}]*)\}\s*$", body)
    if match:
        prefix = body[:match.start()]
        separator = re.match(r"\s*", match.group(0)).group(0)
        attrs = match.group(1).strip()
        body = prefix.rstrip()
        if re.search(rf'(?:^|\s){re.escape(key)}\s*=', attrs):
            attrs = re.sub(
                rf"(?<![\w-]){re.escape(key)}\s*=\s*(?:\"[^\"]*\"|'[^']*'|\S+)",
                f'{key}="{value}"', attrs, count=1)
        else:
            attrs = f'{attrs} {key}="{value}"'.strip()
    else:
        separator = " "
        attrs = f'{key}="{value}"'
    return f"{body}{separator}{{{attrs}}}{ending}"


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True, help="元のQMDファイル")
    parser.add_argument("--output", required=True, help="画像行を除いたレンダリング用QMD")
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve()

    if not input_path.exists():
        raise FileNotFoundError(f"入力QMDが見つかりません: {input_path}")

    with input_path.open("r", encoding="utf-8", newline="") as source_file:
        text = source_file.read()
    style = {}
    style_path = input_path.parent / "style.css"
    if style_path.is_file():
        try:
            style = parse_style(style_path.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            print(f"[WARN] M6 style.css could not be read: {exc}")
    lines = text.splitlines(keepends=True)

    output_lines: List[str] = []
    source_lines: List[str] = []
    in_front_matter = False
    slide_ids = {}
    in_fence = False
    fence_token = ""

    # Validate heading identity attributes before generating any replacements.
    slide_number = 0
    for i, line in enumerate(lines):
        stripped = line.strip()
        if i == 0 and stripped == "---":
            in_front_matter = True
            continue
        if in_front_matter:
            if stripped == "---":
                in_front_matter = False
            continue
        fence_match = FENCE_PATTERN.match(line)
        if in_fence:
            if fence_match and fence_match.group(1)[0] == fence_token[0] and len(fence_match.group(1)) >= len(fence_token):
                in_fence = False
                fence_token = ""
            continue
        if fence_match:
            in_fence = True
            fence_token = fence_match.group(1)
            continue

        heading_match = HEADING_PATTERN.match(line)
        if heading_match:
            slide_number += 1
            try:
                heading_title, sid = heading_slide_id(heading_match.group(1).strip())
            except ValueError as exc:
                raise ValueError(f"slide {slide_number} ({heading_match.group(1).strip()}): {exc}. {SLIDE_ID_GUIDANCE}") from exc
            if sid and canonical_slide_id(sid):
                if sid in slide_ids:
                    prior_number, prior_title = slide_ids[sid]
                    raise ValueError(
                        f"duplicate slide-id {sid!r}: slide {prior_number} ({prior_title}) and "
                        f"slide {slide_number} ({heading_title}). Restore distinct saved UUIDs, "
                        "or omit the ID only for a new slide. " + SLIDE_ID_GUIDANCE
                    )
                slide_ids[sid] = (slide_number, heading_title)
            # Non-canonical (human-readable) IDs such as "cover" or
            # "slide-01" are replaced with slide-<UUID> in the second pass
            # below, with a warning, instead of failing the render.


    in_front_matter = False
    in_fence = False
    fence_token = ""
    in_pattern_div = False
    render_pattern_div = True
    slide_number = 0
    for i, line in enumerate(lines):
        stripped = line.strip()

        if i == 0 and stripped == "---":
            in_front_matter = True
            output_lines.append(line)
            source_lines.append(line)
            continue

        if in_front_matter:
            output_lines.append(line)
            source_lines.append(line)
            if stripped == "---":
                in_front_matter = False
            continue

        fence_match = FENCE_PATTERN.match(line)
        if in_fence:
            output_lines.append(line)
            source_lines.append(line)
            if fence_match and fence_match.group(1)[0] == fence_token[0] and len(fence_match.group(1)) >= len(fence_token):
                in_fence = False
                fence_token = ""
            continue
        if fence_match:
            in_fence = True
            fence_token = fence_match.group(1)
            output_lines.append(line)
            source_lines.append(line)
            continue

        if in_pattern_div:
            source_lines.append(line)
            if not render_pattern_div:
                output_lines.append(line)
            if line.strip() == ":::":
                in_pattern_div = False
                render_pattern_div = True
            continue

        pattern_open = re.match(r"^\s*:::\s*\{\.(cols3v|cols3h|flowv|triangle|flowh|compare|band|grid|slot)(?:\s|\})", line)
        if pattern_open:
            part = pattern_open.group(1)
            usable = part == "slot" or part_is_usable(style, part)
            if not usable:
                # Preserve unusable patterns as ordinary Quarto content; the
                # postprocessor emits the detailed slide/part warning.
                output_lines.append(line)
                source_lines.append(line)
                in_pattern_div = True
                render_pattern_div = False
                continue
            # Valid patterns are drawn after Quarto has rendered the deck.
            # Retain source bytes while removing duplicate rendered body text.
            source_lines.append(line)
            in_pattern_div = True
            render_pattern_div = True
            continue

        heading_match = HEADING_PATTERN.match(line)
        if heading_match:
            slide_number += 1
            raw_heading = heading_match.group(1).strip()
            heading_title, existing_id = heading_slide_id(raw_heading)
            if existing_id and canonical_slide_id(existing_id):
                slide_id = existing_id
            else:
                slide_id = new_id("slide")
                while slide_id in slide_ids:
                    slide_id = new_id("slide")
                slide_ids[slide_id] = (slide_number, heading_title)
                if existing_id:
                    updated_heading = replace_heading_slide_id(raw_heading, slide_id)
                    start, end = heading_match.span(1)
                    line = line[:start] + updated_heading + line[end:]
                else:
                    attr_block = re.search(r"\s+\{([^{}]*)\}\s*$", raw_heading)
                    if attr_block:
                        insert_at = heading_match.start(1) + attr_block.end() - 1
                        line = line[:insert_at] + f' slide-id="{slide_id}"' + line[insert_at:]
                    else:
                        start, end = heading_match.span(1)
                        updated_heading = f'{raw_heading} {{slide-id="{slide_id}"}}'
                        line = line[:start] + updated_heading + line[end:]
                if existing_id:
                    # M7-WARNING lines are collected by the MCP server into
                    # the response "warnings" list. The replacement is
                    # written back to the source QMD below, so later renders
                    # keep this canonical ID instead of changing it again.
                    print(
                        f'M7-WARNING: slide {slide_number} ({heading_title!r}) slide-id '
                        f'"{existing_id}" -> "{slide_id}". {SLIDE_ID_GUIDANCE}'
                    )
            output_lines.append(line)
            source_lines.append(line)
            continue

        image_match = IMAGE_ONLY_LINE_PATTERN.match(line)
        if image_match:
            # Preserve source text while omitting unsupported images from render QMD.
            source_lines.append(line)
            continue

        output_lines.append(line)
        source_lines.append(line)

    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Persist only identity attribute additions; all source text is otherwise retained.
    updated_source = "".join(source_lines)
    if updated_source != text:
        atomic_write_text(input_path, updated_source)
    atomic_write_text(output_path, "".join(output_lines))

    print(f"input qmd   : {input_path}")
    print(f"output qmd  : {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
