#!/usr/bin/env python3
"""M3 CLI entry orchestration: lock, recover, then invoke Core operations."""

import argparse
import difflib
import json
import os
import re
import subprocess
import sys
import signal
import shutil
import time
import tempfile
import uuid
import zipfile
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from m3_core import new_document_id, valid_document_id, read_custom_properties, split_front_matter
from m3_content import (
    _qmd_import_content, same_import_body_content, content_hash_from_bytes,
    checkpoint_content_hashes_or_legacy, front_matter_hash_from_bytes,
    normalized_assets_bytes, read_content_inputs,
)
from m3_transaction import _atomic_lock, bootstrap_key, recover_transactions, recover_bootstrap_transactions
from m3_transaction import FileTransaction
from m3_checkpoint import (
    checkpoint_bytes, checkpoint_path, baseline_path, compare_checkpoint, fingerprint_bytes,
    fingerprint_paths, load_checkpoint, sha256_bytes,
)
from pptx import Presentation


def assets_path(qmd: Path) -> Path:
    return qmd.with_name(qmd.stem + ".assets.json")


def sync_pause_path(project_dir: Path) -> Path:
    return project_dir / ".md-slide-tool" / "sync-paused"


def sync_state_dir(project_dir: Path) -> Path:
    return project_dir / ".md-slide-tool"


def _stat_signature(path: Path) -> tuple[int, int]:
    stat = path.stat()
    return stat.st_size, stat.st_mtime_ns


def capture_open_pptx_snapshot(pptx: Path, work_dir: Path) -> Path | None:
    """Copy and validate a stable, last-saved PPTX while PowerPoint owns it."""
    try:
        before = _stat_signature(pptx)
        work_dir.mkdir(parents=True, exist_ok=True)
        snapshot_dir = Path(tempfile.mkdtemp(prefix="pptx-snapshot-", dir=work_dir))
        snapshot = snapshot_dir / pptx.name
        shutil.copyfile(pptx, snapshot)
        after = _stat_signature(pptx)
        if before != after or snapshot.stat().st_size != before[0]:
            shutil.rmtree(snapshot_dir, ignore_errors=True)
            return None
        with zipfile.ZipFile(snapshot) as archive:
            if archive.testzip() is not None:
                raise ValueError("snapshot ZIP has a corrupt member")
        Presentation(str(snapshot))
        return snapshot
    except Exception:
        if "snapshot_dir" in locals():
            shutil.rmtree(snapshot_dir, ignore_errors=True)
        return None


def _copy_import_assets_for_trial(qmd: Path, trial_dir: Path) -> None:
    """Copy only existing image files referenced by the paired assets file."""
    assets = qmd.with_name(qmd.stem + ".assets.json")
    if not assets.is_file():
        return
    try:
        record = json.loads(assets.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return
    elements = record.get("elements", []) if isinstance(record, dict) else []
    if not isinstance(elements, list):
        return
    source_root = qmd.parent.resolve()
    for element in elements:
        if not isinstance(element, dict) or not isinstance(element.get("path"), str):
            continue
        source = (qmd.parent / element["path"]).resolve()
        try:
            relative = source.relative_to(source_root)
        except ValueError:
            continue
        if not source.is_file():
            continue
        target = trial_dir / relative
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)


def remove_open_pptx_snapshot(snapshot: Path | None) -> None:
    if snapshot is not None:
        shutil.rmtree(snapshot.parent, ignore_errors=True)




def pending_normalization_path(project_dir: Path, document_id: str) -> Path:
    return project_dir / ".md-slide-tool" / "pending-render" / document_id


def clear_pending_normalization(project_dir: Path, document_id: str) -> None:
    try:
        pending_normalization_path(project_dir, document_id).unlink()
    except FileNotFoundError:
        pass


def preflight_snapshot_import(snapshot: Path, qmd: Path,
                              work_dir: Path,
                              allow_stale_qmd: bool = False,
                              bypass_qmd_baseline_guard: bool = False) -> tuple[bytes, bytes, dict[str, bytes]]:
    """Run a real import in an isolated workspace and return candidate QMD/assets."""
    with tempfile.TemporaryDirectory(prefix="pi-", dir=work_dir) as temp_name:
        trial_dir = Path(temp_name)
        trial_qmd = trial_dir / qmd.name
        trial_assets = trial_qmd.with_name(trial_qmd.stem + ".assets.json")
        trial_pptx = trial_qmd.with_suffix(".pptx")
        shutil.copy2(qmd, trial_qmd)
        assets = qmd.with_name(qmd.stem + ".assets.json")
        if assets.is_file():
            shutil.copy2(assets, trial_assets)
        _copy_import_assets_for_trial(qmd, trial_dir)
        shutil.copy2(snapshot, trial_pptx)
        bypass_qmd_baseline_guard = bypass_qmd_baseline_guard or allow_stale_qmd
        importer = Path(__file__).resolve().parent / "import-pptx.py"
        command = [sys.executable, str(importer), "--pptx", str(trial_pptx),
                   "--qmd", str(trial_qmd), "--locked", "--read-only-pptx"]
        if bypass_qmd_baseline_guard:
            command.append("--bypass-qmd-baseline-guard")
        result = subprocess.run(
            command,
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or "snapshot import preflight failed")
        candidate_assets = trial_assets.read_bytes()
        candidate_record = json.loads(candidate_assets.decode("utf-8"))
        candidate_images = {}
        for element in candidate_record.get("elements", []):
            image_path = element.get("path")
            if not isinstance(image_path, str):
                continue
            source = (trial_dir / image_path).resolve()
            try:
                source.relative_to(trial_dir.resolve())
            except ValueError:
                continue
            if source.is_file():
                candidate_images[image_path] = source.read_bytes()
        candidate_qmd = _restore_qmd_soft_break_lines(
            trial_qmd.read_bytes(), qmd.read_bytes(),
        )
        return candidate_qmd, candidate_assets, candidate_images


_SLIDE_HEADING_RE = re.compile(rb"(?m)^##\s+(.+?)\s+\{[^{}]*slide-id=\"(slide-[0-9a-f-]+)\"[^{}]*\}\s*$")
_IMAGE_LINE_RE = re.compile(r"^\s*!\[[^\]]*\]\([^)]*\)(?:\{[^}]*\})?\s*$")
_FENCE_LINE_RE = re.compile(rb"^\s{0,3}(`{3,}|~{3,})")
_IMAGE_CAPTION_RE = re.compile(r"^\s*!\[(.*)\]\([^)]*\)(?:\{[^}]*\})?\s*$")


def _ensure_conflict_slide_ids(raw: bytes, document_id: str) -> bytes:
    """Give ID-less QMD slides stable per-document IDs in the comparison candidate."""
    front, body = split_front_matter(raw)
    try:
        namespace = uuid.UUID(document_id.removeprefix("document-"))
    except (ValueError, AttributeError):
        namespace = uuid.NAMESPACE_URL
    lines = body.decode("utf-8").splitlines(keepends=True)
    output = []
    in_fence = False
    fence_char = None
    fence_length = 0
    slide_index = 0
    for line in lines:
        fence = _FENCE_LINE_RE.match(line.encode("utf-8"))
        if in_fence:
            output.append(line)
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_length:
                in_fence = False
                fence_char = None
            continue
        if fence:
            in_fence = True
            fence_char = fence.group(1)[0]
            fence_length = len(fence.group(1))
            output.append(line)
            continue
        if line.startswith("## "):
            raw_heading = line.rstrip("\r\n")
            attrs_match = re.search(r"\s+\{([^{}]*)\}\s*$", raw_heading)
            attrs = attrs_match.group(1) if attrs_match else ""
            heading = raw_heading[:attrs_match.start()].strip() if attrs_match else raw_heading.strip()
            if not re.search(r"(?:^|\s)slide-id=\"slide-[0-9a-f-]+\"(?:\s|$)", attrs):
                generated = f"slide-{uuid.uuid5(namespace, f'{slide_index}:{heading}')}"
                if attrs_match:
                    raw_heading = f"{heading} {{{attrs} slide-id=\"{generated}\"}}"
                else:
                    raw_heading = f"{heading} {{slide-id=\"{generated}\"}}"
                line = raw_heading + ("\r\n" if line.endswith("\r\n") else "\n" if line.endswith("\n") else "")
            slide_index += 1
        output.append(line)
    return front + "".join(output).encode("utf-8")


def _slide_heading_offsets(body: bytes) -> list[re.Match]:
    matches = []
    in_fence = False
    fence_char = None
    fence_length = 0
    offset = 0
    for line in body.splitlines(keepends=True):
        fence = _FENCE_LINE_RE.match(line)
        if in_fence:
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_length:
                in_fence = False
                fence_char = None
        elif fence:
            in_fence = True
            fence_char = fence.group(1)[0]
            fence_length = len(fence.group(1))
        else:
            match = _SLIDE_HEADING_RE.match(line)
            if match:
                # Match offsets are relative to the full byte string.
                match = _SLIDE_HEADING_RE.match(body, offset)
                if match:
                    matches.append(match)
        offset += len(line)
    return matches


def _slide_text_lines(chunk: bytes) -> list[str]:
    lines = chunk.decode("utf-8").splitlines()
    output = []
    in_fence = False
    fence_char = None
    fence_length = 0
    for line in lines[1:]:
        fence = _FENCE_LINE_RE.match(line.encode("utf-8"))
        if in_fence:
            output.append(line)
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_length:
                in_fence = False
                fence_char = None
            continue
        if fence:
            in_fence = True
            fence_char = fence.group(1)[0]
            fence_length = len(fence.group(1))
            output.append(line)
            continue
        if _IMAGE_LINE_RE.match(line):
            caption = _IMAGE_CAPTION_RE.match(line)
            if caption and caption.group(1):
                output.append(f"画像キャプション: {caption.group(1)}")
            continue
        output.append(line)
    return output


def _qmd_slide_sections(raw: bytes) -> tuple[bytes, list[tuple[str, str, bytes, list[str]]]]:
    """Split normal slide sections by stable ID, retaining source bytes for resolution."""
    _front, body = split_front_matter(raw)
    matches = _slide_heading_offsets(body)
    sections = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(body)
        chunk = body[match.start():end]
        heading = match.group(1).decode("utf-8").strip()
        heading = re.sub(r"\s+\\?\{.*$", "", heading).strip()
        text_lines = _slide_text_lines(chunk)
        sections.append((match.group(2).decode("ascii"), heading, chunk, text_lines))
    prefix_end = matches[0].start() if matches else len(body)
    prefix = raw[:len(raw) - len(body)] + body[:prefix_end]
    return prefix, sections


_LIST_LINE_RE = re.compile(r"^\s*(?:-\s+|\*\s+|\d+\.\s+)")
_THEMATIC_BREAK_LINE_RE = re.compile(
    r"^\s{0,3}(?:(?:\*\s*){3,}|(?:-\s*){3,}|(?:_\s*){3,})$"
)
_LINKED_IMAGE_TOKEN = (
    r"\[!\[[^\]]*\](?:\([^)]*\)|\[[^\]]*\])?\]"
    r"(?:\([^)]*\)|\[[^\]]*\])?(?:\{[^{}]*\})?"
)
_LINK_IMAGE_TOKEN = (
    rf"{_LINKED_IMAGE_TOKEN}"
    r"|!\[[^\]]*\](?:\([^)]*\)|\[[^\]]*\])?(?:\{[^{}]*\})?"
    r"|\[[^\]]*\](?:\([^)]*\)|\[[^\]]*\])(?:\{[^{}]*\})?"
    r"|<(?:(?:https?|mailto):[^>\s]+|[^<>\s@]+@[^<>\s@]+)>"
    r"|(?:https?://|www\.)[^\s<>]+"
    r"|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
)
_LINK_ONLY_LINE_RE = re.compile(
    rf"^\s*(?:{_LINK_IMAGE_TOKEN})(?:\s+(?:{_LINK_IMAGE_TOKEN}))*\s*$"
)
_REFERENCE_DEFINITION_RE = re.compile(r"^\s{0,3}\[([^\]]+)\]:\s*(?:<[^>]+>|\S+)")
_SHORTCUT_LINK_TOKEN_RE = re.compile(r"(!?)\[([^\]]+)\](?:\{[^{}]*\})?")


def _reference_label(value: str) -> str:
    return " ".join(value.split()).casefold()


def _reference_labels_in_markdown(raw: bytes) -> set[str]:
    """Collect document-wide reference labels, excluding fenced code."""
    _front, body = split_front_matter(raw)
    labels: set[str] = set()
    in_fence = False
    fence_char = None
    fence_length = 0
    for line in body.decode("utf-8").splitlines():
        fence = _FENCE_LINE_RE.match(line.encode("utf-8"))
        if in_fence:
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_length:
                in_fence = False
                fence_char = None
            continue
        if fence:
            in_fence = True
            fence_char = fence.group(1)[0]
            fence_length = len(fence.group(1))
            continue
        match = _REFERENCE_DEFINITION_RE.match(line)
        if match:
            labels.add(_reference_label(match.group(1)))
    return labels


def _is_shortcut_link_only_line(text: str, reference_labels: set[str]) -> bool:
    tokens = text.strip().split()
    if not tokens:
        return False
    for token in tokens:
        match = _SHORTCUT_LINK_TOKEN_RE.fullmatch(token)
        if not match or (not match.group(1)
                         and _reference_label(match.group(2)) not in reference_labels):
            return False
    return True


def _is_paragraph_text_line(line: str, reference_labels: set[str] | None = None) -> bool:
    """Whether one physical Markdown line can participate in a soft-break run."""
    text = line.rstrip("\r\n")
    if (not text.strip() or re.match(r"^\s{0,3}#(?:\s|$)", text)
            or _THEMATIC_BREAK_LINE_RE.match(text)):
        return False
    if (_LIST_LINE_RE.match(text) or _FENCE_LINE_RE.match(text.encode("utf-8"))
            or _IMAGE_LINE_RE.match(text) or _LINK_ONLY_LINE_RE.match(text)
            or _REFERENCE_DEFINITION_RE.match(text)
            or _is_shortcut_link_only_line(text, reference_labels or set())):
        return False
    # Markdown's two-space and backslash hard-break markers are meaningful
    # content changes and must never be restored as a soft break.
    if re.search(r" {2,}$", text):
        return False
    trailing_slashes = len(text) - len(text.rstrip("\\"))
    if trailing_slashes % 2 == 1:
        return False
    return True


def _paragraph_line_runs(lines: list[str], start: int,
                         reference_labels: set[str] | None = None) -> list[list[int]]:
    """Return contiguous eligible line indexes, with fenced code excluded."""
    runs: list[list[int]] = []
    current: list[int] = []
    in_fence = False
    fence_char = None
    fence_length = 0
    for index in range(start, len(lines)):
        line = lines[index]
        fence = _FENCE_LINE_RE.match(line.encode("utf-8"))
        if in_fence:
            if fence and fence.group(1)[0] == fence_char and len(fence.group(1)) >= fence_length:
                in_fence = False
                fence_char = None
            if current:
                runs.append(current)
                current = []
            continue
        if fence:
            if current:
                runs.append(current)
                current = []
            in_fence = True
            fence_char = fence.group(1)[0]
            fence_length = len(fence.group(1))
            continue
        if _is_paragraph_text_line(line, reference_labels):
            current.append(index)
        elif current:
            runs.append(current)
            current = []
    if current:
        runs.append(current)
    return runs


def _restore_qmd_soft_break_lines(candidate_qmd: bytes, qmd: bytes) -> bytes:
    """Restore equivalent imported paragraphs to their QMD physical lines."""
    q_by_id = {slide_id: chunk for slide_id, _heading, chunk, _text
               in _qmd_slide_sections(qmd)[1]}
    candidate_prefix, candidate_sections = _qmd_slide_sections(candidate_qmd)
    reference_labels = _reference_labels_in_markdown(qmd)
    restored_sections = []
    for slide_id, _heading, chunk, _text in candidate_sections:
        source_chunk = q_by_id.get(slide_id)
        if source_chunk is None:
            restored_sections.append(chunk)
            continue
        candidate_lines = chunk.decode("utf-8").splitlines(keepends=True)
        source_lines = source_chunk.decode("utf-8").splitlines(keepends=True)
        candidate_runs = _paragraph_line_runs(candidate_lines, 1, reference_labels)
        source_runs = _paragraph_line_runs(source_lines, 1, reference_labels)
        used: set[int] = set()
        replacements: dict[int, list[str]] = {}
        for candidate_run in candidate_runs:
            for candidate_index in candidate_run:
                candidate_text = candidate_lines[candidate_index].rstrip("\r\n").encode("utf-8")
                matches: list[tuple[int, int, list[int]]] = []
                for source_run in source_runs:
                    available: list[int] = []
                    for source_index in source_run + [-1]:
                        if source_index >= 0 and source_index not in used:
                            available.append(source_index)
                            continue
                        if len(available) >= 2:
                            for offset in range(len(available)):
                                for length in range(len(available) - offset, 1, -1):
                                    indexes = available[offset:offset + length]
                                    joined = " ".join(
                                        source_lines[item].rstrip("\r\n") for item in indexes
                                    ).encode("utf-8")
                                    if same_import_body_content(candidate_text, joined):
                                        matches.append((length, indexes[0], indexes))
                        available = []
                if not matches:
                    continue
                _length, _first, selected = min(matches, key=lambda item: (-item[0], item[1]))
                used.update(selected)
                replacements[candidate_index] = [source_lines[index] for index in selected]
        if replacements:
            output: list[str] = []
            for index, line in enumerate(candidate_lines):
                output.extend(replacements.get(index, [line]))
            restored_sections.append("".join(output).encode("utf-8"))
        else:
            restored_sections.append(chunk)
    return candidate_prefix + b"".join(restored_sections)


def _slide_image_signatures(assets_bytes: bytes, image_bytes: dict[str, bytes]) -> dict[str, list[dict]]:
    value = json.loads(assets_bytes.decode("utf-8"))
    result: dict[str, list[dict]] = {}
    for element in value.get("elements", []):
        if not isinstance(element, dict) or element.get("type") != "image":
            continue
        slide_id = element.get("slideId")
        image_path = element.get("path")
        if not isinstance(slide_id, str) or not isinstance(image_path, str):
            continue
        image = image_bytes.get(image_path)
        signature = {
            "elementId": element.get("elementId"),
            "contentHash": sha256_bytes(image) if image is not None else None,
        }
        result.setdefault(slide_id, []).append(signature)
    return result


def _merge_conflict_lines(base: list[str], qmd: list[str], pptx: list[str]) -> list[str]:
    """Merge line edits against a common ancestor; overlapping edits remain explicit."""
    def hunks(side: list[str], label: str) -> list[tuple[int, int, list[str], str]]:
        return [(a, b, side[c:d], label)
                for tag, a, b, c, d in difflib.SequenceMatcher(None, base, side, autojunk=False).get_opcodes()
                if tag != "equal"]

    changes = hunks(qmd, "qmd") + hunks(pptx, "pptx")
    if not changes:
        return list(base)

    def overlaps(left: tuple, right: tuple) -> bool:
        a, b = left[:2]
        c, d = right[:2]
        if a == b and c == d:
            return a == c
        return max(a, c) < min(b, d) or (a == b and c <= a <= d) or (c == d and a <= c <= b)

    groups: list[list[tuple[int, int, list[str], str]]] = []
    for change in sorted(changes, key=lambda item: (item[0], item[1], item[3])):
        touching = [group for group in groups if any(
            other[3] != change[3] and overlaps(other, change) for other in group
        )]
        if not touching:
            groups.append([change])
        else:
            target = touching[0]
            target.append(change)
            for extra in touching[1:]:
                target.extend(extra)
                groups.remove(extra)
    groups.sort(key=lambda group: (min(change[0] for change in group),
                                   max(change[1] for change in group)))

    def apply_group(group: list[tuple[int, int, list[str], str]], side: str,
                    start: int, end: int) -> list[str]:
        result = list(base[start:end])
        edits = sorted((item for item in group if item[3] == side), key=lambda item: (item[0], item[1]))
        offset = 0
        for old_start, old_end, replacement, _label in edits:
            local_start, local_end = old_start - start + offset, old_end - start + offset
            result[local_start:local_end] = replacement
            offset += len(replacement) - (old_end - old_start)
        return result

    merged: list[str] = []
    cursor = 0
    for group in groups:
        start = min(item[0] for item in group)
        end = max(item[1] for item in group)
        merged.extend(base[cursor:start])
        sides = {item[3] for item in group}
        if len(sides) == 1:
            merged.extend(apply_group(group, next(iter(sides)), start, end))
        else:
            q_result = apply_group(group, "qmd", start, end)
            p_result = apply_group(group, "pptx", start, end)
            q_insert_only = all(item[0] == item[1] for item in group if item[3] == "qmd")
            p_insert_only = all(item[0] == item[1] for item in group if item[3] == "pptx")
            if q_result == p_result:
                merged.extend(q_result)
            elif start == end and q_insert_only and p_insert_only:
                merged.extend(q_result)
                merged.extend(p_result)
            else:
                merged.extend(["<<<<<<< QMD", *q_result, "=======", *p_result, ">>>>>>> PPTX"])
        cursor = max(cursor, end)
    merged.extend(base[cursor:])
    return merged


def build_conflict_slides(qmd_bytes: bytes, pptx_qmd_bytes: bytes,
                          qmd_assets: bytes, pptx_assets: bytes,
                          qmd_images: dict[str, bytes], pptx_images: dict[str, bytes],
                          document_id: str = "document-123e4567-e89b-42d3-a456-426614174000",
                          baseline_qmd_bytes: bytes | None = None) -> list[dict]:
    """Create the persisted, line-oriented diff list for one real conflict."""
    qmd_bytes = _ensure_conflict_slide_ids(qmd_bytes, document_id)
    pptx_qmd_bytes = _ensure_conflict_slide_ids(pptx_qmd_bytes, document_id)
    _qprefix, q_sections = _qmd_slide_sections(qmd_bytes)
    _pprefix, p_sections = _qmd_slide_sections(pptx_qmd_bytes)
    q_by_id = {sid: (heading, text) for sid, heading, _chunk, text in q_sections}
    p_by_id = {sid: (heading, text) for sid, heading, _chunk, text in p_sections}
    base_by_id = {}
    if baseline_qmd_bytes is not None:
        baseline_qmd_bytes = _ensure_conflict_slide_ids(baseline_qmd_bytes, document_id)
        _bprefix, b_sections = _qmd_slide_sections(baseline_qmd_bytes)
        base_by_id = {sid: ([f"## {heading}"] + text) for sid, heading, _chunk, text in b_sections}
    q_images = _slide_image_signatures(qmd_assets, qmd_images)
    p_images = _slide_image_signatures(pptx_assets, pptx_images)
    ordered_ids = list(dict.fromkeys([sid for sid, *_ in q_sections]
                                     + [sid for sid, *_ in p_sections]))
    slides = []
    for slide_id in ordered_ids:
        q = q_by_id.get(slide_id)
        p = p_by_id.get(slide_id)
        q_lines = ([f"## {q[0]}"] + q[1]) if q else []
        p_lines = ([f"## {p[0]}"] + p[1]) if p else []
        base_lines = base_by_id.get(slide_id)
        merged_lines = _merge_conflict_lines(base_lines, q_lines, p_lines) if base_lines is not None else q_lines
        q_content = _qmd_import_content("\n".join(q[1]).encode("utf-8"))[1] if q else None
        p_content = _qmd_import_content("\n".join(p[1]).encode("utf-8"))[1] if p else None
        text_differs = (q is None or p is None or q[0] != p[0]
                        or q_content != p_content)
        image_differs = q_images.get(slide_id, []) != p_images.get(slide_id, [])
        if not text_differs and not image_differs:
            continue
        kind = "both" if text_differs and image_differs else "image" if image_differs else "text"
        slides.append({
            "slideId": slide_id,
            "heading": q[0] if q else (p[0] if p else ""),
            "qmdText": q_lines,
            "pptxText": p_lines,
            "mergedText": "\n".join(merged_lines),
            "kind": kind,
        })
    return slides


def create_conflict_record(project_dir: Path, qmd: Path, pptx: Path,
                           current_images: dict[str, bytes],
                           candidate_qmd: bytes, candidate_assets: bytes,
                           candidate_images: dict[str, bytes],
                           excluded_slide_ids: set[str] | None = None) -> dict:
    current_assets = assets_path(qmd).read_bytes()
    document_id = json.loads(assets_path(qmd).read_text(encoding="utf-8")).get("documentId", "")
    try:
        baseline = baseline_path(project_dir, document_id).read_bytes()
    except OSError:
        baseline = None
    slides = build_conflict_slides(qmd.read_bytes(), candidate_qmd,
                                   current_assets, candidate_assets,
                                   current_images, candidate_images,
                                   document_id, baseline)
    if excluded_slide_ids:
        slides = [slide for slide in slides if slide["slideId"] not in excluded_slide_ids]
    conflict_path = sync_state_dir(project_dir) / "conflict.json"
    try:
        previous = json.loads(conflict_path.read_text(encoding="utf-8"))
        if isinstance(previous, dict) and previous.get("slides") == slides \
                and isinstance(previous.get("conflictId"), str):
            return previous
    except (OSError, json.JSONDecodeError):
        pass
    record = {"conflictId": str(uuid.uuid4()), "detectedAt": utc_timestamp(), "slides": slides}
    atomic_write_json(conflict_path, record, "conflict")
    return record


def create_buffer_diff_record(project_dir: Path, qmd: Path, buffer_text: bytes,
                              buffer_updated_at: str, pptx_fingerprint: str,
                              candidate_qmd: bytes, candidate_assets: bytes,
                              candidate_images: dict[str, bytes]) -> dict:
    """Persist a comparison using the unsaved VS Code buffer as the QMD side."""
    document_id = json.loads(assets_path(qmd).read_text(encoding="utf-8")).get("documentId", "")
    buffer_qmd = _ensure_conflict_slide_ids(buffer_text, document_id)
    candidate_qmd = _ensure_conflict_slide_ids(candidate_qmd, document_id)
    try:
        baseline = baseline_path(project_dir, document_id).read_bytes()
    except OSError:
        baseline = None
    q_images = read_content_inputs(qmd, assets_path(qmd))[2]
    slides = build_conflict_slides(
        buffer_qmd, candidate_qmd, assets_path(qmd).read_bytes(), candidate_assets,
        q_images, candidate_images, document_id, baseline,
    )
    buffer_path = sync_state_dir(project_dir) / "buffer-diff.json"
    try:
        previous = json.loads(buffer_path.read_text(encoding="utf-8"))
        if (isinstance(previous, dict) and previous.get("pptxFingerprint") == pptx_fingerprint
                and previous.get("bufferHash") == sha256_bytes(buffer_text)):
            return previous
    except (OSError, json.JSONDecodeError):
        pass
    remove_buffer_diff_state(project_dir)
    record = {
        "diffId": str(uuid.uuid4()),
        "detectedAt": utc_timestamp(),
        "relativePath": qmd.name,
        "bufferUpdatedAt": buffer_updated_at,
        "bufferHash": sha256_bytes(buffer_text),
        "pptxFingerprint": pptx_fingerprint,
        "slides": slides,
    }
    atomic_write_json(buffer_path, record, "buffer-diff")
    return record


def remove_buffer_diff_state(project_dir: Path, *, remove_buffer: bool = False) -> None:
    names = ["buffer-diff.json", "buffer-diff-applied.json", "buffer-diff-episode.json"]
    if remove_buffer:
        names.append("vscode-buffer.json")
    for name in names:
        try:
            (sync_state_dir(project_dir) / name).unlink()
        except FileNotFoundError:
            pass


def retire_stale_buffer_diff_state(project_dir: Path, pptx_fingerprint: str | None) -> bool:
    """Retire all buffer-diff artifacts as soon as their PPTX state is stale."""
    if not isinstance(pptx_fingerprint, str):
        return False
    state_dir = sync_state_dir(project_dir)
    for name in ("buffer-diff-episode.json", "buffer-diff-applied.json", "buffer-diff.json"):
        try:
            value = json.loads((state_dir / name).read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError, UnicodeDecodeError):
            continue
        if (isinstance(value, dict)
                and isinstance(value.get("pptxFingerprint"), str)
                and value["pptxFingerprint"] != pptx_fingerprint):
            remove_buffer_diff_state(project_dir)
            return True
    return False


def consume_buffer_diff_applied(project_dir: Path, qmd: Path,
                                pptx_fingerprint: str, document_id: str) -> dict | None:
    """Accept only decisions still represented by saved QMD text and the same PPTX."""
    state_dir = sync_state_dir(project_dir)
    applied_path = state_dir / "buffer-diff-applied.json"
    diff_path = state_dir / "buffer-diff.json"
    try:
        applied = json.loads(applied_path.read_text(encoding="utf-8"))
        diff = json.loads(diff_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    if (not isinstance(applied, dict) or not isinstance(diff, dict)
            or applied.get("diffId") != diff.get("diffId")
            or applied.get("pptxFingerprint") != pptx_fingerprint
            or diff.get("pptxFingerprint") != pptx_fingerprint
            or not isinstance(applied.get("choices"), dict)
            or not isinstance(applied.get("decidedTexts"), dict)):
        remove_buffer_diff_state(project_dir)
        return None
    diff_slides = {slide.get("slideId"): slide for slide in diff.get("slides", [])
                   if isinstance(slide, dict) and isinstance(slide.get("slideId"), str)}
    if set(applied["choices"]) != set(diff_slides):
        remove_buffer_diff_state(project_dir)
        return None
    try:
        current = _ensure_conflict_slide_ids(qmd.read_bytes(), document_id)
        _prefix, sections = _qmd_slide_sections(current)
        current_text = {sid: [f"## {heading}"] + lines
                        for sid, heading, _chunk, lines in sections}
        accepted = []
        for slide_id, choice in applied["choices"].items():
            if choice not in ("qmd", "pptx"):
                continue
            # Buffer Apply edits Markdown text only. Image or mixed rows remain
            # normal conflicts so an image choice cannot be silently consumed.
            if diff_slides.get(slide_id, {}).get("kind") != "text":
                continue
            decided = applied["decidedTexts"].get(slide_id)
            expected = decided.get("qmdText" if choice == "qmd" else "pptxText") if isinstance(decided, dict) else None
            if isinstance(expected, list) and all(isinstance(line, str) for line in expected):
                if current_text.get(slide_id, []) == expected:
                    accepted.append(slide_id)
    except (OSError, UnicodeDecodeError, ValueError):
        return None
    episode = {
        "diffId": applied["diffId"],
        "appliedAt": applied.get("appliedAt"),
        "pptxFingerprint": pptx_fingerprint,
        "consumedSlideIds": accepted,
        "appliedSlideIds": list(applied["choices"]),
        "choices": applied["choices"],
        "decidedTexts": applied["decidedTexts"],
    }
    atomic_write_json(state_dir / "buffer-diff-episode.json", episode, "buffer-diff-episode")
    try:
        applied_path.unlink()
    except FileNotFoundError:
        pass
    try:
        diff_path.unlink()
    except FileNotFoundError:
        pass
    return episode


def buffer_diff_episode_matches(project_dir: Path, qmd: Path, pptx_fingerprint: str,
                                document_id: str) -> dict | None:
    path = sync_state_dir(project_dir) / "buffer-diff-episode.json"
    try:
        episode = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(episode, dict):
            return None
        if episode.get("pptxFingerprint") != pptx_fingerprint:
            # An observed new PPTX state permanently retires this decision,
            # even if the old bytes later return.
            remove_buffer_diff_state(project_dir)
            return None
        raw = _ensure_conflict_slide_ids(qmd.read_bytes(), document_id)
        _prefix, sections = _qmd_slide_sections(raw)
        current_text = {sid: [f"## {heading}"] + lines
                        for sid, heading, _chunk, lines in sections}
        choices = episode.get("choices")
        decided = episode.get("decidedTexts")
        if not isinstance(choices, dict) or not isinstance(decided, dict):
            return None
        matches = {}
        consumed = set(episode.get("consumedSlideIds", []))
        for slide_id, choice in choices.items():
            if slide_id not in consumed:
                continue
            value = decided.get(slide_id)
            expected = value.get("qmdText" if choice == "qmd" else "pptxText") if isinstance(value, dict) else None
            if isinstance(expected, list) and current_text.get(slide_id, []) == expected:
                matches[slide_id] = choice
        return {**episode, "matchedChoices": matches,
                "complete": set(matches) == set(episode.get("appliedSlideIds", []))}
    except (OSError, json.JSONDecodeError, UnicodeDecodeError, ValueError):
        return None


def mark_buffer_diff_episode_classified(project_dir: Path, classification: str) -> None:
    path = sync_state_dir(project_dir) / "buffer-diff-episode.json"
    try:
        episode = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(episode, dict):
            episode["classifiedAs"] = classification
            atomic_write_json(path, episode, "buffer-diff-episode")
    except (OSError, json.JSONDecodeError):
        pass


def checkpoint_buffer_pptx_selection(project_dir: Path, qmd: Path, pptx: Path,
                                    assets: Path, document_id: str, record: dict,
                                    fingerprints: dict[str, str | None]) -> bool:
    """Advance to in_sync only when the current QMD truly matches the chosen PPTX import."""
    snapshot = None
    try:
        source = pptx
        if pptx.with_name("~$" + pptx.name).exists():
            snapshot = capture_open_pptx_snapshot(pptx, sync_state_dir(project_dir) / "work")
            if snapshot is None:
                return False
            source = snapshot
        candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
            source, qmd, sync_state_dir(project_dir) / "work", allow_stale_qmd=True,
        )
        qmd_bytes, assets_bytes, image_bytes = read_content_inputs(qmd, assets)
        current_hash = content_hash_from_bytes(qmd_bytes, assets_bytes, image_bytes)
        imported_hash = content_hash_from_bytes(candidate_qmd, candidate_assets, candidate_images)
        return current_hash == imported_hash and advance_content_checkpoint(
            project_dir, qmd, pptx, assets, document_id, record, fingerprints, current_hash,
        )
    except Exception:
        return False
    finally:
        remove_open_pptx_snapshot(snapshot)


def create_unavailable_conflict_record(project_dir: Path, reason: str | None = None) -> dict:
    """Persist the conflict episode even when no safe trial-import diff is available."""
    conflict_path = sync_state_dir(project_dir) / "conflict.json"
    try:
        previous = json.loads(conflict_path.read_text(encoding="utf-8"))
        if (isinstance(previous, dict) and previous.get("slides") == []
                and isinstance(previous.get("conflictId"), str)):
            if reason and previous.get("reason") != reason:
                previous["reason"] = reason
                atomic_write_json(conflict_path, previous, "conflict")
            return previous
    except (OSError, json.JSONDecodeError):
        pass
    record = {"conflictId": str(uuid.uuid4()), "detectedAt": utc_timestamp(), "slides": []}
    if reason:
        record["reason"] = reason
    atomic_write_json(conflict_path, record, "conflict")
    return record


def _compose_conflict_choice(qmd_bytes: bytes, pptx_qmd_bytes: bytes,
                             qmd_assets: bytes, pptx_assets: bytes,
                             qmd_images: dict[str, bytes], pptx_images: dict[str, bytes],
                             choices: dict[str, str],
                             document_id: str = "document-123e4567-e89b-42d3-a456-426614174000",
                             merged_texts: dict[str, str] | None = None) -> tuple[bytes, bytes, dict[str, bytes]]:
    qmd_bytes = _ensure_conflict_slide_ids(qmd_bytes, document_id)
    pptx_qmd_bytes = _ensure_conflict_slide_ids(pptx_qmd_bytes, document_id)
    q_prefix, q_sections = _qmd_slide_sections(qmd_bytes)
    _p_prefix, p_sections = _qmd_slide_sections(pptx_qmd_bytes)
    q_by_id = {sid: chunk for sid, _heading, chunk, _text in q_sections}
    p_by_id = {sid: chunk for sid, _heading, chunk, _text in p_sections}
    ordered_ids = list(dict.fromkeys([sid for sid, *_ in q_sections]
                                     + [sid for sid, *_ in p_sections]))
    if not set(choices).issubset(set(ordered_ids)) or any(value not in ("qmd", "pptx", "merged") for value in choices.values()):
        raise ValueError("resolution choices do not match the current conflict slides")
    pieces = [q_prefix]
    for slide_id in ordered_ids:
        choice = choices.get(slide_id, "qmd")
        chosen = p_by_id if choice == "pptx" else q_by_id
        section = chosen.get(slide_id)
        if choice == "merged":
            if merged_texts is None or slide_id not in merged_texts:
                raise ValueError("merged text is missing for selected slide")
            lines = merged_texts[slide_id].split("\n")
            if not lines or not lines[0].startswith("## "):
                raise ValueError("merged text must start with a slide heading")
            heading = lines[0][3:]
            body = "\n".join(lines[1:])
            suffix = "\n\n" if body else ""
            section = f'## {heading} {{slide-id="{slide_id}"}}\n\n{body}{suffix}'.encode("utf-8")
        if section is not None:
            pieces.append(section)
    resolved_qmd = b"".join(pieces)

    q_record = json.loads(qmd_assets.decode("utf-8"))
    p_record = json.loads(pptx_assets.decode("utf-8"))
    entries = []
    selected_images: dict[str, bytes] = {}
    path_bytes: dict[str, bytes] = {}
    for slide_id in ordered_ids:
        use_qmd = choices.get(slide_id, "qmd") != "pptx"
        source_record = q_record if use_qmd else p_record
        source_images = qmd_images if use_qmd else pptx_images
        for entry in source_record.get("elements", []):
            if entry.get("slideId") != slide_id:
                continue
            entries.append(entry)
            image_path = entry.get("path")
            if isinstance(image_path, str):
                if image_path not in source_images:
                    raise ValueError(f"resolved image is unavailable: {image_path}")
                image = source_images[image_path]
                if image_path in path_bytes and path_bytes[image_path] != image:
                    raise ValueError(f"selected slides use conflicting image paths: {image_path}")
                path_bytes[image_path] = image
                selected_images[image_path] = image
    merged = dict(q_record)
    merged["elements"] = entries
    assets_out = (json.dumps(merged, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    return resolved_qmd, assets_out, selected_images


class InvalidConflictResolution(ValueError):
    """The resolution file is well read but cannot describe this conflict."""


def validate_conflict_whole_resolution(conflict: dict, resolution: dict) -> None:
    """Validate a whole-deck resolution that keeps the current QMD as source."""
    if conflict.get("slides") != []:
        raise InvalidConflictResolution("whole-deck resolution requires an unavailable slide diff")
    if resolution.get("conflictId") != conflict.get("conflictId"):
        raise InvalidConflictResolution("resolution conflictId does not match")
    if resolution.get("source") != "qmd":
        raise InvalidConflictResolution("unsupported whole-conflict resolution source")
    resolved_at = resolution.get("resolvedAt")
    if not isinstance(resolved_at, str):
        raise InvalidConflictResolution("invalid conflict resolution timestamp")
    try:
        parsed_at = datetime.fromisoformat(resolved_at.replace("Z", "+00:00"))
    except ValueError as exc:
        raise InvalidConflictResolution("invalid conflict resolution timestamp") from exc
    if parsed_at.tzinfo is None:
        raise InvalidConflictResolution("conflict resolution timestamp must include a timezone")


def apply_qmd_conflict_resolution(project_dir: Path, qmd: Path, pptx: Path, assets: Path,
                                  document_id: str, conflict: dict, resolution: dict,
                                  expected_fingerprints: dict[str, str | None],
                                  pptx_open: bool) -> bool:
    """Keep QMD as the complete deck source and queue its render transactionally."""
    validate_conflict_whole_resolution(conflict, resolution)
    conflict_id = conflict.get("conflictId")
    qmd_bytes, assets_bytes, image_bytes = read_content_inputs(qmd, assets)
    content_hash, front_hash = checkpoint_content_hashes_or_legacy(
        qmd_bytes, assets_bytes, image_bytes,
    )
    lock_path = project_dir / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
    with _atomic_lock(lock_path):
        state_dir = sync_state_dir(project_dir)
        try:
            stored_conflict = json.loads((state_dir / "conflict.json").read_text(encoding="utf-8"))
            stored_resolution = json.loads(
                (state_dir / "conflict-whole-resolution.json").read_text(encoding="utf-8"),
            )
        except (OSError, json.JSONDecodeError) as exc:
            raise ValueError("whole-conflict resolution files are unavailable") from exc
        if (not isinstance(stored_conflict, dict) or not isinstance(stored_resolution, dict)
                or stored_conflict.get("conflictId") != conflict_id
                or stored_conflict.get("slides") != []
                or stored_resolution != resolution):
            return False
        if fingerprint_paths(qmd, pptx, assets) != expected_fingerprints:
            return False
        if pptx_open != pptx.with_name("~$" + pptx.name).exists():
            return False
        if read_content_inputs(qmd, assets) != (qmd_bytes, assets_bytes, image_bytes):
            return False
        new_fingerprints = fingerprint_paths(qmd, pptx, assets)
        checkpoint = checkpoint_bytes(document_id, "render", new_fingerprints,
                                      content_hash, front_hash)
        tx = FileTransaction(project_dir, document_id, paired_qmd_path=qmd)
        tx.stage(checkpoint_path(project_dir, document_id), checkpoint)
        tx.stage(baseline_path(project_dir, document_id), qmd_bytes)
        tx.stage(pending_normalization_path(project_dir, document_id), b"\n")
        tx.stage(state_dir / "conflict.json", None)
        tx.stage(state_dir / "conflict-resolution.json", None)
        tx.stage(state_dir / "conflict-whole-resolution.json", None)
        tx.commit()
    return True


def validate_conflict_resolution(conflict: dict, resolution: dict) -> None:
    """Validate user-authored resolution data before any candidate PPTX import."""
    conflict_id = conflict.get("conflictId")
    if resolution.get("conflictId") != conflict_id:
        raise InvalidConflictResolution("resolution conflictId does not match")
    resolved_at = resolution.get("resolvedAt")
    if not isinstance(resolved_at, str):
        raise InvalidConflictResolution("invalid conflict resolution timestamp")
    try:
        parsed_at = datetime.fromisoformat(resolved_at.replace("Z", "+00:00"))
    except ValueError as exc:
        raise InvalidConflictResolution("invalid conflict resolution timestamp") from exc
    if parsed_at.tzinfo is None:
        raise InvalidConflictResolution("conflict resolution timestamp must include a timezone")
    choices = resolution.get("choices")
    if not isinstance(choices, dict) or any(not isinstance(k, str) or not isinstance(v, str)
                                             for k, v in choices.items()):
        raise InvalidConflictResolution("invalid conflict resolution choices")
    slides = conflict.get("slides", [])
    expected_choices = {slide.get("slideId") for slide in slides
                        if isinstance(slide, dict) and isinstance(slide.get("slideId"), str)}
    if not expected_choices:
        raise InvalidConflictResolution("no selectable slide diff is available")
    if set(choices) != expected_choices or any(value not in ("qmd", "pptx", "merged") for value in choices.values()):
        raise InvalidConflictResolution("resolution choices do not match the published conflict slides")
    selected_merged = {slide_id for slide_id, choice in choices.items() if choice == "merged"}
    merged_texts = resolution.get("mergedTexts", {})
    if not isinstance(merged_texts, dict) or set(merged_texts) != selected_merged:
        raise InvalidConflictResolution("mergedTexts keys must match merged choices")
    for value in merged_texts.values():
        if not isinstance(value, str):
            raise InvalidConflictResolution("mergedTexts values must be strings")
        if any(line.startswith(("<<<<<<<", ">>>>>>>")) for line in value.splitlines()):
            raise InvalidConflictResolution("mergedTexts must not contain unresolved conflict markers")


def apply_conflict_resolution(project_dir: Path, qmd: Path, pptx: Path, assets: Path,
                              document_id: str, conflict: dict, resolution: dict,
                              candidate: tuple[bytes, bytes, dict[str, bytes]],
                              expected_fingerprints: dict[str, str | None],
                              pptx_open: bool) -> bool:
    """Transactionally install mixed QMD/assets and a deferred render checkpoint."""
    validate_conflict_resolution(conflict, resolution)
    conflict_id = conflict.get("conflictId")
    choices = resolution["choices"]
    candidate_qmd, candidate_assets, candidate_images = candidate
    current_qmd, current_assets, current_images = read_content_inputs(qmd, assets)
    qmd_out, assets_out, images_out = _compose_conflict_choice(
        current_qmd, candidate_qmd, current_assets, candidate_assets,
        current_images, candidate_images, choices, document_id, resolution.get("mergedTexts", {}),
    )
    content_hash, front_hash = checkpoint_content_hashes_or_legacy(qmd_out, assets_out, images_out)
    lock_path = project_dir / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
    with _atomic_lock(lock_path):
        try:
            stored_conflict = json.loads((sync_state_dir(project_dir) / "conflict.json").read_text(encoding="utf-8"))
            stored_resolution = json.loads((sync_state_dir(project_dir) / "conflict-resolution.json").read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise ValueError("conflict resolution files are unavailable") from exc
        if (not isinstance(stored_conflict, dict) or not isinstance(stored_resolution, dict)
                or stored_conflict.get("conflictId") != conflict_id
                or stored_resolution.get("conflictId") != conflict_id
                or stored_resolution.get("choices") != choices
                or stored_resolution.get("mergedTexts", {}) != resolution.get("mergedTexts", {})):
            return False
        if fingerprint_paths(qmd, pptx, assets) != expected_fingerprints:
            return False
        if pptx_open != pptx.with_name("~$" + pptx.name).exists():
            return False
        # Re-read the exact source bytes after obtaining document ownership.
        if read_content_inputs(qmd, assets) != (current_qmd, current_assets, current_images):
            return False
        pptx_bytes = pptx.read_bytes()
        new_fingerprints = fingerprint_bytes(qmd_out, pptx_bytes, assets_out)
        checkpoint = checkpoint_bytes(document_id, "render", new_fingerprints,
                                     content_hash, front_hash)
        tx = FileTransaction(project_dir, document_id, paired_qmd_path=qmd)
        tx.stage(qmd, qmd_out)
        tx.stage(assets, assets_out)
        for image_path, data in images_out.items():
            image_target = (project_dir / image_path).resolve(strict=False)
            if not image_target.is_relative_to(project_dir.resolve()):
                raise ValueError(f"resolved image escapes project: {image_path}")
            if not image_target.is_file() or image_target.read_bytes() != data:
                tx.stage(image_target, data)
        tx.stage(checkpoint_path(project_dir, document_id), checkpoint)
        tx.stage(baseline_path(project_dir, document_id), qmd_out)
        pending = pending_normalization_path(project_dir, document_id)
        tx.stage(pending, b"\n")
        tx.stage(sync_state_dir(project_dir) / "conflict.json", None)
        tx.stage(sync_state_dir(project_dir) / "conflict-resolution.json", None)
        tx.commit()
    return True


def advance_snapshot_checkpoint(project_dir: Path, qmd: Path, pptx: Path,
                                snapshot: Path, assets: Path, document_id: str,
                                expected_fingerprints: dict[str, str | None]) -> bool:
    """Advance a snapshot checkpoint only for the exact locked file/image state."""
    lock_path = project_dir / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
    with _atomic_lock(lock_path):
        if fingerprint_paths(qmd, pptx, assets) != expected_fingerprints:
            return False
        qmd_bytes, assets_bytes, image_bytes = read_content_inputs(qmd, assets)
        pptx_bytes = pptx.read_bytes()
        snapshot_bytes = snapshot.read_bytes()
        if (sha256_bytes(pptx_bytes) != expected_fingerprints["pptx"]
                or snapshot_bytes != pptx_bytes):
            return False
        content_hash, front_hash = checkpoint_content_hashes_or_legacy(
            qmd_bytes, assets_bytes, image_bytes,
        )
        data = checkpoint_bytes(document_id, "import", fingerprint_bytes(
            qmd_bytes, snapshot_bytes, assets_bytes,
        ), content_hash, front_hash)

        def state_is_unchanged() -> bool:
            try:
                qmd_now, assets_now, images_now = read_content_inputs(qmd, assets)
                return (
                    qmd_now == qmd_bytes and assets_now == assets_bytes
                    and images_now == image_bytes
                    and pptx.read_bytes() == pptx_bytes
                    and snapshot.read_bytes() == snapshot_bytes
                    and fingerprint_paths(qmd, pptx, assets) == expected_fingerprints
                )
            except (OSError, ValueError):
                return False

        if not state_is_unchanged():
            return False
        tx = FileTransaction(project_dir, document_id, paired_qmd_path=qmd)
        tx.stage(checkpoint_path(project_dir, document_id), data)
        tx.stage(baseline_path(project_dir, document_id), qmd_bytes)
        tx.commit()
    return True


def recheck_conflict_content(project_dir: Path, qmd: Path, pptx: Path,
                             assets: Path, document_id: str, record: dict,
                             fingerprints: dict[str, str | None]) -> str | None:
    """Return a safe content-level classification, or None to preserve conflict."""
    baseline = record.get("contentHash")
    baseline_front_hash = record.get("frontMatterHash")
    if not isinstance(baseline, str) or not isinstance(baseline_front_hash, str):
        return None
    work_dir = sync_state_dir(project_dir) / "work"
    work_dir.mkdir(parents=True, exist_ok=True)
    snapshot = None
    try:
        import_source = pptx
        if fingerprint_paths(qmd, pptx, assets) != fingerprints:
            return None
        qmd_bytes, assets_bytes, image_bytes = read_content_inputs(qmd, assets)
        if fingerprint_paths(qmd, pptx, assets) != fingerprints:
            return None

        def captured_inputs_are_current() -> bool:
            try:
                if fingerprint_paths(qmd, pptx, assets) != fingerprints:
                    return False
                current_inputs = read_content_inputs(qmd, assets)
                return (current_inputs == (qmd_bytes, assets_bytes, image_bytes)
                        and fingerprint_paths(qmd, pptx, assets) == fingerprints)
            except (OSError, ValueError):
                return False

        if pptx.with_name("~$" + pptx.name).exists():
            snapshot = capture_open_pptx_snapshot(pptx, work_dir)
            if snapshot is None:
                return None
            import_source = snapshot
        candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
            import_source, qmd, work_dir, allow_stale_qmd=True,
        )
        if not captured_inputs_are_current():
            return None
        qmd_hash = content_hash_from_bytes(qmd_bytes, assets_bytes, image_bytes)
        pptx_hash = content_hash_from_bytes(
            candidate_qmd, candidate_assets, candidate_images,
            front_matter_hash=baseline_front_hash,
        )
        if not captured_inputs_are_current():
            return None
        qmd_changed = qmd_hash != baseline
        pptx_changed = pptx_hash != baseline
        if not qmd_changed and not pptx_changed:
            if sync_pause_path(project_dir).exists():
                return None
            if advance_content_checkpoint(project_dir, qmd, pptx, assets, document_id,
                                          record, fingerprints, qmd_hash):
                return "in_sync"
        if not pptx_changed and qmd_changed:
            return "qmd_changed"
        if not qmd_changed and pptx_changed:
            return "pptx_changed"
        if qmd_changed and pptx_changed and qmd_hash == pptx_hash:
            if sync_pause_path(project_dir).exists():
                return None
            if advance_content_checkpoint(project_dir, qmd, pptx, assets, document_id,
                                         record, fingerprints, qmd_hash):
                return "in_sync"
        return None
    except Exception:
        # Parsing, trial import, or content hashing uncertainty keeps the safe conflict.
        return None
    finally:
        remove_open_pptx_snapshot(snapshot)


def advance_content_checkpoint(project_dir: Path, qmd: Path, pptx: Path,
                               assets: Path, document_id: str, record: dict,
                               expected_fingerprints: dict[str, str | None],
                               content_hash: str) -> bool:
    """Atomically checkpoint a pair proven to have identical current content."""
    lock_path = project_dir / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
    with _atomic_lock(lock_path):
        if fingerprint_paths(qmd, pptx, assets) != expected_fingerprints:
            return False
        if sync_pause_path(project_dir).exists():
            return False
        qmd_bytes, assets_bytes, image_bytes = read_content_inputs(qmd, assets)
        pptx_bytes = pptx.read_bytes()
        verified_hash = content_hash_from_bytes(qmd_bytes, assets_bytes, image_bytes)
        front_hash = front_matter_hash_from_bytes(qmd_bytes)
        if verified_hash != content_hash:
            return False
        data = checkpoint_bytes(document_id, record["operation"],
                                fingerprint_bytes(qmd_bytes, pptx_bytes, assets_bytes),
                                verified_hash, front_hash)

        def state_is_unchanged() -> bool:
            try:
                qmd_now, assets_now, images_now = read_content_inputs(qmd, assets)
                return (
                    qmd_now == qmd_bytes and assets_now == assets_bytes
                    and images_now == image_bytes and pptx.read_bytes() == pptx_bytes
                    and fingerprint_paths(qmd, pptx, assets) == expected_fingerprints
                    and not sync_pause_path(project_dir).exists()
                )
            except (OSError, ValueError):
                return False

        if not state_is_unchanged():
            return False
        tx = FileTransaction(project_dir, document_id, paired_qmd_path=qmd)
        tx.stage(checkpoint_path(project_dir, document_id), data)
        tx.stage(baseline_path(project_dir, document_id), qmd_bytes)
        tx.commit()
    return True


def utc_timestamp() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


class StatusEventLog:
    """Append status transitions without allowing the advisory log to break sync."""

    def __init__(self, path: Path):
        self.path = path
        self.seq = self._read_last_seq()

    def _read_last_seq(self) -> int:
        try:
            lines = self.path.read_bytes().splitlines()
        except FileNotFoundError:
            return 0
        except OSError:
            return 0
        last_seq = 0
        for line in lines:
            try:
                value = json.loads(line.decode("utf-8"))
            except (UnicodeDecodeError, json.JSONDecodeError, TypeError):
                continue
            seq = value.get("seq") if isinstance(value, dict) else None
            if isinstance(seq, int) and not isinstance(seq, bool) and seq > 0:
                last_seq = seq
        return last_seq

    def append(self, stage: str, message: str) -> None:
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            try:
                existing = self.path.read_bytes()
            except FileNotFoundError:
                existing = b""
            lines = existing.splitlines(keepends=True)
            if len(lines) > 1000:
                lines = lines[-500:]
                existing = b"".join(lines)
                self.path.write_bytes(existing)
            seq = self.seq + 1
            event = {"seq": seq, "at": utc_timestamp(), "stage": stage, "message": message}
            with self.path.open("ab") as stream:
                if existing and not existing.endswith(b"\n"):
                    stream.write(b"\n")
                stream.write((json.dumps(event, ensure_ascii=False) + "\n").encode("utf-8"))
            self.seq = seq
        except Exception as exc:
            print(f"md-slide: could not append status event: {exc}", file=sys.stderr, flush=True)


def atomic_write_json(path: Path, value: dict, prefix: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = path.parent / f".{prefix}-{uuid.uuid4()}.tmp"
    try:
        temp_path.write_text(json.dumps(value, ensure_ascii=False) + "\n", encoding="utf-8")
        os.replace(temp_path, path)
    finally:
        try:
            temp_path.unlink()
        except FileNotFoundError:
            pass


def read_fresh_vscode_document(project_dir: Path, qmd: Path, max_age_seconds: int = 15):
    """Return the fresh VS Code state for this project-relative QMD, if present."""
    state_path = sync_state_dir(project_dir) / "vscode-state.json"
    try:
        state = json.loads(state_path.read_text(encoding="utf-8"))
        if not isinstance(state, dict) or not isinstance(state.get("documents"), list):
            return None
        now = datetime.now(timezone.utc)
        for document in state["documents"]:
            if not isinstance(document, dict) or not isinstance(document.get("relativePath"), str):
                continue
            updated_at = document.get("updatedAt")
            if not isinstance(updated_at, str):
                continue
            try:
                updated = datetime.fromisoformat(updated_at.replace("Z", "+00:00"))
            except (AttributeError, TypeError, ValueError):
                continue
            age = (now - updated.astimezone(timezone.utc)).total_seconds()
            if age < -5 or age > max_age_seconds:
                continue
            relative = document["relativePath"].replace("\\", "/")
            if (project_dir / relative).resolve() == qmd.resolve():
                return document
    except (OSError, json.JSONDecodeError):
        return None
    return None


def write_import_prompt(project_dir: Path, pptx: Path) -> dict:
    prompt = {
        "pptxFileName": pptx.name,
        "requestId": str(uuid.uuid4()),
        "requestedAt": utc_timestamp(),
    }
    atomic_write_json(sync_state_dir(project_dir) / "import-prompt.json", prompt, "import-prompt")
    return prompt


def remove_import_prompt(project_dir: Path, request_id: str | None) -> None:
    if request_id is None:
        return
    path = sync_state_dir(project_dir) / "import-prompt.json"
    try:
        prompt = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(prompt, dict) and prompt.get("requestId") == request_id:
            path.unlink()
    except (OSError, json.JSONDecodeError):
        pass


def import_approval_is_fresh(project_dir: Path, pptx: Path, request_id: str | None) -> bool:
    if not request_id:
        return False
    try:
        approval = json.loads((sync_state_dir(project_dir) / "import-approved.json").read_text(encoding="utf-8"))
        if not isinstance(approval, dict) or approval.get("promptRequestId") != request_id:
            return False
        if approval.get("pptxFileName") != pptx.name:
            return False
        approved = datetime.fromisoformat(approval.get("approvedAt", "").replace("Z", "+00:00"))
        age = (datetime.now(timezone.utc) - approved.astimezone(timezone.utc)).total_seconds()
        return -5 <= age <= 300
    except (OSError, json.JSONDecodeError, AttributeError, TypeError, ValueError):
        return False


def write_reopen_request(project_dir: Path, pptx: Path, auto_open: bool = False) -> dict:
    """Atomically publish a host-side PowerPoint reopen request."""
    requested_at = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
    request = {
        "pptxFileName": pptx.name,
        "requestedAt": requested_at,
        "requestId": str(uuid.uuid4()),
    }
    if auto_open:
        request["autoOpen"] = True
    state_dir = project_dir / ".md-slide-tool"
    state_dir.mkdir(parents=True, exist_ok=True)
    request_path = state_dir / "reopen-request.json"
    temp_path = state_dir / f".reopen-request-{request['requestId']}.tmp"
    try:
        temp_path.write_text(json.dumps(request, ensure_ascii=False) + "\n", encoding="utf-8")
        os.replace(temp_path, request_path)
    finally:
        try:
            temp_path.unlink()
        except FileNotFoundError:
            pass
    return request


def write_reopen_prompt(project_dir: Path, pptx: Path, reason: str = "qmd_changed") -> dict:
    """Atomically publish a host-side prompt for an open PowerPoint file."""
    requested_at = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
    prompt = {
        "pptxFileName": pptx.name,
        "requestId": str(uuid.uuid4()),
        "requestedAt": requested_at,
        "reason": reason,
    }
    state_dir = project_dir / ".md-slide-tool"
    state_dir.mkdir(parents=True, exist_ok=True)
    prompt_path = state_dir / "reopen-prompt.json"
    temp_path = state_dir / f".reopen-prompt-{prompt['requestId']}.tmp"
    try:
        temp_path.write_text(json.dumps(prompt, ensure_ascii=False) + "\n", encoding="utf-8")
        os.replace(temp_path, prompt_path)
    finally:
        try:
            temp_path.unlink()
        except FileNotFoundError:
            pass
    return prompt


def remove_reopen_prompt(project_dir: Path, request_id: str | None) -> None:
    """Remove a pending prompt only when it belongs to the current blocked episode."""
    if request_id is None:
        return
    prompt_path = project_dir / ".md-slide-tool" / "reopen-prompt.json"
    try:
        prompt = json.loads(prompt_path.read_text(encoding="utf-8"))
        if isinstance(prompt, dict) and prompt.get("requestId") == request_id:
            prompt_path.unlink()
    except FileNotFoundError:
        pass
    except (OSError, json.JSONDecodeError):
        # A malformed/stale host file must not break synchronization.
        pass


def reopen_approval_is_fresh(project_dir: Path, pptx: Path, request_id: str | None,
                             reason: str = "conflict_resolved") -> bool:
    if not request_id:
        return False
    try:
        approval = json.loads((sync_state_dir(project_dir) / "reopen-approved.json").read_text(encoding="utf-8"))
        if (not isinstance(approval, dict) or approval.get("pptxFileName") != pptx.name
                or approval.get("promptRequestId") != request_id
                or approval.get("reason") != reason):
            return False
        approved = datetime.fromisoformat(approval.get("approvedAt", "").replace("Z", "+00:00"))
        age = (datetime.now(timezone.utc) - approved.astimezone(timezone.utc)).total_seconds()
        return -5 <= age <= 300
    except (OSError, json.JSONDecodeError, AttributeError, TypeError, ValueError):
        return False


def pause_pair(target: Path, paused: bool) -> int:
    """Create or remove the project-wide automatic-sync pause marker."""
    target = target.resolve(strict=True)
    if not target.is_file() or target.suffix.lower() not in (".qmd", ".pptx"):
        raise ValueError("pause/resume target must be a QMD or PPTX file")
    marker = sync_pause_path(target.parent)
    if paused:
        marker.parent.mkdir(parents=True, exist_ok=True)
        try:
            marker.open("x", encoding="utf-8").close()
        except FileExistsError:
            print("Sync is already paused.")
            return 0
        print("Sync paused.")
        return 0
    try:
        marker.unlink()
    except FileNotFoundError:
        print("Sync is already active.")
        return 0
    print("Sync resumed.")
    return 0


def current_document_id(qmd: Path) -> str | None:
    path = assets_path(qmd)
    if not path.exists():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"invalid assets file: {exc}") from exc
    if not isinstance(data, dict):
        raise ValueError("invalid assets schema")
    if data.get("schemaVersion") == 2:
        value = data.get("documentId")
        if not valid_document_id(value):
            raise ValueError("invalid assets documentId")
        return value
    if data.get("schemaVersion") != 1 or not isinstance(data.get("elements"), list):
        raise ValueError("unsupported assets schema")
    return None


def bootstrap_document_id(qmd: Path) -> str:
    """Choose an ID while bootstrap is held, without publishing a partial pair.

    The render pipeline publishes schema-v2 assets and managed PPTX metadata
    together through its file transaction. Until that commit, legacy v1 assets
    and the previous PPTX remain untouched and import remains unavailable.
    """
    path = assets_path(qmd)
    if path.exists():
        data = json.loads(path.read_text(encoding="utf-8"))
    else:
        data = {"schemaVersion": 1, "slideSize": None, "elements": []}
    if data.get("schemaVersion") == 2:
        doc_id = data.get("documentId")
        if not valid_document_id(doc_id):
            raise ValueError("invalid assets documentId")
        return doc_id
    if data.get("schemaVersion") != 1 or not isinstance(data.get("elements"), list):
        raise ValueError("unsupported assets schema")
    # A legacy assets file may still be paired with an M3-marked PPTX from an
    # interrupted/older migration. Reuse only a complete, valid presentation
    # identity; never mint a conflicting ID over it.
    pptx = qmd.with_suffix(".pptx")
    doc_id = None
    if pptx.is_file():
        props = read_custom_properties(pptx)
        if any(key.startswith("md-slide-tool.") for key in props):
            doc_id = props.get("md-slide-tool.document-id")
            if (props.get("md-slide-tool.managed") != "1" or
                    props.get("md-slide-tool.format-version") != "1" or
                    not valid_document_id(doc_id)):
                raise ValueError("invalid paired PPTX document metadata")
    doc_id = doc_id or new_document_id()
    return doc_id


def status_pair(target: Path) -> int:
    """Print a read-only comparison for a managed same-stem QMD/PPTX pair."""
    target = target.resolve(strict=True)
    if not target.is_file() or target.suffix.lower() not in (".qmd", ".pptx"):
        raise ValueError("status target must be a QMD or PPTX file")
    qmd = target if target.suffix.lower() == ".qmd" else target.with_suffix(".qmd")
    pptx = target if target.suffix.lower() == ".pptx" else target.with_suffix(".pptx")
    assets = assets_path(qmd)
    if not qmd.is_file():
        raise ValueError("same-stem QMD is required")
    if assets.is_file():
        document_id = current_document_id(qmd)
    else:
        document_id = None
    if document_id is None and pptx.is_file():
        props = read_custom_properties(pptx)
        if props.get("md-slide-tool.managed") == "1" and props.get("md-slide-tool.format-version") == "1":
            document_id = props.get("md-slide-tool.document-id")
    if not valid_document_id(document_id):
        raise ValueError("target is not an M3-managed PPTX/QMD pair")

    current = fingerprint_paths(qmd, pptx, assets)
    record = load_checkpoint(qmd.parent, document_id)
    result = compare_checkpoint(record, current)
    print(f"Status: {result['status']}")
    print(f"QMD: {'MATCH' if result['matches']['qmd'] else ('NO_CHECKPOINT' if record is None else 'CHANGED')}")
    print(f"PPTX: {'MATCH' if result['matches']['pptx'] else ('NO_CHECKPOINT' if record is None else 'CHANGED')}")
    print(f"assets.json: {'MATCH' if result['matches']['assets'] else ('NO_CHECKPOINT' if record is None else 'CHANGED')}")
    print(f"Sync: {'paused' if sync_pause_path(qmd.parent).exists() else 'active'}")
    return 0


class StableJudgment:
    """Require two identical post-baseline samples before emitting a transition."""

    def __init__(self):
        self.settled_status = None
        self.settled_fingerprints = None
        self.candidate_status = None
        self.candidate_fingerprints = None
        self.candidate_count = 0

    def establish(self, status, fingerprints):
        self.settled_status = status
        self.settled_fingerprints = fingerprints
        self.discard_candidate()

    def discard_candidate(self):
        self.candidate_status = None
        self.candidate_fingerprints = None
        self.candidate_count = 0

    def observe(self, status, fingerprints):
        if self.settled_status is None:
            self.establish(status, fingerprints)
            return False
        if status == self.settled_status:
            self.establish(status, fingerprints)
            return False
        if status == self.candidate_status and fingerprints == self.candidate_fingerprints:
            self.candidate_count += 1
            if self.candidate_count >= 2:
                self.establish(status, fingerprints)
                return True
            return False
        self.candidate_status = status
        self.candidate_fingerprints = fingerprints
        self.candidate_count = 1
        return False


class StableSyncState:
    """Detect each new stable fingerprint episode without changing watch events."""

    def __init__(self):
        self.last_state = None
        self.candidate_state = None
        self.candidate_count = 0

    def observe(self, status, fingerprints):
        state = (status, tuple(sorted(fingerprints.items())))
        if state == self.last_state:
            self.candidate_state = None
            self.candidate_count = 0
            return False
        if state == self.candidate_state:
            self.candidate_count += 1
        else:
            self.candidate_state = state
            self.candidate_count = 1
        if self.candidate_count < 2:
            return False
        self.last_state = state
        self.candidate_state = None
        self.candidate_count = 0
        return True


class PptxOpenForSyncError(RuntimeError):
    pass


def document_lock_held(lock_path: Path) -> bool:
    """Probe the existing advisory lock without changing its owner metadata."""
    if not lock_path.is_file():
        return False
    try:
        stream = lock_path.open("r+b")
    except OSError:
        return True
    try:
        if os.name == "nt":
            import msvcrt
            stream.seek(0)
            try:
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError:
                return True
            try:
                stream.seek(0)
                msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
            except OSError:
                return True
        else:
            import fcntl
            try:
                fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError:
                return True
            fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        return False
    finally:
        stream.close()


def watch_pair(target: Path, interval_ms: int = 1000, emit_initial: bool = False,
               sync: bool = False) -> int:
    """Poll a managed pair and emit stable checkpoint-classification transitions."""
    target = target.resolve(strict=True)
    if not target.is_file() or target.suffix.lower() not in (".qmd", ".pptx"):
        raise ValueError("watch target must be a QMD or PPTX file")
    qmd = target if target.suffix.lower() == ".qmd" else target.with_suffix(".qmd")
    pptx = target if target.suffix.lower() == ".pptx" else target.with_suffix(".pptx")
    assets = assets_path(qmd)
    if not qmd.is_file() or not pptx.is_file() or not assets.is_file():
        raise ValueError("watch requires same-stem QMD, PPTX, and assets.json files")
    document_id = current_document_id(qmd)
    if not valid_document_id(document_id):
        raise ValueError("target is not an M3-managed PPTX/QMD pair")

    project_dir = qmd.parent
    lock_path = project_dir / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
    stopping = False

    def stop(_signum, _frame):
        nonlocal stopping
        stopping = True

    previous_handler = signal.signal(signal.SIGINT, stop)
    debounce = StableJudgment()
    sync_state = StableSyncState()
    lock_was_seen = False
    sync_block_episode = None
    qmd_open_blocked_episode = None
    qmd_prompt_request_id = None
    qmd_reopen_approval_request_id = None
    conflict_reopen_prompt_request_id = None
    conflict_reopen_prompt_pending = None
    conflict_episode_active = False
    conflict_episode_fingerprints = None
    conflict_resolution_failed_episode = None
    conflict_resolution_notified_episode = None
    content_recheck_cache = None
    conflict_resolved_event_episode = None
    status_event_log = StatusEventLog(sync_state_dir(project_dir) / "status-events.jsonl")
    previous_published_state = None
    try:
        published = json.loads((sync_state_dir(project_dir) / "sync-state.json").read_text(encoding="utf-8"))
        if isinstance(published, dict):
            previous_published_state = (published.get("judgment"), published.get("blockedReason"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError):
        pass
    sync_state_judgment = previous_published_state[0] if previous_published_state else None
    previous_blocked_reason = previous_published_state[1] if previous_published_state else None
    conflict_status_reported = (sync_state_dir(project_dir) / "conflict.json").is_file()
    conflict_resolution_pending = conflict_status_reported or sync_state_judgment == "conflict"
    attempted_sync_qmd = None
    attempted_sync_pptx = None
    attempted_pending_render = None
    buffer_diff_attempted = None
    paused_event_keys = set()
    import_prompt_episode = None
    import_prompt_request_id = None
    import_prompt_write_failed_episode = None
    qmd_dirty_blocked_episode = None
    sync_state_signature = None

    def emit_event(status, result):
        print(json.dumps({
            "timestamp": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "target": str(target),
            "judgment": status,
            "matches": result["matches"],
        }, ensure_ascii=False), flush=True)

    def emit_sync_event(event_type, status, result, **details):
        event = {
            "timestamp": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "target": str(target),
            "type": event_type,
            "judgment": status,
            "matches": result["matches"],
        }
        event.update(details)
        print(json.dumps(event, ensure_ascii=False), flush=True)

    def publish_sync_state(status, blocked_reason=None, pptx_fingerprint=None):
        nonlocal sync_state_judgment, sync_state_signature, previous_blocked_reason
        nonlocal conflict_status_reported, conflict_resolution_pending
        signature = (status, blocked_reason, pptx_fingerprint)
        if signature == sync_state_signature:
            return
        try:
            atomic_write_json(sync_state_dir(project_dir) / "sync-state.json", {
                "judgment": status,
                "updatedAt": utc_timestamp(),
                "blockedReason": blocked_reason,
                "pptxFingerprint": pptx_fingerprint,
                "relativePath": qmd.name,
            }, "sync-state")
        except OSError:
            # UI state is advisory and must not stop synchronization.
            pass
        old_judgment = sync_state_judgment
        if status != old_judgment:
            if status == "qmd_changed":
                status_event_log.append("start", "ビルド開始")
            elif status == "pptx_changed":
                status_event_log.append("start", "取り込み開始")
            elif status == "in_sync":
                if conflict_resolution_pending or old_judgment == "conflict":
                    status_event_log.append("complete", "競合を解決")
                    conflict_resolution_pending = False
                    conflict_status_reported = False
                elif old_judgment == "qmd_changed":
                    status_event_log.append("complete", "ビルド完了")
                elif old_judgment == "pptx_changed":
                    status_event_log.append("complete", "取り込み完了")
                elif old_judgment is not None and old_judgment != "conflict":
                    status_event_log.append("complete", "同期済み")
            sync_state_judgment = status
            if status != "conflict" and status != "in_sync":
                conflict_status_reported = False
        if blocked_reason and blocked_reason != previous_blocked_reason:
            status_event_log.append("progress", f"ブロック中: {blocked_reason}")
        previous_blocked_reason = blocked_reason
        sync_state_signature = signature

    def prepare_buffer_diff(result, fingerprints):
        nonlocal buffer_diff_attempted
        buffer_path = sync_state_dir(project_dir) / "vscode-buffer.json"
        if (sync_state_dir(project_dir) / "buffer-diff-applied.json").is_file():
            return
        try:
            value = json.loads(buffer_path.read_text(encoding="utf-8"))
            if (not isinstance(value, dict) or value.get("relativePath") != qmd.name
                    or not isinstance(value.get("text"), str)
                    or not isinstance(value.get("updatedAt"), str)):
                raise ValueError("invalid VS Code buffer record")
            buffer_bytes = value["text"].encode("utf-8")
            key = (fingerprints["pptx"], sha256_bytes(buffer_bytes), value["updatedAt"])
            if key == buffer_diff_attempted:
                return
            diff_path = sync_state_dir(project_dir) / "buffer-diff.json"
            try:
                existing = json.loads(diff_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                existing = None
            if (isinstance(existing, dict)
                and existing.get("pptxFingerprint") != fingerprints["pptx"]):
                remove_buffer_diff_state(project_dir, remove_buffer=True)
                return
            if value.get("pptxFingerprint") != fingerprints["pptx"]:
                # A capture belongs to the exact blocked PPTX state that the
                # user authorized. Never reuse it after the deck changes.
                try:
                    buffer_path.unlink()
                except FileNotFoundError:
                    pass
                return
            pptx_lock = pptx.with_name("~$" + pptx.name)
            snapshot = None
            try:
                source = pptx
                if pptx_lock.exists():
                    snapshot = capture_open_pptx_snapshot(
                        pptx, sync_state_dir(project_dir) / "work",
                    )
                    if snapshot is None:
                        raise RuntimeError("could not capture a stable PPTX snapshot for buffer diff")
                    source = snapshot
                (sync_state_dir(project_dir) / "work").mkdir(parents=True, exist_ok=True)
                candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
                    source, qmd, sync_state_dir(project_dir) / "work", allow_stale_qmd=True,
                )
                if fingerprint_paths(qmd, pptx, assets_path(qmd)) != fingerprints:
                    return
                record = create_buffer_diff_record(
                    project_dir, qmd, buffer_bytes, value["updatedAt"], fingerprints["pptx"],
                    candidate_qmd, candidate_assets, candidate_images,
                )
            finally:
                remove_open_pptx_snapshot(snapshot)
            buffer_diff_attempted = key
            try:
                buffer_path.unlink()
            except FileNotFoundError:
                pass
            emit_sync_event(
                "sync_buffer_diff_ready", "pptx_changed", result,
                diffId=record["diffId"], pptxFingerprint=fingerprints["pptx"],
            )
        except FileNotFoundError:
            return
        except Exception as exc:
            buffer_diff_attempted = (fingerprints.get("pptx"), "failed")
            emit_sync_event(
                "sync_buffer_diff_failed", "pptx_changed", result, reason=str(exc),
            )

    def emit_sync_paused_once(status, result, fingerprints):
        key = (status, tuple(sorted(fingerprints.items())))
        if key in paused_event_keys:
            return
        paused_event_keys.add(key)
        emit_sync_event(
            "sync_paused", status, result,
            message="同期は一時停止中です。再開後に保留中の変更を同期します。",
        )

    def publish_qmd_open_prompt(status, result, episode):
        nonlocal qmd_open_blocked_episode, qmd_prompt_request_id
        if qmd_open_blocked_episode == episode:
            return
        qmd_open_blocked_episode = episode
        try:
            prompt = write_reopen_prompt(project_dir, pptx)
        except OSError as exc:
            qmd_prompt_request_id = None
            emit_sync_event(
                "sync_reopen_prompt_failed", status, result, reason=str(exc),
            )
        else:
            qmd_prompt_request_id = prompt["requestId"]
            emit_sync_event(
                "sync_reopen_prompt_requested", status, result, **prompt,
            )

    try:
        while not stopping:
            effective_blocked_reason = None
            if document_lock_held(lock_path):
                lock_was_seen = True
                debounce.discard_candidate()
            else:
                current = fingerprint_paths(qmd, pptx, assets)
                record = load_checkpoint(project_dir, document_id)
                if document_lock_held(lock_path):
                    # The operation may have started after the first probe.
                    # Discard this snapshot rather than classify transaction writes.
                    lock_was_seen = True
                    debounce.discard_candidate()
                else:
                    result = compare_checkpoint(record, current)
                    status = result["status"]
                    fingerprints = current
                    if retire_stale_buffer_diff_state(project_dir, fingerprints.get("pptx")):
                        buffer_diff_attempted = None
                    applied_path = sync_state_dir(project_dir) / "buffer-diff-applied.json"
                    vscode_document = read_fresh_vscode_document(project_dir, qmd)
                    qmd_is_dirty = (
                        vscode_document is not None and vscode_document.get("isDirty") is True
                    )
                    buffer_apply_waiting = applied_path.is_file() and qmd_is_dirty
                    if buffer_apply_waiting:
                        effective_blocked_reason = "qmd_dirty"
                        waiting_episode = (status, tuple(sorted(fingerprints.items())))
                        if qmd_dirty_blocked_episode != waiting_episode:
                            emit_sync_event(
                                "sync_blocked", status, result,
                                reason="qmd_dirty",
                                message="VS Code の QMD に未保存の変更があるため同期を保留しています。保存すると再開します。",
                            )
                            qmd_dirty_blocked_episode = waiting_episode
                    if (conflict_reopen_prompt_pending is not None
                            and not pptx.with_name("~$" + pptx.name).exists()):
                        remove_reopen_prompt(project_dir, conflict_reopen_prompt_pending)
                        if (conflict_reopen_prompt_request_id == conflict_reopen_prompt_pending
                                and not reopen_approval_is_fresh(
                                    project_dir, pptx, conflict_reopen_prompt_pending,
                                )):
                            conflict_reopen_prompt_request_id = None
                        conflict_reopen_prompt_pending = None
                    byte_status = status
                    was_byte_conflict = byte_status == "conflict"
                    if sync and was_byte_conflict:
                        sync_state.observe(byte_status, fingerprints)
                    byte_conflict_stable = sync and was_byte_conflict and sync_state.last_state == (
                        byte_status, tuple(sorted(fingerprints.items()))
                    )
                    reclassified = False
                    if (byte_conflict_stable and record is not None and not buffer_apply_waiting
                            and record.get("contentHash") and record.get("frontMatterHash")):
                        recheck_key = tuple(sorted(fingerprints.items()))
                        if content_recheck_cache is None or content_recheck_cache[0] != recheck_key:
                            content_recheck_cache = (
                                recheck_key,
                                recheck_conflict_content(project_dir, qmd, pptx, assets,
                                                         document_id, record, fingerprints),
                            )
                        content_status = content_recheck_cache[1]
                        if content_status is not None:
                            status = content_status
                            result = {**result, "status": status}
                            reclassified = True
                    elif not was_byte_conflict:
                        content_recheck_cache = None
                    diff_path = sync_state_dir(project_dir) / "buffer-diff.json"
                    try:
                        existing_diff = json.loads(diff_path.read_text(encoding="utf-8"))
                    except (OSError, json.JSONDecodeError):
                        existing_diff = None
                    if (isinstance(existing_diff, dict)
                            and existing_diff.get("pptxFingerprint") != fingerprints["pptx"]):
                        remove_buffer_diff_state(project_dir, remove_buffer=True)
                        buffer_diff_attempted = None
                    is_sync_paused = sync and sync_pause_path(project_dir).exists()
                    if not is_sync_paused:
                        paused_event_keys.clear()

                    if sync and not was_byte_conflict:
                        sync_state.observe(status, fingerprints)
                    sync_is_stable = (
                        byte_conflict_stable if was_byte_conflict else
                        sync and sync_state.last_state == (status, tuple(sorted(fingerprints.items())))
                    )
                    if (sync_is_stable and not was_byte_conflict and not buffer_apply_waiting
                            and status in ("qmd_changed", "pptx_changed")
                            and not pptx.with_name("~$" + pptx.name).exists()
                            and not qmd_is_dirty
                            and effective_blocked_reason is None
                            and not (sync_state_dir(project_dir) / "vscode-buffer.json").is_file()
                            and record is not None and record.get("contentHash")
                            and record.get("frontMatterHash")):
                        content_status = recheck_conflict_content(
                            project_dir, qmd, pptx, assets, document_id, record, fingerprints,
                        )
                        if content_status == "in_sync":
                            status = "in_sync"
                            result = {**result, "status": status}
                            sync_state.observe(status, fingerprints)
                            sync_is_stable = True
                    buffer_excluded_slide_ids = set()
                    if sync_is_stable:
                        if applied_path.is_file() and not buffer_apply_waiting:
                            consume_buffer_diff_applied(
                                project_dir, qmd, fingerprints["pptx"], document_id,
                            )
                        buffer_episode = None if buffer_apply_waiting else buffer_diff_episode_matches(
                            project_dir, qmd, fingerprints["pptx"], document_id,
                        )
                        if buffer_episode is not None:
                            buffer_excluded_slide_ids = set(buffer_episode["matchedChoices"])
                            if (buffer_episode.get("classifiedAs") is None
                                    and buffer_episode["complete"] and buffer_excluded_slide_ids):
                                choices = buffer_episode["matchedChoices"]
                                next_status = None
                                if any(choice == "qmd" for choice in choices.values()):
                                    next_status = "qmd_changed"
                                elif status != "in_sync" and checkpoint_buffer_pptx_selection(
                                    project_dir, qmd, pptx, assets, document_id, record, fingerprints,
                                ):
                                    next_status = "in_sync"
                                elif status == "in_sync":
                                    next_status = "in_sync"
                                if next_status is not None and next_status != status:
                                    status = next_status
                                    result = {**result, "status": status}
                                    reclassified = True
                                    sync_state.observe(status, fingerprints)
                                    sync_is_stable = True
                                if next_status is not None:
                                    mark_buffer_diff_episode_classified(project_dir, next_status)
                    current_episode = (status, tuple(sorted(fingerprints.items())))
                    if is_sync_paused and qmd_open_blocked_episode is not None:
                        remove_reopen_prompt(project_dir, qmd_prompt_request_id)
                        qmd_prompt_request_id = None
                        qmd_open_blocked_episode = None
                    if is_sync_paused and import_prompt_episode is not None:
                        remove_import_prompt(project_dir, import_prompt_request_id)
                        import_prompt_episode = None
                        import_prompt_request_id = None
                        import_prompt_write_failed_episode = None
                    if (qmd_open_blocked_episode is not None
                            and qmd_open_blocked_episode != current_episode):
                        # A T-423 approval belongs to the blocked QMD episode. If
                        # PowerPoint closes after saving while both sides changed,
                        # preserve that approval through conflict resolution and its
                        # eventual normalization render.
                        if (status == "conflict"
                                and qmd_open_blocked_episode[0] == "qmd_changed"
                                and reopen_approval_is_fresh(
                                    project_dir, pptx, qmd_prompt_request_id,
                                    reason="qmd_changed",
                                )):
                            qmd_reopen_approval_request_id = qmd_prompt_request_id
                        remove_reopen_prompt(project_dir, qmd_prompt_request_id)
                        qmd_prompt_request_id = None
                        qmd_open_blocked_episode = None
                    if import_prompt_episode is not None and import_prompt_episode != current_episode:
                        remove_import_prompt(project_dir, import_prompt_request_id)
                        import_prompt_episode = None
                        import_prompt_request_id = None
                        import_prompt_write_failed_episode = None
                    if sync_is_stable and reclassified:
                        resolved_episode = (tuple(sorted(fingerprints.items())), status)
                        if conflict_resolved_event_episode != resolved_episode:
                            emit_sync_event("sync_conflict_resolved", status, result,
                                            resolved_judgment=status)
                            conflict_resolved_event_episode = resolved_episode
                        conflict_episode_active = False
                    conflict_fingerprint_key = tuple(sorted(fingerprints.items()))
                    if (sync_is_stable and status == "conflict"
                            and conflict_episode_fingerprints is not None
                            and conflict_episode_fingerprints != conflict_fingerprint_key):
                        # A changed stable fingerprint is a new conflict episode.
                        conflict_status_reported = False
                        for stale_name in ("conflict.json", "conflict-resolution.json",
                                           "conflict-whole-resolution.json"):
                            try:
                                (sync_state_dir(project_dir) / stale_name).unlink()
                            except FileNotFoundError:
                                pass
                        conflict_episode_active = False
                    if (sync_is_stable and status == "conflict" and not conflict_episode_active
                            and not buffer_apply_waiting):
                        conflict_id = None
                        conflict_snapshot = None
                        try:
                            conflict_source = pptx
                            if pptx.with_name("~$" + pptx.name).exists():
                                conflict_snapshot = capture_open_pptx_snapshot(
                                    pptx, sync_state_dir(project_dir) / "work",
                                )
                                if conflict_snapshot is None:
                                    raise RuntimeError("could not capture a stable PPTX snapshot")
                                conflict_source = conflict_snapshot
                            candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
                                conflict_source, qmd, sync_state_dir(project_dir) / "work",
                                allow_stale_qmd=True,
                            )
                            _qbytes, _qassets, qimages = read_content_inputs(qmd, assets)
                            conflict = create_conflict_record(
                                project_dir, qmd, pptx, qimages,
                                candidate_qmd, candidate_assets, candidate_images,
                                excluded_slide_ids=buffer_excluded_slide_ids,
                            )
                            conflict_id = conflict["conflictId"]
                        except Exception as exc:
                            # Keep a manifest with no selectable slides when the
                            # trial import cannot safely describe either side.
                            import_failure_reason = str(exc).strip() or type(exc).__name__
                            try:
                                conflict_id = create_unavailable_conflict_record(
                                    project_dir, import_failure_reason,
                                )["conflictId"]
                            except OSError:
                                pass
                        else:
                            import_failure_reason = None
                        finally:
                            remove_open_pptx_snapshot(conflict_snapshot)
                        changed_sides = []
                        if not result["matches"]["qmd"] or not result["matches"]["assets"]:
                            changed_sides.append("qmd")
                        if not result["matches"]["pptx"]:
                            changed_sides.append("pptx")
                        emit_sync_event(
                            "sync_conflict", status, result,
                            changed_sides=changed_sides,
                            **({"conflictId": conflict_id} if conflict_id else {}),
                            **({"reason": import_failure_reason} if import_failure_reason else {}),
                            message="両側の変更が競合したため同期を停止しました。手動で解決してください。",
                        )
                        if not conflict_status_reported and conflict_id:
                            status_event_log.append("progress", "競合を検知")
                            conflict_status_reported = True
                            conflict_resolution_pending = True
                        conflict_episode_active = True
                        conflict_episode_fingerprints = conflict_fingerprint_key
                    elif sync_is_stable and status != "conflict":
                        conflict_episode_active = False
                        conflict_episode_fingerprints = None
                        for stale_name in ("conflict.json", "conflict-resolution.json",
                                           "conflict-whole-resolution.json"):
                            try:
                                (sync_state_dir(project_dir) / stale_name).unlink()
                            except FileNotFoundError:
                                pass

                    # A resolution is honored only for the published conflict ID.
                    # A malformed, stale, or absent file leaves the conflict intact.
                    if (sync_is_stable and not is_sync_paused and status == "conflict"
                            and not buffer_apply_waiting
                            and not sync_pause_path(project_dir).exists()):
                        conflict_path = sync_state_dir(project_dir) / "conflict.json"
                        resolution_path = sync_state_dir(project_dir) / "conflict-resolution.json"
                        whole_resolution_path = sync_state_dir(project_dir) / "conflict-whole-resolution.json"
                        resolution_bytes = None
                        whole_resolution = None
                        try:
                            conflict_bytes = conflict_path.read_bytes()
                            conflict = json.loads(conflict_bytes.decode("utf-8"))
                            if whole_resolution_path.exists():
                                if resolution_path.exists():
                                    raise ValueError("multiple conflict resolution files are present")
                                resolution_bytes = whole_resolution_path.read_bytes()
                                whole_resolution = json.loads(resolution_bytes.decode("utf-8"))
                                resolution = None
                            else:
                                resolution_bytes = resolution_path.read_bytes()
                                resolution = json.loads(resolution_bytes.decode("utf-8"))
                            conflict_id = conflict.get("conflictId") if isinstance(conflict, dict) else None
                            selected_resolution = whole_resolution if whole_resolution is not None else resolution
                            if (not isinstance(conflict_id, str) or not isinstance(selected_resolution, dict)
                                    or selected_resolution.get("conflictId") != conflict_id):
                                conflict = resolution = None
                                whole_resolution = None
                        except FileNotFoundError:
                            conflict = resolution = None
                        except (OSError, UnicodeDecodeError, json.JSONDecodeError, AttributeError,
                                ValueError) as exc:
                            conflict = resolution = None
                            # Do not retry a failed read inside the error handler: a
                            # permission or transient I/O error may recur. Keep this
                            # retryable, while deduplicating its notification episode.
                            failure_key = (tuple(sorted(fingerprints.items())),
                                           f"read-error:{type(exc).__name__}")
                            if conflict_resolution_notified_episode != failure_key:
                                conflict_resolution_notified_episode = failure_key
                                emit_sync_event(
                                    "sync_failed", status, result,
                                    phase="conflict_resolution", reason=str(exc),
                                )
                        if conflict is not None and (resolution is not None or whole_resolution is not None):
                            episode_key = (tuple(sorted(fingerprints.items())),
                                           sha256_bytes(resolution_bytes))
                            if conflict_resolution_failed_episode != episode_key:
                                resolution_snapshot = None
                                applied = False
                                try:
                                    # Validate only resolution-controlled fields here. PPTX
                                    # snapshot/import and file I/O errors remain retryable.
                                    is_open = pptx.with_name("~$" + pptx.name).exists()
                                    vscode_document = read_fresh_vscode_document(project_dir, qmd)
                                    if vscode_document is not None and vscode_document.get("isDirty") is True:
                                        raise RuntimeError("QMD has unsaved VS Code changes")
                                    if whole_resolution is not None:
                                        validate_conflict_whole_resolution(conflict, whole_resolution)
                                        applied = apply_qmd_conflict_resolution(
                                            project_dir, qmd, pptx, assets, document_id,
                                            conflict, whole_resolution, fingerprints, is_open,
                                        )
                                    else:
                                        validate_conflict_resolution(conflict, resolution)
                                        source = pptx
                                        if is_open:
                                            resolution_snapshot = capture_open_pptx_snapshot(
                                                pptx, sync_state_dir(project_dir) / "work",
                                            )
                                            if resolution_snapshot is None:
                                                raise RuntimeError("could not capture a stable PPTX snapshot")
                                            source = resolution_snapshot
                                        candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
                                            source, qmd, sync_state_dir(project_dir) / "work",
                                            allow_stale_qmd=True,
                                        )
                                        _qbytes, _qassets, current_images = read_content_inputs(qmd, assets)
                                        current_conflict = create_conflict_record(
                                            project_dir, qmd, pptx, current_images,
                                            candidate_qmd, candidate_assets, candidate_images,
                                        )
                                        if current_conflict.get("conflictId") != conflict_id:
                                            raise RuntimeError("conflict changed while the resolution was open")
                                        applied = apply_conflict_resolution(
                                            project_dir, qmd, pptx, assets, document_id,
                                            conflict, resolution,
                                            (candidate_qmd, candidate_assets, candidate_images),
                                            fingerprints, is_open,
                                        )
                                    if not applied:
                                        raise RuntimeError("conflict changed before resolution could be applied")
                                except Exception as exc:
                                    if conflict_resolution_notified_episode != episode_key:
                                        conflict_resolution_notified_episode = episode_key
                                        emit_sync_event(
                                            "sync_failed", status, result,
                                            phase="conflict_resolution", reason=str(exc),
                                        )
                                    # Only structurally invalid user-authored resolution data
                                    # is held until its bytes change. Candidate/import and I/O
                                    # errors can recover while fingerprints stay the same.
                                    conflict_resolution_failed_episode = (
                                        episode_key if isinstance(exc, InvalidConflictResolution) else None
                                    )
                                finally:
                                    remove_open_pptx_snapshot(resolution_snapshot)
                                if applied:
                                    conflict_resolution_failed_episode = None
                                    conflict_resolution_notified_episode = None
                                    conflict_episode_active = False
                                    conflict_episode_fingerprints = None
                                    remove_buffer_diff_state(project_dir)
                                    new_current = fingerprint_paths(qmd, pptx, assets)
                                    new_record = load_checkpoint(project_dir, document_id)
                                    new_result = compare_checkpoint(new_record, new_current)
                                    emit_sync_event(
                                        "sync_conflict_resolved", new_result["status"], new_result,
                                        resolved_judgment=new_result["status"],
                                        conflictId=conflict_id,
                                        render_deferred=is_open,
                                    )
                                    if is_open:
                                        try:
                                            prompt = write_reopen_prompt(
                                                project_dir, pptx, reason="conflict_resolved",
                                            )
                                        except OSError as exc:
                                            emit_sync_event(
                                                "sync_reopen_prompt_failed", new_result["status"], new_result,
                                                reason=str(exc),
                                            )
                                        else:
                                            conflict_reopen_prompt_pending = prompt["requestId"]
                                            conflict_reopen_prompt_request_id = prompt["requestId"]
                                            emit_sync_event(
                                                "sync_reopen_prompt_requested", new_result["status"], new_result,
                                                **prompt,
                                            )
                                    current = fingerprints = new_current
                                    result = new_result
                                    status = new_result["status"]
                                    byte_status = status
                                    was_byte_conflict = False
                                    byte_conflict_stable = False
                                    reclassified = False
                                    sync_is_stable = False
                                    sync_state.observe(status, fingerprints)
                    if sync_is_stable and status not in ("qmd_changed", "pptx_changed"):
                        sync_block_episode = None

                    if lock_was_seen and debounce.settled_status is None:
                        # If a transaction overlaps startup, use its first unlocked
                        # state as the baseline rather than emitting an initial event.
                        debounce.establish(status, fingerprints)
                        lock_was_seen = False
                        if emit_initial:
                            emit_event(status, result)
                    else:
                        # After startup, resume debounce against the last settled
                        # judgment so completed transactions can emit transitions.
                        lock_was_seen = False
                        is_initial = debounce.settled_status is None
                        transitioned = debounce.observe(status, fingerprints)
                        if transitioned or (is_initial and emit_initial):
                            emit_event(status, result)

                    if (sync_is_stable and is_sync_paused and
                            status in ("qmd_changed", "pptx_changed")):
                        emit_sync_paused_once(status, result, fingerprints)

                    if sync_is_stable and not is_sync_paused and status == "qmd_changed":
                        if fingerprints["qmd"] != attempted_sync_qmd:
                            # The Excel/PowerPoint lock file is adjacent to the paired PPTX.
                            pptx_lock = pptx.with_name("~$" + pptx.name)
                            episode = (status, tuple(sorted(fingerprints.items())))
                            vscode_document = read_fresh_vscode_document(project_dir, qmd)
                            if vscode_document is not None and vscode_document.get("isDirty") is True:
                                effective_blocked_reason = "qmd_dirty"
                                if qmd_dirty_blocked_episode != episode:
                                    emit_sync_event("sync_blocked", status, result,
                                                    reason="qmd_dirty",
                                                    message="VS Code の QMD に未保存の変更があるため同期を保留しています。保存すると再開します。")
                                    qmd_dirty_blocked_episode = episode
                                sync_block_episode = episode
                            elif pptx_lock.exists():
                                if sync_block_episode != episode:
                                    emit_sync_event(
                                        "sync_blocked", status, result,
                                        reason="pptx_open",
                                        message="PPTX が開かれているため同期を停止しました。PowerPoint で保存して閉じてください。",
                                    )
                                sync_block_episode = episode
                                publish_qmd_open_prompt(status, result, episode)
                            elif sync_pause_path(project_dir).exists():
                                emit_sync_paused_once(status, result, fingerprints)
                            else:
                                sync_block_episode = None
                                remove_reopen_prompt(project_dir, qmd_prompt_request_id)
                                qmd_prompt_request_id = None
                                try:
                                    # Keep stdout machine-readable JSON Lines; existing
                                    # renderer progress remains visible on stderr.
                                    render_code = run_locked(
                                        qmd, ["render"], render_stdout=sys.stderr,
                                        require_pptx_closed=True,
                                        render_started=lambda: emit_sync_event(
                                            "sync_started", status, result
                                        ),
                                    )
                                except PptxOpenForSyncError:
                                    if sync_block_episode != episode:
                                        emit_sync_event(
                                            "sync_blocked", status, result,
                                            reason="pptx_open",
                                            message="PPTX が開かれているため同期を停止しました。PowerPoint で保存して閉じてください。",
                                        )
                                    sync_block_episode = episode
                                    publish_qmd_open_prompt(status, result, episode)
                                except Exception as exc:
                                    attempted_sync_qmd = fingerprints["qmd"]
                                    render_code = 1
                                    failure_reason = str(exc)
                                else:
                                    attempted_sync_qmd = fingerprints["qmd"]
                                    failure_reason = f"render exited with status {render_code}"
                                if sync_block_episode != episode:
                                    if render_code == 0:
                                        clear_pending_normalization(project_dir, document_id)
                                        emit_sync_event("sync_succeeded", status, result)
                                        if not pptx.with_name("~$" + pptx.name).exists():
                                            try:
                                                # Preserve the explicit T-422 confirmation for a
                                                # deck that was open during this QMD episode.
                                                request = write_reopen_request(
                                                    project_dir, pptx,
                                                    auto_open=qmd_open_blocked_episode != episode,
                                                )
                                                status_event_log.append("progress", "PowerPoint を開く要求")
                                            except OSError as exc:
                                                emit_sync_event(
                                                    "sync_reopen_request_failed", status, result,
                                                    reason=str(exc),
                                                )
                                            else:
                                                emit_sync_event(
                                                    "sync_reopen_requested", status, result,
                                                    **request,
                                                )
                                            qmd_open_blocked_episode = None
                                    else:
                                        # The render preprocessor can add stable IDs to the
                                        # source QMD before Quarto fails. Suppress that
                                        # render-produced fingerprint too; retry only after a
                                        # later stable edit is observed.
                                        try:
                                            after_render = fingerprint_paths(qmd, pptx, assets)
                                            after_record = load_checkpoint(project_dir, document_id)
                                            after_status = compare_checkpoint(after_record, after_render)["status"]
                                            if after_status == "qmd_changed":
                                                attempted_sync_qmd = after_render["qmd"]
                                        except (OSError, ValueError):
                                            pass
                                        emit_sync_event(
                                            "sync_failed", status, result,
                                            reason=failure_reason,
                                        )

                    if sync_is_stable and not is_sync_paused and status == "pptx_changed":
                        if fingerprints["pptx"] != attempted_sync_pptx:
                            pptx_lock = pptx.with_name("~$" + pptx.name)
                            episode = (status, tuple(sorted(fingerprints.items())))
                            vscode_document = read_fresh_vscode_document(project_dir, qmd)
                            qmd_is_dirty = vscode_document is not None and vscode_document.get("isDirty") is True
                            if qmd_is_dirty:
                                effective_blocked_reason = "qmd_dirty"
                                if qmd_dirty_blocked_episode != episode:
                                    emit_sync_event("sync_blocked", status, result,
                                                    reason="qmd_dirty",
                                                    message="VS Code の QMD に未保存の変更があるため同期を保留しています。保存すると再開します。")
                                    qmd_dirty_blocked_episode = episode
                                prepare_buffer_diff(result, fingerprints)
                                sync_block_episode = episode
                            elif sync_pause_path(project_dir).exists():
                                emit_sync_paused_once(status, result, fingerprints)
                            else:
                                pptx_is_open = pptx_lock.exists()
                                snapshot = None
                                skip_import = False
                                if pptx_is_open:
                                    work_dir = sync_state_dir(project_dir) / "work"
                                    snapshot = capture_open_pptx_snapshot(pptx, work_dir)
                                    if snapshot is None:
                                        # PowerPoint may be midway through a save. Retry on
                                        # the next poll without prompting or advancing state.
                                        skip_import = True
                                    else:
                                        try:
                                            candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
                                                snapshot, qmd, work_dir,
                                                bypass_qmd_baseline_guard=True,
                                            )
                                            same_content = (
                                                _qmd_import_content(candidate_qmd)
                                                == _qmd_import_content(qmd.read_bytes())
                                                and json.loads(candidate_assets.decode("utf-8"))
                                                == json.loads(assets.read_text(encoding="utf-8"))
                                            )
                                            if same_content:
                                                for image_path, candidate_bytes in candidate_images.items():
                                                    current_image = (project_dir / image_path).resolve()
                                                    try:
                                                        current_image.relative_to(project_dir.resolve())
                                                    except ValueError:
                                                        same_content = False
                                                        break
                                                    if (not current_image.is_file()
                                                            or current_image.read_bytes() != candidate_bytes):
                                                        same_content = False
                                                        break
                                        except Exception:
                                            # A structurally invalid presentation proceeds
                                            # through the existing import error/prompt flow.
                                            same_content = False
                                        if same_content:
                                            if sync_pause_path(project_dir).exists():
                                                emit_sync_paused_once(status, result, fingerprints)
                                            else:
                                                try:
                                                    advanced = advance_snapshot_checkpoint(
                                                        project_dir, qmd, pptx, snapshot, assets,
                                                        document_id, fingerprints,
                                                    )
                                                except (OSError, ValueError, RuntimeError) as exc:
                                                    emit_sync_event(
                                                        "sync_failed", status, result,
                                                        phase="checkpoint", reason=str(exc),
                                                    )
                                                    advanced = False
                                                if advanced:
                                                    attempted_sync_pptx = fingerprints["pptx"]
                                                    sync_block_episode = None
                                                    emit_sync_event(
                                                        "sync_checkpoint_advanced", status, result,
                                                        operation="import",
                                                    )
                                            skip_import = True
                                            remove_open_pptx_snapshot(snapshot)

                                if not skip_import and sync_pause_path(project_dir).exists():
                                    emit_sync_paused_once(status, result, fingerprints)
                                    remove_open_pptx_snapshot(snapshot)
                                    skip_import = True
                                if not skip_import:
                                    # An open, clean VS Code buffer requires an explicit import approval.
                                    if vscode_document is not None:
                                        if import_prompt_episode != episode:
                                            import_prompt_episode = episode
                                            try:
                                                prompt = write_import_prompt(project_dir, pptx)
                                            except OSError as exc:
                                                import_prompt_request_id = None
                                                import_prompt_write_failed_episode = episode
                                                emit_sync_event("sync_import_prompt_failed", status, result,
                                                                reason=str(exc))
                                            else:
                                                import_prompt_request_id = prompt["requestId"]
                                                emit_sync_event("sync_import_prompt_requested", status, result,
                                                                **prompt)
                                        if (import_prompt_write_failed_episode == episode
                                                or not import_approval_is_fresh(
                                                    project_dir, pptx, import_prompt_request_id)):
                                            remove_open_pptx_snapshot(snapshot)
                                            time.sleep(interval_ms / 1000)
                                            continue
                                    if sync_pause_path(project_dir).exists():
                                        emit_sync_paused_once(status, result, fingerprints)
                                        remove_open_pptx_snapshot(snapshot)
                                        time.sleep(interval_ms / 1000)
                                        continue
                                    sync_block_episode = None
                                    phase = "import"
                                    failure_reason = None
                                    emit_sync_event("sync_started", status, result, phase=phase)
                                    try:
                                        import_input = snapshot if snapshot is not None else pptx
                                        import_code = run_locked(
                                            qmd, ["import", str(import_input)],
                                            render_stdout=sys.stderr,
                                            require_pptx_closed=not pptx_is_open,
                                            read_only_pptx=pptx_is_open,
                                            defer_render=pptx_is_open,
                                            bypass_qmd_baseline_guard=pptx_is_open,
                                        )
                                        if import_code != 0:
                                            failure_reason = f"import exited with status {import_code}"
                                        elif not pptx_is_open:
                                            phase = "render"
                                            if pptx_lock.exists():
                                                raise PptxOpenForSyncError("paired PPTX is open")
                                            render_code = run_locked(
                                                qmd, ["render"], render_stdout=sys.stderr,
                                                require_pptx_closed=True,
                                            )
                                            if render_code != 0:
                                                failure_reason = f"render exited with status {render_code}"
                                    except PptxOpenForSyncError:
                                        if sync_block_episode != episode:
                                            emit_sync_event(
                                                "sync_blocked", status, result,
                                                reason="pptx_open",
                                                message="PPTX が開かれているため同期を停止しました。PowerPoint で保存して閉じてください。",
                                            )
                                        sync_block_episode = episode
                                    except Exception as exc:
                                        attempted_sync_pptx = fingerprints["pptx"]
                                        failure_reason = str(exc)
                                        emit_sync_event(
                                            "sync_failed", status, result,
                                            phase=phase,
                                            reason=failure_reason,
                                        )
                                    else:
                                        attempted_sync_pptx = fingerprints["pptx"]
                                        if import_prompt_request_id is not None:
                                            remove_import_prompt(project_dir, import_prompt_request_id)
                                            try:
                                                (sync_state_dir(project_dir) / "import-approved.json").unlink()
                                            except FileNotFoundError:
                                                pass
                                            import_prompt_request_id = None
                                            import_prompt_episode = None
                                        if failure_reason is not None:
                                            if phase == "render":
                                                try:
                                                    after_render = fingerprint_paths(qmd, pptx, assets)
                                                    after_record = load_checkpoint(project_dir, document_id)
                                                    after_status = compare_checkpoint(after_record, after_render)["status"]
                                                    if after_status == "qmd_changed":
                                                        attempted_sync_qmd = after_render["qmd"]
                                                except (OSError, ValueError):
                                                    pass
                                            emit_sync_event(
                                                "sync_failed", status, result,
                                                phase=phase,
                                                reason=failure_reason,
                                            )
                                        else:
                                            if phase == "render":
                                                clear_pending_normalization(project_dir, document_id)
                                            emit_sync_event(
                                                "sync_succeeded", status, result,
                                                phase=phase,
                                            )
                                    remove_open_pptx_snapshot(snapshot)

                    if (sync_is_stable and not is_sync_paused
                            and not sync_pause_path(project_dir).exists() and status == "in_sync"
                            and pending_normalization_path(project_dir, document_id).exists()):
                        pending_fingerprint = tuple(sorted(fingerprints.items()))
                        pptx_lock = pptx.with_name("~$" + pptx.name)
                        if not pptx_lock.exists() and pending_fingerprint != attempted_pending_render:
                            episode = (status, pending_fingerprint)
                            vscode_document = read_fresh_vscode_document(project_dir, qmd)
                            if vscode_document is not None and vscode_document.get("isDirty") is True:
                                effective_blocked_reason = "qmd_dirty"
                                if qmd_dirty_blocked_episode != episode:
                                    emit_sync_event(
                                        "sync_blocked", status, result,
                                        reason="qmd_dirty",
                                        message="VS Code の QMD に未保存の変更があるため同期を保留しています。保存すると再開します。",
                                    )
                                    qmd_dirty_blocked_episode = episode
                            else:
                                emit_sync_event("sync_started", status, result, phase="render")
                                try:
                                    render_code = run_locked(
                                        qmd, ["render"], render_stdout=sys.stderr,
                                        require_pptx_closed=True,
                                    )
                                    if render_code != 0:
                                        raise RuntimeError(f"render exited with status {render_code}")
                                except PptxOpenForSyncError:
                                    emit_sync_event(
                                        "sync_blocked", status, result,
                                        reason="pptx_open",
                                        message="PPTX が開かれているため同期を停止しました。PowerPoint で保存して閉じてください。",
                                    )
                                except Exception as exc:
                                    attempted_pending_render = pending_fingerprint
                                    emit_sync_event(
                                        "sync_failed", status, result,
                                        phase="render", reason=str(exc),
                                    )
                                else:
                                    clear_pending_normalization(project_dir, document_id)
                                    attempted_pending_render = None
                                    emit_sync_event(
                                        "sync_succeeded", status, result, phase="render",
                                    )
                                    approved_request_id = None
                                    if reopen_approval_is_fresh(
                                        project_dir, pptx, conflict_reopen_prompt_request_id,
                                        reason="conflict_resolved",
                                    ):
                                        approved_request_id = conflict_reopen_prompt_request_id
                                    elif reopen_approval_is_fresh(
                                        project_dir, pptx, qmd_reopen_approval_request_id,
                                        reason="qmd_changed",
                                    ):
                                        approved_request_id = qmd_reopen_approval_request_id
                                    if approved_request_id is not None:
                                        try:
                                            request = write_reopen_request(project_dir, pptx)
                                            status_event_log.append("progress", "PowerPoint を開く要求")
                                        except OSError as exc:
                                            emit_sync_event(
                                                "sync_reopen_request_failed", status, result,
                                                reason=str(exc),
                                            )
                                        else:
                                            emit_sync_event(
                                                "sync_reopen_requested", status, result, **request,
                                            )
                                    conflict_reopen_prompt_request_id = None
                                    qmd_reopen_approval_request_id = None
                    if (effective_blocked_reason is None and not applied_path.is_file()):
                        try:
                            (sync_state_dir(project_dir) / "buffer-diff.json").unlink()
                        except FileNotFoundError:
                            pass
                    publish_sync_state(status, effective_blocked_reason, fingerprints["pptx"])
            time.sleep(interval_ms / 1000)
    finally:
        signal.signal(signal.SIGINT, previous_handler)
    return 0


def run_locked(qmd: Path, operation: list[str], render_stdout=None,
               require_pptx_closed: bool = False, render_started=None,
               read_only_pptx: bool = False, defer_render: bool = False,
               bypass_qmd_baseline_guard: bool = False) -> int:
    qmd = qmd.resolve(strict=True)
    if not qmd.is_file() or qmd.suffix.lower() != ".qmd":
        raise ValueError("paired input must be a QMD file")
    project_dir = qmd.parent
    doc_id = current_document_id(qmd)
    lock_base = project_dir / ".md-slide-tool" / "locks"
    if operation[0] == "import" and doc_id is None:
        raise ValueError("unmanaged legacy presentation; render with an M3-capable version first")

    def invoke(active_id: str) -> int:
        pptx_lock = qmd.with_suffix(".pptx").with_name("~$" + qmd.with_suffix(".pptx").name)
        if require_pptx_closed and pptx_lock.exists():
            raise PptxOpenForSyncError("paired PPTX is open")
        recover_transactions(project_dir, active_id, qmd)
        if operation[0] == "render":
            if require_pptx_closed and pptx_lock.exists():
                raise PptxOpenForSyncError("paired PPTX is open")
            if render_started is not None:
                render_started()
            shell = Path(__file__).resolve().parent / "render-current-pipeline.sh"
            command = ["bash", str(shell), str(qmd), active_id]
            return subprocess.call(command, stdout=render_stdout)
        importer = Path(__file__).resolve().parent / "import-pptx.py"
        if require_pptx_closed and pptx_lock.exists():
            raise PptxOpenForSyncError("paired PPTX is open")
        # Keep trial import transactions under a short system temp path. They
        # create nested transaction journals; nesting beneath the project's
        # .md-slide-tool/work path can exceed Windows MAX_PATH.
        work_dir = Path(tempfile.gettempdir())
        snapshot = Path(operation[1]).resolve(strict=True)
        try:
            candidate_qmd, _candidate_assets, _candidate_images = preflight_snapshot_import(
                snapshot, qmd, work_dir,
                bypass_qmd_baseline_guard=bypass_qmd_baseline_guard,
            )
        except Exception as exc:
            raise RuntimeError(f"import exited with status 1: {exc}") from exc
        with tempfile.TemporaryDirectory(prefix="ic-", dir=work_dir) as temp_name:
            candidate_path = Path(temp_name) / qmd.name
            candidate_path.write_bytes(candidate_qmd)
            command = [sys.executable, str(importer), "--pptx", str(snapshot),
                       "--qmd", str(qmd), "--locked", "--candidate-qmd",
                       str(candidate_path)]
            if read_only_pptx:
                command.append("--read-only-pptx")
            if defer_render:
                command.append("--defer-render")
            if bypass_qmd_baseline_guard:
                command.append("--bypass-qmd-baseline-guard")
            return subprocess.call(command, stdout=render_stdout)

    if doc_id is None:
        # Keep bootstrap through reread, render, and paired-file commit. The
        # document lock is acquired before any work; neither lock is released
        # until schema-v2 assets and the managed PPTX have been published.
        bootstrap_context = _atomic_lock(lock_base / "bootstrap" / bootstrap_key(qmd) / "owner.lock")
        document_context = None
        bootstrap_context.__enter__()
        try:
            recover_bootstrap_transactions(project_dir, qmd)
            doc_id = current_document_id(qmd) or bootstrap_document_id(qmd)
            document_context = _atomic_lock(lock_base / "document" / doc_id / "owner.lock")
            document_context.__enter__()
        except BaseException:
            bootstrap_context.__exit__(*sys.exc_info())
            raise
        try:
            return invoke(doc_id)
        finally:
            bootstrap_context.__exit__(*sys.exc_info())
            document_context.__exit__(*sys.exc_info())
    with _atomic_lock(lock_base / "document" / doc_id / "owner.lock"):
        pptx_lock = qmd.with_suffix(".pptx").with_name("~$" + qmd.with_suffix(".pptx").name)
        if require_pptx_closed and pptx_lock.exists():
            raise PptxOpenForSyncError("paired PPTX is open")
        recover_transactions(project_dir, doc_id, qmd)
        return invoke(doc_id)


def main() -> int:
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="command", required=True)
    render = sub.add_parser("render")
    render.add_argument("qmd")
    imp = sub.add_parser("import")
    imp.add_argument("pptx")
    status = sub.add_parser("status")
    status.add_argument("file")
    pause = sub.add_parser("pause")
    pause.add_argument("file")
    resume = sub.add_parser("resume")
    resume.add_argument("file")
    watch = sub.add_parser("watch")
    watch.add_argument("file")
    watch.add_argument("--interval-ms", type=int, default=1000)
    watch.add_argument("--emit-initial", action="store_true")
    watch.add_argument("--sync", action="store_true")
    args = parser.parse_args()
    if args.command == "status":
        return status_pair(Path(args.file))
    if args.command == "pause":
        return pause_pair(Path(args.file), True)
    if args.command == "resume":
        return pause_pair(Path(args.file), False)
    if args.command == "watch":
        if args.interval_ms < 10:
            raise ValueError("watch interval must be at least 10 ms")
        return watch_pair(Path(args.file), args.interval_ms, args.emit_initial, args.sync)
    if args.command == "render":
        qmd = Path(args.qmd)
        return run_locked(qmd, ["render"])
    pptx = Path(args.pptx).resolve(strict=True)
    qmd = pptx.with_suffix(".qmd")
    return run_locked(qmd, ["import", str(pptx)])


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
