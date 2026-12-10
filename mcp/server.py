"""MCP interface for rendering and inspecting slide decks."""

from __future__ import annotations

import base64
import importlib.util
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
import uuid
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from mcp.server.fastmcp import FastMCP
from mcp.types import ImageContent, TextContent
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
DECKS_ROOT = Path(os.environ.get("MD_SLIDE_TOOL_DECKS", ROOT / "decks")).resolve()
TEMPLATE_ROOT = Path(__file__).resolve().parent / "templates"
RENDER_TIMEOUT_SECONDS = 300
COM_TIMEOUT_SECONDS = 120
DECK_ID_RE = re.compile(r"^[0-9a-f]{32}$")
WARNING_RE = re.compile(r"^.*M7-WARNING:.*$", re.MULTILINE)
_render_lock = threading.RLock()
_com_lock = threading.Lock()
_render_context = threading.local()
mcp = FastMCP("md-slide-tool", host="127.0.0.1", port=8765)


class DeckError(ValueError):
    """A user-facing deck or template error."""


class StageError(RuntimeError):
    def __init__(self, stage: str, message: str, exit_code: int | None = None, stderr_tail: str = ""):
        super().__init__(message)
        self.stage = stage
        self.exit_code = exit_code
        self.stderr_tail = stderr_tail


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _template_dir(template_id: str) -> Path:
    if template_id != "company_blue":
        raise DeckError(f"Unknown template_id: {template_id}")
    path = TEMPLATE_ROOT / template_id
    if not (path / "template.pptx").is_file() or not (path / "style.css").is_file():
        raise DeckError(f"Template files are missing for {template_id}")
    return path


def _deck_dir(deck_id: str) -> Path:
    if not DECK_ID_RE.fullmatch(deck_id):
        raise DeckError(f"Invalid deck_id: {deck_id}")
    path = (DECKS_ROOT / deck_id).resolve()
    if path.parent != DECKS_ROOT:
        raise DeckError(f"Invalid deck_id: {deck_id}")
    if not path.is_dir():
        raise DeckError(f"Deck not found: {deck_id}")
    return path


def _qmd_path(deck_dir: Path) -> Path:
    files = sorted(deck_dir.glob("*.qmd"))
    if len(files) != 1:
        raise DeckError(f"Deck QMD is missing or ambiguous: {deck_dir.name}")
    return files[0]


def _read_deck(deck_id: str) -> tuple[Path, dict[str, Any], Path]:
    folder = _deck_dir(deck_id)
    metadata_path = folder / "deck.json"
    if not metadata_path.is_file():
        raise DeckError(f"Deck metadata is missing: {deck_id}")
    metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
    return folder, metadata, _qmd_path(folder)


def _template_palette(pptx_path: Path) -> list[dict[str, str]]:
    from zipfile import ZipFile
    from xml.etree import ElementTree

    with ZipFile(pptx_path) as archive:
        name = next((n for n in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", n)), None)
        if name is None:
            return []
        root = ElementTree.fromstring(archive.read(name))
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    scheme = root.find(f".//{ns}clrScheme")
    if scheme is None:
        return []
    palette = []
    for item in list(scheme):
        color = next(iter(item), None)
        if color is None:
            continue
        value = color.attrib.get("lastClr") or color.attrib.get("val")
        if value:
            palette.append({"name": item.tag.rsplit("}", 1)[-1], "hex": f"#{value.upper()}"})
    return palette


def _template_info(template_id: str) -> dict[str, Any]:
    folder = _template_dir(template_id)
    presentation = Presentation(str(folder / "template.pptx"))
    generator_spec = importlib.util.spec_from_file_location("mcp_m7_generate", ROOT / "scripts" / "m7_generate.py")
    if generator_spec is None or generator_spec.loader is None:
        raise RuntimeError("Could not load scripts/m7_generate.py")
    generator = importlib.util.module_from_spec(generator_spec)
    generator_spec.loader.exec_module(generator)
    accent = generator._accent_color(presentation)
    return {
        "template_id": template_id,
        "name": "Company Blue",
        "slide_size_cm": {
            "width": round(presentation.slide_width / 360000, 2),
            "height": round(presentation.slide_height / 360000, 2),
        },
        "palette": _template_palette(folder / "template.pptx"),
        "standard_card_outline": {
            "source": "scripts/m7_generate.py:_accent_color, _rounded_card, and _draw_slot",
            "color_hex": f"#{accent}" if accent is not None else None,
            "width_pt": 2.25,
        },
        "materials": {
            "blocks": ["flowv", "flowh", "grid", "cols3h", "cols3v", "compare", "band"],
            "variants": ["cards", "text", "sep"],
            "slots": {"fields": ["name", "x", "y", "w", "h"], "unit": "cm"},
            "sizes": ["fill", "auto"],
            "card_image": "Specify an image filename in the third field of a card item.",
            "ordinary_qmd": ["headings", "bullet lists", "tables", "bold", "other standard QMD"],
        },
        "density": "Keep the number of elements low and text large; use illustrations to fill remaining space.",
        "notes": [
            "Specify images by filename only; actual image placement is a later step.",
            "Do not put image syntax in the body.",
            "Content without a block directive is rendered as ordinary body content.",
        ],
    }


def _write_qmd(path: Path, title: str, subtitle: str, body: str) -> None:
    front = "---\n" + f"title: {json.dumps(title, ensure_ascii=False)}\n"
    front += f"subtitle: {json.dumps(subtitle, ensure_ascii=False)}\n"
    front += "reference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n"
    path.write_text(front + body.rstrip() + "\n", encoding="utf-8", newline="\n")


def _devcontainer_command() -> list[str]:
    # `devcontainer up` is idempotent and starts the existing container when stopped.
    executable = shutil.which("devcontainer")
    if executable:
        return [executable]
    user_profile = Path(os.environ.get("USERPROFILE", Path.home()))
    candidates = sorted(user_profile.glob(".vscode/extensions/ms-vscode-remote.remote-containers-*/dev-containers-user-cli/dist/spec-node/devContainersSpecCLI.js"))
    if candidates and shutil.which("node"):
        return [shutil.which("node"), os.fspath(candidates[-1])]
    raise StageError("container_start", "Dev Containers CLI is unavailable (install @devcontainers/cli or the VS Code Dev Containers extension)")


def _remaining_timeout(default: int) -> float:
    deadline = getattr(_render_context, "deadline", None)
    if deadline is None:
        return float(default)
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        raise TimeoutError(f"render timed out after {RENDER_TIMEOUT_SECONDS} seconds")
    return min(float(default), remaining)


def _ensure_container() -> list[str]:
    docker = shutil.which("docker") or r"C:\Program Files\Docker\Docker\resources\bin\docker.exe"
    if not Path(docker).is_file():
        raise StageError("container_start", "Docker CLI is unavailable")
    id_file = ROOT / ".mcp-container-id"
    container_id = id_file.read_text(encoding="ascii").strip() if id_file.is_file() else ""
    try:
        if container_id:
            inspect = subprocess.run([docker, "inspect", "--format", "{{.State.Status}}", container_id], capture_output=True, text=True, timeout=_remaining_timeout(15))
            if inspect.returncode == 0:
                if inspect.stdout.strip() != "running":
                    started = subprocess.run([docker, "start", container_id], capture_output=True, text=True, timeout=_remaining_timeout(60))
                    if started.returncode:
                        raise StageError("container_start", "Could not start the existing dev container", started.returncode, (started.stderr or started.stdout)[-4000:])
                return [docker, "exec", container_id]
        executable = _devcontainer_command()
        command = executable + ["up", "--workspace-folder", str(ROOT), "--id-label", "md-slide-tool.mcp=server"]
        result = subprocess.run(command, capture_output=True, text=True, timeout=_remaining_timeout(RENDER_TIMEOUT_SECONDS))
    except TimeoutError:
        raise
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise StageError("container_start", f"Could not start the dev container: {exc}") from exc
    if result.returncode:
        tail = (result.stderr or result.stdout)[-4000:]
        raise StageError("container_start", f"Could not start the dev container (exit {result.returncode})", result.returncode, tail)
    payload = next((line for line in reversed(result.stdout.splitlines()) if line.startswith("{")), "{}")
    try:
        container_id = json.loads(payload)["containerId"]
    except (json.JSONDecodeError, KeyError) as exc:
        raise StageError("container_start", "Dev Containers CLI did not return a container ID", result.returncode, result.stdout[-4000:]) from exc
    id_file.write_text(container_id, encoding="ascii")
    return [docker, "exec", container_id]


def _render_in_container(qmd: Path) -> tuple[str, int]:
    executable = _ensure_container()
    rel = qmd.relative_to(ROOT).as_posix()
    command = executable + ["python3", "/work/scripts/m3_entry.py", "render", f"/work/{rel}"]
    try:
        result = subprocess.run(command, capture_output=True, text=True, timeout=_remaining_timeout(RENDER_TIMEOUT_SECONDS))
    except subprocess.TimeoutExpired as exc:
        raise TimeoutError(f"render timed out after {RENDER_TIMEOUT_SECONDS} seconds") from exc
    output = (result.stdout or "") + "\n" + (result.stderr or "")
    if result.returncode:
        raise StageError("render", f"render exited with status {result.returncode}", result.returncode, (result.stderr or result.stdout)[-4000:])
    return output, result.returncode


def _powerpoint_export(deck_dir: Path, pptx_path: Path) -> list[Path]:
    image_dir = deck_dir / "images"
    image_dir.mkdir(exist_ok=True)
    for image in image_dir.glob("slide-*.png"):
        image.unlink()
    pid_file = deck_dir / ".powerpoint-pid"
    helper = Path(__file__).with_name("export_powerpoint.py")
    if not _com_lock.acquire(timeout=_remaining_timeout(COM_TIMEOUT_SECONDS)):
        raise TimeoutError(f"PowerPoint export timed out after {COM_TIMEOUT_SECONDS} seconds")
    try:
        try:
            process = subprocess.Popen(
                [sys.executable, os.fspath(helper), os.fspath(pptx_path), os.fspath(image_dir), os.fspath(pid_file)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
            )
            try:
                stdout, stderr = process.communicate(timeout=_remaining_timeout(COM_TIMEOUT_SECONDS))
            except subprocess.TimeoutExpired:
                if pid_file.exists():
                    try:
                        pid = int(pid_file.read_text(encoding="ascii"))
                        subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True, timeout=10)
                    except (ValueError, OSError, subprocess.TimeoutExpired):
                        pass
                process.kill()
                process.communicate()
                raise TimeoutError(f"PowerPoint export timed out after {COM_TIMEOUT_SECONDS} seconds")
            if process.returncode:
                raise StageError("powerpoint_export", "PowerPoint export failed", process.returncode, (stderr or stdout)[-4000:])
        finally:
            pid_file.unlink(missing_ok=True)
    finally:
        _com_lock.release()
    images = sorted(image_dir.glob("slide-*.png"))
    if not images:
        raise RuntimeError("PowerPoint export produced no slide images")
    return images


def _render_deck(deck_id: str) -> list[TextContent | ImageContent]:
    deck_dir, metadata, qmd = _read_deck(deck_id)
    pptx_path = qmd.with_suffix(".pptx")
    if not pptx_path.is_file():
        raise DeckError(f"Rendered PowerPoint is missing: {deck_id}")
    images = _powerpoint_export(deck_dir, pptx_path)
    warnings = metadata.pop("last_warnings", [])
    summary = {
        "deck_id": deck_id,
        "slide_count": len(images),
        "warnings": warnings,
        "images": [p.name for p in images],
    }
    blocks: list[TextContent | ImageContent] = [TextContent(type="text", text=json.dumps(summary, ensure_ascii=False))]
    for path in images:
        blocks.append(ImageContent(type="image", data=base64.b64encode(path.read_bytes()).decode("ascii"), mimeType="image/png"))
    return blocks


def _run_render(deck_id: str) -> list[TextContent | ImageContent]:
    deck_dir, metadata, qmd = _read_deck(deck_id)
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        return [TextContent(type="text", text=json.dumps({"deck_id": deck_id, "timed_out": True, "error": f"render lock timed out after {RENDER_TIMEOUT_SECONDS} seconds"}, ensure_ascii=False))]
    _render_context.deadline = time.monotonic() + RENDER_TIMEOUT_SECONDS
    try:
        try:
            output, _ = _render_in_container(qmd)
            metadata["last_warnings"] = WARNING_RE.findall(output)
            metadata["updated_at"] = _now()
            (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            return _render_deck(deck_id)
        except TimeoutError as exc:
            return [TextContent(type="text", text=json.dumps({"deck_id": deck_id, "timed_out": True, "error": str(exc)}, ensure_ascii=False))]
        except StageError as exc:
            return [TextContent(type="text", text=json.dumps({"deck_id": deck_id, "stage": exc.stage, "exit_code": exc.exit_code, "error": str(exc), "stderr_tail": exc.stderr_tail}, ensure_ascii=False))]
        except Exception as exc:
            return [TextContent(type="text", text=json.dumps({"deck_id": deck_id, "stage": "powerpoint_export", "exit_code": None, "error": str(exc), "stderr_tail": ""}, ensure_ascii=False))]
    finally:
        del _render_context.deadline
        _render_lock.release()


@mcp.tool()
def templates_list() -> dict[str, Any]:
    """List the available deck templates."""
    _template_dir("company_blue")
    return {"templates": [{"id": "company_blue", "name": "Company Blue"}]}


@mcp.tool()
def template_info(template_id: str) -> dict[str, Any]:
    """Return a catalog of the template's dimensions, colors, and QMD materials."""
    return _template_info(template_id)


@mcp.tool()
def deck_render(template_id: str, name: str, title: str, subtitle: str, qmd_body: str) -> list[TextContent | ImageContent]:
    """Create a deck from QMD body text, render it, and return slide images."""
    template = _template_dir(template_id)
    deck_id = uuid.uuid4().hex
    deck_dir = DECKS_ROOT / deck_id
    deck_dir.mkdir(parents=True, exist_ok=False)
    shutil.copy2(template / "template.pptx", deck_dir / "template.pptx")
    shutil.copy2(template / "style.css", deck_dir / "style.css")
    qmd = deck_dir / "deck.qmd"
    _write_qmd(qmd, title, subtitle, qmd_body)
    now = _now()
    metadata = {"deck_id": deck_id, "name": name, "title": title, "subtitle": subtitle, "template_id": template_id, "created_at": now, "updated_at": now}
    (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return _run_render(deck_id)


@mcp.tool()
def deck_update(deck_id: str, qmd_body: str, title: str | None = None, subtitle: str | None = None) -> list[TextContent | ImageContent]:
    """Replace the body of an existing deck's QMD and render it again."""
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        return [TextContent(type="text", text=json.dumps({"deck_id": deck_id, "timed_out": True, "error": f"render lock timed out after {RENDER_TIMEOUT_SECONDS} seconds"}, ensure_ascii=False))]
    try:
        deck_dir, metadata, qmd = _read_deck(deck_id)
        old_title, old_subtitle, _old_body = _parse_qmd(qmd.read_text(encoding="utf-8"))
        new_title = title if title is not None else old_title
        new_subtitle = subtitle if subtitle is not None else old_subtitle
        _write_qmd(qmd, new_title, new_subtitle, qmd_body)
        metadata["title"] = new_title
        metadata["subtitle"] = new_subtitle
        metadata["updated_at"] = _now()
        (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return _run_render(deck_id)
    finally:
        _render_lock.release()


def _parse_qmd(text: str) -> tuple[str, str, str]:
    if not text.startswith("---\n") or "\n---\n" not in text[4:]:
        return "", "", text
    end = text.index("\n---\n", 4)
    front = text[4:end]
    values: dict[str, str] = {}
    for key in ("title", "subtitle"):
        match = re.search(rf"^{key}:\s*(.+)$", front, re.MULTILINE)
        if match:
            try:
                values[key] = json.loads(match.group(1))
            except json.JSONDecodeError:
                values[key] = match.group(1).strip('"\'')
    body = text[end + 5:]
    if body.startswith("\n"):
        body = body[1:]
    return values.get("title", ""), values.get("subtitle", ""), body


@mcp.tool()
def deck_preview(deck_id: str) -> list[TextContent | ImageContent]:
    """Export images from an existing deck's current PPTX without rendering."""
    return _render_deck(deck_id)


@mcp.tool()
def deck_get_qmd(deck_id: str) -> dict[str, str]:
    """Return the current QMD for a deck."""
    _folder, _metadata, qmd = _read_deck(deck_id)
    return {"deck_id": deck_id, "qmd": qmd.read_text(encoding="utf-8")}


@mcp.tool()
def decks_list() -> dict[str, Any]:
    """List decks and their slide counts."""
    decks = []
    if not DECKS_ROOT.is_dir():
        return {"decks": []}
    for folder in sorted(DECKS_ROOT.iterdir()):
        if not folder.is_dir() or not DECK_ID_RE.fullmatch(folder.name):
            continue
        try:
            metadata = json.loads((folder / "deck.json").read_text(encoding="utf-8"))
            qmd = _qmd_path(folder)
            pptx = qmd.with_suffix(".pptx")
            slides = len(Presentation(str(pptx)).slides) if pptx.is_file() else 0
            decks.append({"deck_id": folder.name, "name": metadata["name"], "title": metadata["title"], "slide_count": slides, "updated_at": metadata["updated_at"]})
        except (OSError, ValueError, KeyError):
            continue
    return {"decks": decks}


if __name__ == "__main__":
    mcp.run(transport="streamable-http")
