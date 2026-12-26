"""MCP interface for rendering and inspecting slide decks."""

from __future__ import annotations

import base64
import ctypes
import io
import json
import os
import re
import signal
import shutil
import subprocess
import tempfile
import threading
import time
import uuid
import sys
from contextlib import suppress
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Literal
from typing_extensions import TypedDict

from mcp.server.fastmcp import FastMCP
from mcp.types import ImageContent, TextContent
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]


class ImagePayload(TypedDict):
    filename: str
    content_base64: str


class ImageUploadResult(TypedDict):
    src: str


def _terminate_process_tree(process: subprocess.Popen[str]) -> None:
    """Stop a timed-out command and descendants that may hold its output pipes."""
    if os.name == "nt":
        job = getattr(process, "_md_slide_job_handle", None)
        terminated = bool(job and _kernel32().TerminateJobObject(job, 1))
        if job:
            _close_process_job(process)
        if not terminated:
            try:
                subprocess.run(
                    ["taskkill", "/PID", str(process.pid), "/T", "/F"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=5,
                    check=False,
                )
            except (OSError, subprocess.TimeoutExpired):
                pass
    else:
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except (OSError, ProcessLookupError):
            pass

    if process.poll() is None:
        process.kill()
    try:
        process.wait(timeout=2)
    except subprocess.TimeoutExpired:
        pass
    for pipe in (process.stdout, process.stderr):
        if pipe is not None:
            pipe.close()


def _kernel32():
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateJobObjectW.restype = ctypes.c_void_p
    kernel32.AssignProcessToJobObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    kernel32.AssignProcessToJobObject.restype = ctypes.c_int
    kernel32.TerminateJobObject.argtypes = [ctypes.c_void_p, ctypes.c_uint]
    kernel32.TerminateJobObject.restype = ctypes.c_int
    kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
    return kernel32


def _attach_windows_job(process: subprocess.Popen[str]) -> None:
    """Assign the command to a Job Object so descendants can be killed together."""
    if os.name != "nt":
        return
    try:
        kernel32 = _kernel32()
        job = kernel32.CreateJobObjectW(None, None)
        if not job:
            return
        if not kernel32.AssignProcessToJobObject(job, ctypes.c_void_p(process._handle)):
            kernel32.CloseHandle(job)
            return
        process._md_slide_job_handle = job
    except (OSError, AttributeError):
        return


def _close_process_job(process: subprocess.Popen[str]) -> None:
    job = getattr(process, "_md_slide_job_handle", None)
    if job:
        _kernel32().CloseHandle(job)
        process._md_slide_job_handle = None


def _run_capture(command: list[str], *, timeout: float, text: bool = True) -> subprocess.CompletedProcess[str]:
    """Run a captured command with a bounded timeout for the entire process tree."""
    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=text,
        encoding="utf-8" if text else None,
        errors="replace" if text else None,
        creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
        start_new_session=os.name != "nt",
    )
    _attach_windows_job(process)
    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        _terminate_process_tree(process)
        raise
    finally:
        _close_process_job(process)
    return subprocess.CompletedProcess(command, process.returncode, stdout, stderr)


def _main_repository_root() -> Path:
    """Resolve the main checkout root even when this server runs in a worktree."""
    try:
        result = _run_capture(
            ["git", "-C", os.fspath(ROOT), "rev-parse", "--git-common-dir"],
            timeout=5,
        )
        if result.returncode == 0 and result.stdout.strip():
            common_dir = Path(result.stdout.strip())
            if not common_dir.is_absolute():
                common_dir = ROOT / common_dir
            return common_dir.resolve().parent
    except (OSError, subprocess.SubprocessError):
        pass
    return ROOT


MAIN_REPOSITORY_ROOT = _main_repository_root()
PROJECTS_ROOT = (MAIN_REPOSITORY_ROOT / "projects").resolve()
_DECKS_OVERRIDE = os.environ.get("MD_SLIDE_TOOL_DECKS")
DECKS_ROOT = Path(_DECKS_OVERRIDE).resolve() if _DECKS_OVERRIDE else PROJECTS_ROOT
LEGACY_DECKS_ROOT = (MAIN_REPOSITORY_ROOT / "decks").resolve()
TEMPLATE_ROOT = Path(__file__).resolve().parent / "templates"
BUILTIN_TEMPLATES = {
    "company_blue": "Company Blue",
    "garden_green": "Garden Green",
    "waves_blue": "Waves Blue",
}
TEMPLATE_ID_RE = re.compile(r"^[a-z][a-z0-9_-]{0,62}$")
WAVES_BLUE_PALETTE = [
    {"name": "blue", "hex": "#2563EB"},
    {"name": "deep_navy", "hex": "#0E2954"},
    {"name": "navy", "hex": "#0F2A4D"},
    {"name": "slate", "hex": "#64748B"},
    {"name": "light", "hex": "#E2E8F0"},
    {"name": "white", "hex": "#FFFFFF"},
]
RENDER_TIMEOUT_SECONDS = 300
COM_TIMEOUT_SECONDS = 120
DOCKER_ENGINE_TIMEOUT_SECONDS = 300
DOCKER_ENGINE_RETRY_SECONDS = 5
PROJECTS_CONTAINER_ROOT = "/work/projects"
DECKS_OVERRIDE_CONTAINER_ROOT = "/mcp-decks"
DECK_ID_RE = re.compile(r"^[0-9a-f]{32}$")
WARNING_RE = re.compile(r"^.*M7-WARNING:.*$", re.MULTILINE)
WARNING_DETAIL_RE = re.compile(r"^.*M7-WARNING-DETAIL:\s*(\{.*\})\s*$", re.MULTILINE)
SLOT_LABEL_RE = re.compile(r"^画像スロット：\s*(.*?)\s*$")
WINDOWS_INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
WINDOWS_RESERVED_NAME_RE = re.compile(r"^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?$", re.IGNORECASE)
_render_lock = threading.RLock()
_com_lock = threading.Lock()
_render_context = threading.local()
MCP_INSTRUCTIONS = "For slide creation or revision, start with get_creation_guide. Design each page's information relationships before positions and formatting; choose frames or other visual cues according to the design guide so grouping, reading order and hierarchy remain clear. Report needed images as proposals. Follow the returned workflow and design guide through QMD generation and independent review. Review content and presenter-note wording before writing QMD and again during verification. Preserve template colors and material roles by default; consult the guide before introducing or changing a color role. Use template_info facts to select master_index and its layout_index; optional master_name/layout_name verify those indexes, and cover_layout_index can select the first slide layout. Unknown template roles are reported as null with a reason. For freeform decks, locked elements follow the saved manual PowerPoint design and must not be changed or removed; inspect preserved_elements and use the explicit unlock_preserved selectors only when intentional."
mcp = FastMCP("md-slide-tool", instructions=MCP_INSTRUCTIONS, host="127.0.0.1", port=8765)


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
    if template_id not in _template_registry():
        raise DeckError(f"Unknown template_id: {template_id}")
    path = TEMPLATE_ROOT / template_id
    if not (path / "template.pptx").is_file() or not (path / "style.css").is_file():
        raise DeckError(f"Template files are missing for {template_id}")
    return path


def _validate_template_selection(
    template_id: str,
    selection: Any,
    template_path: Path | None = None,
) -> dict[str, Any] | None:
    if selection is None:
        return None
    if not isinstance(selection, dict):
        raise DeckError("template_selection must be an object")
    allowed = {"master_index", "layout_index", "cover_layout_index", "master_name", "layout_name"}
    unknown = set(selection) - allowed
    if unknown:
        raise DeckError("template_selection has unsupported keys: " + ", ".join(sorted(unknown)))
    for key in ("master_index", "layout_index"):
        if key not in selection:
            raise DeckError(f"template_selection.{key} is required")
    try:
        scripts_path = str(ROOT / "scripts")
        if scripts_path not in sys.path:
            sys.path.insert(0, scripts_path)
        from freeform_pptx import _selected_layouts

        source = template_path or (_template_dir(template_id) / "template.pptx")
        presentation = Presentation(str(source))
        _selected_layouts(presentation, selection)
    except Exception as exc:
        if isinstance(exc, DeckError):
            raise
        raise DeckError(str(exc)) from exc
    return dict(selection)


def _template_registry() -> dict[str, str]:
    """Return built-in names and valid user-created template folders."""
    templates = dict(BUILTIN_TEMPLATES)
    try:
        folders = sorted(TEMPLATE_ROOT.iterdir(), key=lambda item: item.name)
    except OSError:
        return templates
    for folder in folders:
        if (not TEMPLATE_ID_RE.fullmatch(folder.name) or folder.is_symlink()
                or not folder.is_dir() or folder.name in templates):
            continue
        if (folder / "template.pptx").is_file() and (folder / "style.css").is_file():
            templates[folder.name] = folder.name.replace("_", " ").replace("-", " ").title()
    return templates


def _deck_dir(deck_id: str) -> Path:
    if not DECK_ID_RE.fullmatch(deck_id):
        raise DeckError(f"Invalid deck_id: {deck_id}")
    matches: list[Path] = []
    for root in _deck_search_roots():
        if not root.is_dir():
            continue
        try:
            folders = list(root.iterdir())
        except OSError:
            continue
        for folder in folders:
            if folder.is_symlink() or not folder.is_dir() or not (folder.name.startswith("mcp-") or DECK_ID_RE.fullmatch(folder.name)):
                continue
            resolved = folder.resolve()
            if resolved.parent != root.resolve():
                continue
            try:
                metadata = json.loads((folder / "deck.json").read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                continue
            if isinstance(metadata, dict) and metadata.get("deck_id") == deck_id:
                if resolved not in matches:
                    matches.append(resolved)
    if len(matches) > 1:
        raise DeckError(f"Ambiguous deck_id: {deck_id} is present in multiple deck folders")
    if not matches:
        raise DeckError(f"Deck not found: {deck_id}")
    return matches[0]


def _deck_search_roots() -> list[Path]:
    roots = [PROJECTS_ROOT, DECKS_ROOT, LEGACY_DECKS_ROOT, ROOT / "decks"]
    unique: list[Path] = []
    for root in roots:
        resolved = root.resolve()
        if resolved not in unique:
            unique.append(resolved)
    return unique


def _sanitize_deck_name(name: str) -> str:
    sanitized = WINDOWS_INVALID_FILENAME_RE.sub("", name).rstrip(" .")
    if not sanitized:
        return "deck"
    if WINDOWS_RESERVED_NAME_RE.fullmatch(sanitized):
        sanitized = f"_{sanitized}"
    return sanitized


def _new_deck_dir(name: str, deck_id: str) -> Path:
    return DECKS_ROOT / f"mcp-{_sanitize_deck_name(name)}--{deck_id}"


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


@mcp.tool()
def deck_upload_image(deck_id: str, filename: str, image_data_base64: str) -> ImageUploadResult:
    """Upload a PNG, JPG, or JPEG to an existing deck's images directory. Use the returned `src` in QMD, regenerate with deck_update, then verify the image aspect ratio and crop in previews."""
    from PIL import Image, UnidentifiedImageError

    _deck, _metadata, _qmd = _read_deck(deck_id)
    if not isinstance(filename, str) or not filename or filename in {".", ".."}:
        raise DeckError("filename must be a safe .png, .jpg, or .jpeg filename")
    if filename != Path(filename).name or WINDOWS_INVALID_FILENAME_RE.search(filename):
        raise DeckError("filename must not contain path separators or invalid filename characters")
    if WINDOWS_RESERVED_NAME_RE.fullmatch(filename):
        raise DeckError("filename is a reserved device name")
    suffix = Path(filename).suffix.lower()
    if suffix not in {".png", ".jpg", ".jpeg"}:
        raise DeckError("Only PNG, JPG, and JPEG images are supported. Convert SVG to PNG first.")
    if not isinstance(image_data_base64, str):
        raise DeckError("image_data_base64 must be a base64 string")
    try:
        image_bytes = base64.b64decode(image_data_base64, validate=True)
    except (ValueError, base64.binascii.Error) as exc:
        raise DeckError("image_data_base64 is not valid base64") from exc
    try:
        with Image.open(io.BytesIO(image_bytes)) as image:
            expected = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG"}[suffix]
            if image.format != expected:
                raise DeckError(f"Uploaded image data does not match {suffix}")
            image.verify()
    except (OSError, UnidentifiedImageError) as exc:
        raise DeckError("Uploaded image is unreadable or corrupt") from exc

    deck_dir, _metadata, _qmd = _read_deck(deck_id)
    image_dir = _validated_images_dir(deck_dir, create=True)
    destination = image_dir / filename
    if destination.parent.resolve() != image_dir.resolve():
        raise DeckError("filename must stay inside the deck images directory")
    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(prefix=".upload-", suffix=".tmp", dir=image_dir, delete=False) as handle:
            temp_path = Path(handle.name)
            handle.write(image_bytes)
        os.replace(temp_path, destination)
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return {"src": filename}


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


def _template_font_scheme(pptx_path: Path) -> dict[str, str | None]:
    from zipfile import ZipFile
    from xml.etree import ElementTree

    drawing = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    try:
        with ZipFile(pptx_path) as archive:
            theme_name = next(name for name in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", name))
            root = ElementTree.fromstring(archive.read(theme_name))
        scheme = root.find(f".//{drawing}fontScheme")
        major = scheme.find(f"{drawing}majorFont/{drawing}latin") if scheme is not None else None
        minor = scheme.find(f"{drawing}minorFont/{drawing}latin") if scheme is not None else None
        return {"major_latin": major.attrib.get("typeface") if major is not None else None,
                "minor_latin": minor.attrib.get("typeface") if minor is not None else None,
                "source": "ppt/theme fontScheme"}
    except (OSError, StopIteration, ValueError):
        return {"major_latin": None, "minor_latin": None, "source": "theme font scheme unavailable"}


def _template_body_text_style(pptx_path: Path) -> dict[str, Any]:
    from zipfile import ZipFile
    from xml.etree import ElementTree

    drawing = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    presentation = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    defaults = {"font_size_pt": 24, "bullet_char": "•", "bullet_font": "Arial", "left_indent_cm": 0, "hanging_indent_cm": 0}
    with ZipFile(pptx_path) as archive:
        master = next((name for name in archive.namelist() if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", name)), None)
        theme = next((name for name in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", name)), None)
        root = ElementTree.fromstring(archive.read(master)) if master else None
        theme_root = ElementTree.fromstring(archive.read(theme)) if theme else None
    level = root.find(f".//{presentation}txStyles/{presentation}bodyStyle/{drawing}lvl1pPr") if root is not None else None
    if level is not None:
        run = level.find(f"{drawing}defRPr")
        bullet = level.find(f"{drawing}buChar")
        bullet_font = level.find(f"{drawing}buFont")
        defaults.update({
            "font_size_pt": int(run.attrib.get("sz", "2400")) / 100 if run is not None else 24,
            "bullet_char": bullet.attrib.get("char", "•") if bullet is not None else "•",
            "bullet_font": bullet_font.attrib.get("typeface", "Arial") if bullet_font is not None else "Arial",
            "left_indent_cm": round(int(level.attrib.get("marL", "0")) / 360000, 3),
            "hanging_indent_cm": round(int(level.attrib.get("indent", "0")) / 360000, 3),
        })

    # Theme-level objectDefaults are optional. Report text-box behavior only
    # when a template actually provides txDef, keeping older templates valid.
    if theme_root is not None:
        tx_def = theme_root.find(f"{drawing}objectDefaults/{drawing}txDef")
        if tx_def is not None:
            body_pr = tx_def.find(f"{drawing}bodyPr")
            paragraph = tx_def.find(f"{drawing}lstStyle/{drawing}defPPr")
            default_run = paragraph.find(f"{drawing}defRPr") if paragraph is not None else None
            latin = default_run.find(f"{drawing}latin") if default_run is not None else None
            east_asian = default_run.find(f"{drawing}ea") if default_run is not None else None
            shape_props = tx_def.find(f"{drawing}spPr")
            fill = next((item for item in list(shape_props) if item.tag in {f"{drawing}noFill", f"{drawing}solidFill", f"{drawing}gradFill", f"{drawing}blipFill", f"{drawing}pattFill"}), None) if shape_props is not None else None
            fill_value = None
            if fill is not None:
                fill_kind = fill.tag.rsplit("}", 1)[-1]
                if fill_kind == "noFill":
                    fill_value = "none"
                elif fill_kind == "solidFill":
                    color = next(iter(fill), None)
                    if color is not None and color.tag == f"{drawing}schemeClr":
                        fill_value = f"theme:{color.attrib.get('val', '')}"
                    elif color is not None and color.tag == f"{drawing}srgbClr":
                        fill_value = f"#{color.attrib.get('val', '').upper()}"
                    else:
                        fill_value = "solid"
                else:
                    fill_value = {"gradFill": "gradient", "blipFill": "picture", "pattFill": "pattern"}.get(fill_kind, fill_kind)
            margins = None
            if body_pr is not None:
                margin_attrs = {"left": "lIns", "right": "rIns", "top": "tIns", "bottom": "bIns"}
                if any(key in body_pr.attrib for key in margin_attrs.values()):
                    margins = {name: round(int(body_pr.attrib.get(key, "0")) / 360000, 3) for name, key in margin_attrs.items()}
            defaults["text_box"] = {
                "font_name": latin.attrib.get("typeface") if latin is not None else None,
                "font_name_ea": east_asian.attrib.get("typeface") if east_asian is not None else None,
                "auto_fit": (
                    "shape_to_fit_text" if body_pr is not None and body_pr.find(f"{drawing}spAutoFit") is not None else
                    "text_to_fit_shape" if body_pr is not None and body_pr.find(f"{drawing}normAutofit") is not None else
                    "none" if body_pr is not None and body_pr.find(f"{drawing}noAutofit") is not None else None
                ),
                "word_wrap": body_pr.attrib.get("wrap") == "square" if body_pr is not None and "wrap" in body_pr.attrib else None,
                "margins_cm": margins,
                "align": {"l": "left", "ctr": "center", "r": "right", "just": "justify"}.get(paragraph.attrib.get("algn")) if paragraph is not None else None,
                "fill": fill_value,
            }
    return defaults


def shape_and_color_samples(template_id: str) -> dict[str, Any]:
    """Return inline representative shape and color samples for a template."""
    colors = {"waves_blue": "#2563EB", "company_blue": "#0066FF", "garden_green": "#27864A"}
    card = {"shape": "rounded_rectangle"}
    if template_id in colors:
        card.update({"fill_color_hex": "#FFFFFF", "line_color_hex": colors[template_id], "line_width_pt": 4.5})
    arrow = {"shape": "block_arrow"}
    if template_id in colors:
        arrow["fill_color_hex"] = colors[template_id]
    samples = {"card": card, "arrow": arrow}
    if template_id == "company_blue":
        samples["point_rectangle"] = {
            "shape": "rectangle",
            "fill_color_hex": "#E7E6E6",
            "line": "none",
            "role": "point_callout",
            "qmd": {"shape": "rectangle", "fill": "#E7E6E6", "line_color": "none"},
            "usage": "Use this material to display a point or key takeaway; it has a separate role from the card material.",
        }
    return samples


HOW_TO_DESIGN_WITH_THIS_TEMPLATE = [
    "Inspect the returned material values and sample deck when available. Use the Template materials section of the design guide returned by get_creation_guide.",
    "Map selected materials to supported QMD properties: shape, fill, line_color, line_width, arrow_style, color, font_family, font_size, and bold. Corner treatment uses supported shape values; do not invent properties.",
    "Material samples describe the actual values for a role. Style tokens have the resolved values shown in this response; their names do not determine a material's color. Select the supported QMD value that resolves to the chosen material's actual value.",
]


def _template_info(template_id: str) -> dict[str, Any]:
    folder = _template_dir(template_id)
    presentation = Presentation(str(folder / "template.pptx"))
    known_template = template_id in BUILTIN_TEMPLATES
    measured_palette = _template_palette(folder / "template.pptx")
    if template_id == "garden_green":
        palette = _template_palette(folder / "template.pptx")
        outline = {
            "source": "mcp/templates/garden_green/style.css: card border; representative template cards",
            "color_hex": "#27864A",
            "width_pt": 4.5,
        }
    elif template_id == "company_blue":
        palette = _template_palette(folder / "template.pptx")
        outline = {
            "source": "mcp/templates/company_blue/style.css: card border; representative template cards",
            "color_hex": "#0066FF",
            "width_pt": 4.5,
        }
    elif template_id == "waves_blue":
        palette = WAVES_BLUE_PALETTE
        outline = {
            "source": "mcp/templates/waves_blue/style.css: cols3v.card",
            "color_hex": "#2563EB",
            "width_pt": 4.5,
        }
    else:
        palette = measured_palette
        outline = None
    layouts = []
    for index, layout in enumerate(presentation.slide_layouts):
        placeholders = [
            {
                "idx": int(shape.placeholder_format.idx),
                "type": int(shape.placeholder_format.type),
                "name": shape.name,
                "x_cm": round(shape.left / 360000, 2),
                "y_cm": round(shape.top / 360000, 2),
                "width_cm": round(shape.width / 360000, 2),
                "height_cm": round(shape.height / 360000, 2),
            }
            for shape in layout.shapes if getattr(shape, "is_placeholder", False)
        ]
        layouts.append({"index": index, "name": layout.name, "placeholders": placeholders})
    master_shapes = [
        {"name": shape.name, "type": str(shape.shape_type),
         "x_cm": round(shape.left / 360000, 2), "y_cm": round(shape.top / 360000, 2),
         "width_cm": round(shape.width / 360000, 2), "height_cm": round(shape.height / 360000, 2)}
        for shape in presentation.slide_masters[0].shapes
    ]
    master_facts = []
    from xml.etree import ElementTree
    scripts_path = str(ROOT / "scripts")
    if scripts_path not in sys.path:
        sys.path.insert(0, scripts_path)
    from freeform_pptx import _font_scheme, _master_body_text_style, _master_theme_root, _theme_palette
    for master_index, master in enumerate(presentation.slide_masters):
        master_layouts = []
        for layout_index, layout in enumerate(master.slide_layouts):
            placeholders = [
                {
                    "idx": int(shape.placeholder_format.idx),
                    "type": int(shape.placeholder_format.type),
                    "name": shape.name,
                    "x_cm": round(shape.left / 360000, 2),
                    "y_cm": round(shape.top / 360000, 2),
                    "width_cm": round(shape.width / 360000, 2),
                    "height_cm": round(shape.height / 360000, 2),
                }
                for shape in layout.shapes if getattr(shape, "is_placeholder", False)
            ]
            title = next((item for item in placeholders if item["type"] in {1, 3}), None)
            master_layouts.append({
                "index": layout_index,
                "name": layout.name,
                "placeholders": placeholders,
                "placeholder_types": [item["type"] for item in placeholders],
                "title_position_cm": ({key: title[key] for key in ("x_cm", "y_cm", "width_cm", "height_cm")} if title else None),
            })
        shapes = [
            {"name": shape.name, "type": str(shape.shape_type),
             "x_cm": round(shape.left / 360000, 2), "y_cm": round(shape.top / 360000, 2),
             "width_cm": round(shape.width / 360000, 2), "height_cm": round(shape.height / 360000, 2)}
            for shape in master.shapes
        ]
        theme_rel = next((rel for rel in master.part.rels.values()
                          if rel.reltype.endswith("/theme")), None)
        theme_root = _master_theme_root(master)
        body_style = _master_body_text_style(folder / "template.pptx", master)
        p_ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        a_ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        master_xml = ElementTree.fromstring(master.part.blob)
        body_level = master_xml.find(f".//{p_ns}txStyles/{p_ns}bodyStyle/{a_ns}lvl1pPr")
        color_scheme = theme_root.find(f".//{a_ns}clrScheme") if theme_root is not None else None
        font_scheme_node = theme_root.find(f".//{a_ns}fontScheme") if theme_root is not None else None
        font_values = {}
        font_reasons = {}
        for key, node_name in (("major", "majorFont"), ("minor", "minorFont")):
            latin = (font_scheme_node.find(f"{a_ns}{node_name}/{a_ns}latin")
                     if font_scheme_node is not None else None)
            typeface = latin.attrib.get("typeface") if latin is not None else None
            font_values[key] = typeface or None
            if not typeface:
                font_reasons[key] = ("theme fontScheme is unavailable" if font_scheme_node is None
                                     else f"{node_name}/latin typeface is unavailable")
        master_facts.append({
            "index": master_index, "name": master.name, "layouts": master_layouts,
            "shape_count": len(shapes), "shapes": shapes,
            "theme": ({"part": str(theme_rel.target_part.partname),
                       "palette": (_theme_palette(folder / "template.pptx", master)
                                   if color_scheme is not None else None),
                       **({} if color_scheme is not None else
                          {"reason": "theme clrScheme is unavailable"})}
                      if theme_rel is not None and theme_root is not None else
                      {"part": None, "palette": None,
                       "reason": "master has no resolvable theme relationship"}),
            "fonts": ({**font_values, "source_part": str(theme_rel.target_part.partname),
                       **({"reasons": font_reasons} if font_reasons else {})}
                      if theme_root is not None and theme_rel is not None else
                      {"major": None, "minor": None,
                       "reason": "master has no resolvable theme relationship"}),
            "body_text_style": ({**body_style, "source_part": str(master.part.partname),
                                 "measurement": "master txStyles/bodyStyle/lvl1pPr"}
                                if body_level is not None else
                                {"values": None, "source_part": str(master.part.partname),
                                 "reason": "master bodyStyle lvl1pPr is unavailable"}),
        })
    font_scheme = _template_font_scheme(folder / "template.pptx")
    semantic_styles = (
        {"accent": "#2563EB", "surface": "#E2E8F0", "outline": "#2563EB", "text": "#0F2A4D", "muted": "#64748B", "white": "#FFFFFF"}
        if template_id == "waves_blue" else
        {"accent": "#27864A", "surface": "lt2", "outline": "#27864A", "text": "dk1", "muted": "dk2", "white": "lt1"}
        if template_id == "garden_green" else
        {"accent": "#0066FF", "surface": "lt2", "outline": "#0066FF", "text": "dk1", "muted": "dk2", "white": "lt1"}
        if template_id == "company_blue" else None
    )
    sample_deck_path = f"mcp/templates/{template_id}/sample_template.pptx" if template_id in {"waves_blue", "company_blue", "garden_green"} else None
    materials = {
        "design_default": "freeform slide-elements for new decks; see the creation guide",
        "blocks": ["flowv", "flowh", "grid", "cols3h", "cols3v", "compare", "band"],
        "variants": ["cards", "text", "sep"],
        "slots": {"fields": ["name", "x", "y", "w", "h"], "unit": "cm"},
        "sizes": ["fill", "auto"],
        "card_image": "Specify an image filename in the third field of a card item.",
        "image_fill_note": "PNG/JPG/JPEG files referenced by QMD are stored under images/ and embedded on every render, including deck_update. deck_fill_images copies supported images into images/ and updates matching QMD slot or card references.",
        "ordinary_qmd": "Use headings, bullet lists, tables, or other standard QMD only when explicitly requested.",
    }
    if template_id == "waves_blue":
        materials["shape_and_color_samples"] = {
            **shape_and_color_samples(template_id),
            "main_color_hex": "#2563EB",
            "accent_color_hex": "#0E2954",
        }
        materials["sample_deck_path"] = sample_deck_path
    elif template_id == "company_blue":
        materials["shape_and_color_samples"] = {
            **shape_and_color_samples(template_id),
            "card": {**shape_and_color_samples(template_id)["card"], "qmd": {"fill": "white", "line_color": "#0066FF", "line_width": 4.5, "shape": "round_rect"}, "corner_radius": 0.167, "role": "basic_card_form"},
            "supplementary_elements": {
                "priority": "Preserve selected template material roles by default. A palette or style token supplies an available value, not a required treatment. Add or change a color role only for a concrete purpose, following the design guide.",
                "examples_not_requirements": True,
                "divider_bars": {
                    "orientation": ["vertical", "horizontal"],
                    "shape": "rectangle",
                    "color": "No fixed material value; add only if a needed divider role is absent, then match the master, theme, sample deck, and nearest material.",
                    "width_cm": 0.19,
                },
                "contrasting_accent_shape": {
                    "color": "No fixed material value; add only if a needed accent role is absent, then match the master, theme, sample deck, and nearest material.",
                    "shape_example": "Angular and unoutlined beside rounded cards",
                    "usage": "Example only; use for a needed distinction or other justified purpose when the existing treatment is insufficient, not merely for variety.",
                },
                "other_composition_shapes": "Consider only when they clarify the page or suit the content.",
                "composition": "Choose a composition suited to each page's content.",
                "master_branding": "Do not cover or hide template logos or copyright notices with white shapes or other overlays.",
            },
            "divider": {"shape": "rectangle", "color": "No fixed material value; add only if a needed divider role is absent, then match the master, theme, sample deck, and nearest material.", "width_cm": 0.19},
            "main_color_hex": "#0066FF",
            "text_box": {
                "font": "Noto Sans JP", "auto_fit": "shape_to_fit_text", "word_wrap": True,
                "margins_cm": {"left": 0.25, "right": 0.25, "top": 0.13, "bottom": 0.13},
                "align": "left", "fill": "none",
            },
        }
        materials["sample_deck_path"] = sample_deck_path
    elif template_id == "garden_green":
        materials["shape_and_color_samples"] = {
            **shape_and_color_samples(template_id),
            "card": {**shape_and_color_samples(template_id)["card"], "corner_radius": 0.167, "role": "basic_card_form"},
            "supplementary_elements": {
                "priority": "Preserve selected template material roles by default. A palette or style token supplies an available value, not a required treatment. Add or change a color role only for a concrete purpose, following the design guide.",
                "examples_not_requirements": True,
                "divider_bars": {
                    "orientation": ["vertical", "horizontal"],
                    "shape": "rectangle",
                    "color": "No fixed material value; add only if a needed divider role is absent, then match the master, theme, sample deck, and nearest material.",
                    "width_cm": 0.19,
                },
                "contrasting_accent_shape": {
                    "color": "No fixed material value; add only if a needed accent role is absent, then match the master, theme, sample deck, and nearest material.",
                    "shape_example": "Angular and unoutlined beside rounded cards",
                    "usage": "Example only; use for a needed distinction or other justified purpose when the existing treatment is insufficient, not merely for variety.",
                },
                "other_composition_shapes": "Consider only when they clarify the page or suit the content.",
                "composition": "Choose a composition suited to each page's content.",
                "master_branding": "This template contains no logos or copyright notices.",
            },
            "divider": {"shape": "rectangle", "color": "#27864A", "width_cm": 0.19},
            "main_color_hex": "#27864A",
            "text_box": {
                "font": "Noto Sans JP", "auto_fit": "shape_to_fit_text", "word_wrap": True,
                "margins_cm": {"left": 0.25, "right": 0.25, "top": 0.13, "bottom": 0.13},
                "align": "left", "fill": "none",
            },
        }
        materials["sample_deck_path"] = sample_deck_path
    return {
        "design_default": materials["design_default"],
        "how_to_design_with_this_template": HOW_TO_DESIGN_WITH_THIS_TEMPLATE,
        "template_id": template_id,
        "name": _template_registry()[template_id],
        "slide_size_cm": {
            "width": round(presentation.slide_width / 360000, 2),
            "height": round(presentation.slide_height / 360000, 2),
        },
        "palette": palette,
        "standard_card_outline": outline,
        "layouts": layouts if known_template else None,
        "title_layout": next((layout for layout in layouts
                               if any(item["type"] in {1, 3} for item in layout["placeholders"])
                               and any(item["type"] in {2, 7} for item in layout["placeholders"])), None) if known_template else None,
        "master": {"shape_count": len(master_shapes), "shapes": master_shapes} if known_template else None,
        "fonts": font_scheme,
        "text_box_defaults": _template_body_text_style(folder / "template.pptx"),
        "theme_palette": {item["name"]: item["hex"] for item in palette},
        "semantic_styles": semantic_styles,
        "sample_deck_path": sample_deck_path,
        "facts": {
            "slide_size_cm": {"width": round(presentation.slide_width / 360000, 2),
                              "height": round(presentation.slide_height / 360000, 2)},
            "masters": master_facts,
            "theme_palette": {item["name"]: item["hex"] for item in measured_palette},
            "fonts": font_scheme,
        },
        "roles": ({
            "semantic_styles": semantic_styles,
            "standard_card_outline": outline,
            "materials": materials.get("shape_and_color_samples"),
            "reason": None,
        } if known_template else {
            "semantic_styles": None,
            "standard_card_outline": None,
            "materials": None,
            "reason": "No built-in role mapping exists for this template; facts contain measured PowerPoint data only.",
        }),
        "generic_style_defaults": (None if known_template else {
            "source": "Generic renderer defaults; these values are not measured template roles.",
            "values": {"accent": "#4472C4", "surface": "#F2F2F2", "outline": "#4472C4",
                       "text": "#202124", "muted": "#5F6368", "white": "#FFFFFF"},
        }),
        "element_contract": {
            "fence": "```slide-elements\n- id: item-1\n  type: shape | text | image | line | arrow\n  x: 1\n  y: 2\n  w: 5\n  h: 2\n```",
            "unit": "cm", "origin": "top-left", "order": "array order is back to front",
            "line_endpoints": "line/arrow accept x1,y1,x2,y2 or x,y,w,h; signed w/h are endpoint deltas",
            "line_width": "width_pt or line_width must be a positive finite point value",
            "text_newlines": "In double-quoted YAML text, write line breaks as \\n (for example text: \"Heading\\nBody\"). Valid YAML escapes such as \\\\ (backslash), \\\" (quote), and \\t (tab) may also be used; undefined escape sequences are invalid YAML.",
            "style_tokens": ["accent", "surface", "outline", "text", "muted", "white"],
            "image_directory": "images/ (PNG)",
        },
        "materials": materials,
        "density": "Use only the elements needed to communicate the content; retain open space where it helps readability.",
        "notes": [
            "For slot and card images, use either a filename or images/filename src; PNG/JPG/JPEG files are supported.",
            "deck_fill_images persists supported fills into images/ and matching QMD references; fills without a matching reference are reported with a warning.",
            "deck_update regenerates from saved QMD and retains images referenced from images/.",
            "Do not put ordinary Markdown image syntax in the body; it remains unsupported.",
            "Content without a block directive is rendered as ordinary body content.",
        ],
    }


def _write_qmd(path: Path, title: str, subtitle: str, body: str, generation_mode: str = "legacy", template_id: str | None = None) -> None:
    front = "---\n" + f"title: {json.dumps(title, ensure_ascii=False)}\n"
    front += f"subtitle: {json.dumps(subtitle, ensure_ascii=False)}\n"
    if generation_mode == "freeform":
        front += "md-slide-tool-format: freeform-v1\n"
    elif generation_mode == "separated":
        front += "md-slide-tool-format: separated-v1\n"
    elif generation_mode != "legacy":
        raise DeckError(f"Unknown generation_mode: {generation_mode}")
    if template_id:
        front += f"template-id: {template_id}\n"
    front += "reference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n"
    path.write_text(front + body.rstrip() + "\n", encoding="utf-8", newline="\n")


_FRONT_MATTER_RE = re.compile(r"\A\ufeff?---[ \t]*\r?\n(.*?)\r?\n---[ \t]*(?:\r?\n|\Z)", re.DOTALL)
_REPEATED_FRONT_MATTER_RE = re.compile(r"\A(?:[ \t]*\r?\n)*---[ \t]*\r?\n(.*?)\r?\n---[ \t]*(?:\r?\n|\Z)", re.DOTALL)


def _normalize_qmd_input(text: str, title: str | None, subtitle: str | None) -> tuple[str | None, str | None, str]:
    """Accept either a QMD body or complete QMD; retain supported deck metadata.

    Explicit title/subtitle arguments win. Otherwise the submitted front
    matter supplies them; a returned None means "not specified" so callers
    can fall back to existing deck metadata instead of silently dropping a
    title edited inside complete QMD. Repeated front matter (an already
    doubled file) is stripped too. Title and subtitle are the only
    front-matter fields persisted by deck metadata and _write_qmd; the
    rendering format is regenerated canonically from generation_mode.
    """
    import yaml

    stripped = False
    while True:
        # After the first block, tolerate the blank line _write_qmd puts
        # between front matter and body so an already-doubled file (whose
        # second block follows that blank line) is recovered too.
        pattern = _FRONT_MATTER_RE if not stripped else _REPEATED_FRONT_MATTER_RE
        match = pattern.match(text)
        if not match:
            break
        stripped = True
        try:
            values = yaml.safe_load(match.group(1)) or {}
        except Exception as exc:
            raise DeckError(f"Invalid QMD front matter: {exc}") from exc
        if not isinstance(values, dict):
            raise DeckError("QMD front matter must be a mapping")
        if title is None and "title" in values:
            title = str(values["title"] or "")
        elif not title and values.get("title"):
            title = str(values["title"])
        if subtitle is None and "subtitle" in values:
            subtitle = str(values["subtitle"] or "")
        elif not subtitle and values.get("subtitle"):
            subtitle = str(values["subtitle"])
        text = text[match.end():]
    return title, subtitle, text


def _remaining_timeout(default: int) -> float:
    deadline = getattr(_render_context, "deadline", None)
    if deadline is None:
        return float(default)
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        raise TimeoutError(f"render timed out after {RENDER_TIMEOUT_SECONDS} seconds")
    return min(float(default), remaining)


def _wait_for_docker_engine(docker: str) -> None:
    deadline = time.monotonic() + DOCKER_ENGINE_TIMEOUT_SECONDS
    last_error = ""
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            detail = f": {last_error}" if last_error else ""
            raise StageError(
                "container_start",
                f"Docker Engine is not running or did not respond within {DOCKER_ENGINE_TIMEOUT_SECONDS} seconds{detail}",
            )
        try:
            result = _run_capture(
                [docker, "info"],
                timeout=min(15.0, remaining),
            )
            if result.returncode == 0:
                return
            last_error = (result.stderr or result.stdout or "docker info failed").strip()[-500:]
        except subprocess.TimeoutExpired:
            last_error = "docker info timed out"
        except OSError as exc:
            last_error = str(exc)
        time.sleep(min(DOCKER_ENGINE_RETRY_SECONDS, max(0, deadline - time.monotonic())))


def _required_container_mounts() -> list[tuple[Path, str]]:
    mounts = [(ROOT, "/work"), (PROJECTS_ROOT, PROJECTS_CONTAINER_ROOT)]
    if _DECKS_OVERRIDE:
        try:
            DECKS_ROOT.relative_to(PROJECTS_ROOT)
        except ValueError:
            try:
                DECKS_ROOT.relative_to(ROOT)
            except ValueError:
                mounts.append((DECKS_ROOT, DECKS_OVERRIDE_CONTAINER_ROOT))
    return mounts


def _container_mount_args() -> list[str]:
    return [argument for source, target in _required_container_mounts()
            for argument in ("--mount", f"type=bind,source={source},target={target}")]


def _container_qmd_path(qmd: Path) -> str:
    resolved = qmd.resolve()
    try:
        relative = resolved.relative_to(PROJECTS_ROOT)
        return f"{PROJECTS_CONTAINER_ROOT}/{relative.as_posix()}"
    except ValueError:
        pass
    try:
        relative = resolved.relative_to(ROOT)
        return f"/work/{relative.as_posix()}"
    except ValueError:
        pass
    if _DECKS_OVERRIDE:
        try:
            relative = resolved.relative_to(DECKS_ROOT)
            return f"{DECKS_OVERRIDE_CONTAINER_ROOT}/{relative.as_posix()}"
        except ValueError:
            pass
    raise StageError("render", f"Deck QMD is outside mounted repository and deck roots: {resolved}")


def _ensure_container() -> list[str]:
    docker = shutil.which("docker") or r"C:\Program Files\Docker\Docker\resources\bin\docker.exe"
    if not Path(docker).is_file():
        raise StageError("container_start", "Docker CLI is unavailable")
    _wait_for_docker_engine(docker)
    image = "md-slide-tool:local"
    build = [docker, "build", "--tag", image, "--file", os.fspath(ROOT / "Dockerfile"), os.fspath(ROOT)]
    result = _run_capture(build, timeout=_remaining_timeout(RENDER_TIMEOUT_SECONDS))
    if result.returncode:
        raise StageError("container_start", "Could not build the md-slide-tool Docker image", result.returncode, (result.stderr or result.stdout or "")[-4000:])
    return [docker, "run", "--rm"] + _container_mount_args() + ["--workdir", "/work", image]


def _render_in_container(qmd: Path) -> tuple[str, int]:
    executable = _ensure_container()
    container_qmd = _container_qmd_path(qmd)
    mode = _qmd_generation_mode(qmd) if qmd.is_file() else "legacy"
    if mode == "separated":
        container_design = _container_qmd_path(qmd.with_name("deck.design.yaml"))
        container_output = _container_qmd_path(qmd.with_suffix(".pptx"))
        command = executable + ["python3", "/work/scripts/separated_content_design.py", "--qmd", container_qmd,
                                "--design", container_design, "--output", container_output]
    else:
        command = executable + ["python3", "/work/scripts/m3_entry.py", "render", container_qmd]
    try:
        result = _run_capture(command, timeout=_remaining_timeout(RENDER_TIMEOUT_SECONDS))
    except subprocess.TimeoutExpired as exc:
        raise TimeoutError(f"render timed out after {RENDER_TIMEOUT_SECONDS} seconds") from exc
    output = (result.stdout or "") + "\n" + (result.stderr or "")
    if result.returncode:
        raise StageError("separation" if mode == "separated" else "render", f"render exited with status {result.returncode}", result.returncode, (result.stderr or result.stdout or "")[-4000:])
    return output, result.returncode


def _powerpoint_export(deck_dir: Path, pptx_path: Path, *, output_dir: Path | None = None,
                       export_format: str = "png", pages: list[int] | None = None,
                       clear_existing: bool = True) -> list[Path]:
    image_dir = output_dir or (deck_dir / "previews")
    resolved_deck = deck_dir.resolve()
    expected_image_dir = image_dir.resolve()
    try:
        expected_image_dir.relative_to(resolved_deck)
    except ValueError as exc:
        raise DeckError("deck output directory must be a normal subdirectory of the deck") from exc
    is_junction = getattr(os.path, "isjunction", None)
    if (image_dir.is_symlink()
            or (is_junction is not None and is_junction(image_dir))
            or image_dir.resolve() != expected_image_dir):
        raise DeckError("deck previews directory must be a normal subdirectory of the deck")
    image_dir.mkdir(exist_ok=True)
    # Recheck after creation to catch a path replacement before any cleanup.
    if (image_dir.is_symlink()
            or (is_junction is not None and is_junction(image_dir))
            or image_dir.resolve() != expected_image_dir):
        raise DeckError("deck previews directory must be a normal subdirectory of the deck")
    presentation = Presentation(str(pptx_path))
    slide_count = len(presentation.slides)
    selected = pages if pages is not None else list(range(1, slide_count + 1))
    if slide_count == 0 or not selected:
        raise RuntimeError("PowerPoint export requires at least one slide")
    if export_format not in {"png", "pdf"}:
        raise DeckError("format must be 'png' or 'pdf'")
    pid_file = deck_dir / ".powerpoint-pid"
    helper = Path(__file__).with_name("export_powerpoint.py")
    if not _com_lock.acquire(timeout=_remaining_timeout(COM_TIMEOUT_SECONDS)):
        raise TimeoutError(f"PowerPoint export timed out after {COM_TIMEOUT_SECONDS} seconds")
    try:
        # The server owns preview cleanup. The helper only writes into the
        # dedicated directory, so image assets are never part of this lifecycle.
        if clear_existing:
            for image in image_dir.glob("slide-*.png"):
                image.unlink()
            (image_dir / "slides.pdf").unlink(missing_ok=True)
        try:
            process = subprocess.Popen(
                [sys.executable, os.fspath(helper), os.fspath(pptx_path), os.fspath(image_dir),
                 os.fspath(pid_file), export_format, json.dumps(pages)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace",
                env={**os.environ, "PYTHONIOENCODING": "utf-8"},
            )
            _attach_windows_job(process)
            try:
                stdout, stderr = process.communicate(timeout=_remaining_timeout(COM_TIMEOUT_SECONDS))
            except subprocess.TimeoutExpired:
                if pid_file.exists():
                    try:
                        pid = int(pid_file.read_text(encoding="ascii"))
                        subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=5)
                    except (ValueError, OSError, subprocess.TimeoutExpired):
                        pass
                _terminate_process_tree(process)
                raise TimeoutError(f"PowerPoint export timed out after {COM_TIMEOUT_SECONDS} seconds")
            if process.returncode:
                raise StageError("powerpoint_export", "PowerPoint export failed", process.returncode, (stderr or stdout or "")[-4000:])
        finally:
            pid_file.unlink(missing_ok=True)
        if export_format == "pdf":
            result = [image_dir / "slides.pdf"]
            if not result[0].is_file() or result[0].stat().st_size == 0:
                raise RuntimeError("PowerPoint export produced no PDF")
            return result
        images = [image_dir / f"slide-{index:04d}.png" for index in selected]
        if any(not image.is_file() or image.stat().st_size == 0 for image in images):
            raise RuntimeError(f"PowerPoint export produced an incomplete selected page set: {selected}")
        return images
    finally:
        _com_lock.release()


def _render_deck(deck_id: str) -> list[TextContent | ImageContent]:
    deck_dir, metadata, qmd = _read_deck(deck_id)
    pptx_path = qmd.with_suffix(".pptx")
    if not pptx_path.is_file():
        raise DeckError(f"Rendered PowerPoint is missing: {deck_id}")
    images = _powerpoint_export(deck_dir, pptx_path)
    warnings = metadata.get("last_warnings", [])
    stored_warning_details = metadata.get("last_warning_details", [])
    current_qmd_sha256 = _sha256(qmd)
    current_pptx_sha256 = _sha256(pptx_path)
    diagnostics_current = (
        not metadata.get("render_failed")
        and metadata.get("diagnostics_qmd_sha256") == current_qmd_sha256
        and metadata.get("diagnostics_pptx_sha256") == current_pptx_sha256
    )
    presentation = Presentation(str(pptx_path))
    preserved_elements = _preserved_elements(deck_dir)
    notes_by_slide = []
    for index, slide in enumerate(presentation.slides, start=1):
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        except (AttributeError, ValueError):
            notes = ""
        notes_by_slide.append({"slide_number": index, "has_notes": bool(notes)})
    slides_with_notes = sum(item["has_notes"] for item in notes_by_slide)
    diagnostics_error = None
    if metadata.get("render_failed"):
        missing_images = []
    else:
        try:
            missing_images = _missing_images(qmd)
        except Exception as exc:
            diagnostics_error = str(exc) or exc.__class__.__name__
            missing_images = []
    summary = {
        "deck_id": deck_id,
        "qmd_path": str(qmd.resolve()),
        "pptx_path": str(pptx_path.resolve()),
        "slide_count": len(images),
        "presenter_notes": {
            "slides_with_notes": slides_with_notes,
            "slide_count": len(presentation.slides),
            "complete": bool(presentation.slides) and slides_with_notes == len(presentation.slides),
            "slides": notes_by_slide,
        },
        "warnings": warnings,
        # A failed separated update intentionally keeps the previous PPTX
        # available for an incomplete preview. Its saved design may no longer
        # match the saved QMD, so do not present stale diagnostics as current.
        "missing_images": missing_images,
        "images": [p.name for p in images],
        "preserved_elements": preserved_elements,
        "overflow_evaluation": {
            "state": "not_checked" if metadata.get("render_failed") else ("stale" if not diagnostics_current else ("partial" if preserved_elements else "checked")),
            "scope": "render-time freeform/separated text elements only; title elements are evaluated only when their saved region and font are known; preserved manual elements and legacy decks are not evaluated",
            "source_qmd_sha256": metadata.get("diagnostics_qmd_sha256"),
            "source_pptx_sha256": metadata.get("diagnostics_pptx_sha256"),
            "unevaluated_preserved_elements": [
                {"slide_id": item.get("slide_id"), "element_id": item.get("element_id")}
                for item in preserved_elements if isinstance(item, dict)
            ],
        },
    }
    mode = _qmd_generation_mode(qmd)
    if metadata.get("render_failed"):
        check = {"state": "not_checked", "generation_mode": mode, "issues": [{"code": "design_check_unavailable", "slide_number": 1, "slide_id": None, "title": "", "blocking": True}], "next_action": "retry"}
    elif diagnostics_error is not None:
        check = {"state": "not_checked", "generation_mode": mode,
                 "issues": [{"code": "design_diagnostics_unavailable", "slide_number": 1,
                             "slide_id": None, "title": "", "blocking": True,
                             "message": diagnostics_error}], "next_action": "revise_with_deck_update"}
        summary["warnings"].append(f"Design diagnostics unavailable: {diagnostics_error}")
    else:
        check = _design_check(qmd, mode, len(presentation.slides))
    summary["design_check"] = check
    summary["status"] = "success" if check["state"] in {"passed", "accepted_simple"} else "incomplete"
    summary["design_warning"] = _design_warning_for_check(check)
    details_by_message: dict[str, list[dict[str, Any]]] = {}
    for item in stored_warning_details:
        if isinstance(item, dict) and item.get("severity") == "warning":
            details_by_message.setdefault(str(item.get("message", "")), []).append(item)
    summary["warning_state"] = "current" if diagnostics_current else ("failed" if metadata.get("render_failed") else "stale_or_unavailable")
    summary["warning_details"] = []
    projected = _project_warning_details(summary["warnings"], qmd)
    for item in projected:
        source_details = details_by_message.get(item["message"], [])
        detail = source_details.pop(0) if source_details else item
        detail["diagnostic_state"] = summary["warning_state"]
        summary["warning_details"].append(detail)
    blocks: list[TextContent | ImageContent] = [TextContent(type="text", text=json.dumps(summary, ensure_ascii=False))]
    for path in images:
        blocks.append(ImageContent(type="image", data=base64.b64encode(path.read_bytes()).decode("ascii"), mimeType="image/png"))
    return blocks


def _project_warning_details(warnings: list[str], qmd: Path) -> list[dict[str, Any]]:
    """Project legacy M7 warning text to details only when its fields are explicit."""
    details: list[dict[str, Any]] = []
    slide_ids: dict[int, str] = {}
    try:
        text = qmd.read_text(encoding="utf-8")
        if _qmd_generation_mode(qmd) in {"freeform", "separated"}:
            scripts_path = str(ROOT / "scripts")
            if scripts_path not in sys.path:
                sys.path.insert(0, scripts_path)
            from freeform_pptx import _front_matter, _split_slides
            front, body = _front_matter(text)
            fmt = front.get("format", {}) if isinstance(front, dict) else {}
            pptx = fmt.get("pptx", {}) if isinstance(fmt, dict) else {}
            slide_level = pptx.get("slide-level", 2) if isinstance(pptx, dict) else 2
            if isinstance(slide_level, bool) or not isinstance(slide_level, int) or not 1 <= slide_level <= 6:
                slide_level = 2
            for number, slide in enumerate(_split_slides(body, slide_level), start=1):
                if isinstance(slide.get("slide_id"), str):
                    slide_ids[number] = slide["slide_id"]
    except Exception:
        slide_ids = {}
    image_references = []
    try:
        image_references = _missing_images(qmd)
    except Exception:
        image_references = []
    used_image_references: set[int] = set()
    for warning in warnings:
        message = warning.removeprefix("M7-WARNING: ")
        page = None
        slide_id = None
        element_id = None
        code = "legacy_warning"
        match = re.match(r"slide (\d+): element ([^ ]+) has unknown key ('[^']*'|\"[^\"]*\"); ignored$", message)
        if match:
            page = int(match.group(1))
            slide_id = slide_ids.get(page)
            element_id = match.group(2)
            code = "unknown_element_key"
        else:
            match = re.match(r"slide (\d+): element ([^ ]+) extends beyond .* slide bounds$", message)
            if match:
                page = int(match.group(1))
                slide_id = slide_ids.get(page)
                element_id = match.group(2)
                code = "element_out_of_bounds"
        if element_id is None:
            for index, reference in enumerate(image_references):
                if index in used_image_references:
                    continue
                source = str(reference.get("src", ""))
                known_id = reference.get("element_id")
                if (source and source in message) or (known_id and f"image {known_id}" in message):
                    used_image_references.add(index)
                    page = reference.get("slide")
                    slide_id = reference.get("slide_id") or slide_ids.get(page)
                    element_id = known_id
                    code = {"unreadable": "image_unreadable", "unsupported_format": "image_unsupported_format",
                            "unsafe_path": "image_unsafe_path", "not_found": "image_missing"}.get(reference.get("reason"), "image_warning")
                    break
        details.append({"code": code, "message": message, "page": page,
                        "slide_id": slide_id, "element_id": element_id,
                        "severity": "warning"})
    return details


def _design_warning_for_check(check: dict[str, Any]) -> str | None:
    """Derive the legacy design_warning field from the design check state."""
    state = check.get("state")
    if state == "passed":
        return None
    if state == "blocked":
        return "One or more freeform slides did not pass the design check; see design_check issues."
    if state == "accepted_simple":
        return "Legacy layout is a design-light path; consider redesigning with freeform slide-elements."
    return "Design check could not be completed."


def _sha256(path: Path) -> str:
    import hashlib
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _validated_images_dir(deck_dir: Path, *, create: bool = False) -> Path:
    """Validate the shared deck-local images boundary before reading or writing assets."""
    root = Path(deck_dir).resolve()
    image_dir = root / "images"
    is_junction = getattr(os.path, "isjunction", None)
    if image_dir.is_symlink() or (is_junction is not None and is_junction(image_dir)):
        raise DeckError("deck images directory must be a normal subdirectory of the deck")
    if create and not image_dir.exists():
        image_dir.mkdir()
    resolved = image_dir.resolve()
    try:
        resolved.relative_to(root)
    except ValueError as exc:
        raise DeckError("deck images directory escapes the deck") from exc
    return resolved


def _safe_deck_write_path(deck_dir: Path, relative_path: str | Path) -> Path:
    """Resolve a deck-local destination and reject symlinks/junctions that escape it."""
    root = Path(deck_dir).resolve()
    candidate = (root / relative_path).resolve()
    try:
        candidate.relative_to(root)
    except ValueError as exc:
        raise DeckError(f"deck-local write path escapes deck directory: {relative_path}") from exc
    return candidate


def _locked_text_changes(body: str, entries: list[dict[str, Any]], slide_level: int,
                         unlocked: set[str]) -> list[dict[str, str]]:
    scripts_path = str(ROOT / "scripts")
    if scripts_path not in sys.path:
        sys.path.insert(0, scripts_path)
    from freeform_pptx import _extract_elements, _split_slides

    slide_values: dict[str, tuple[str, dict[str, dict[str, Any]]]] = {}
    for slide in _split_slides(body, slide_level):
        slide_id = str(slide.get("slide_id") or "")
        _lines, records = _extract_elements(slide["lines"], 1)
        slide_values[slide_id] = (str(slide.get("title") or ""),
                                  {str(item.get("id")): item for item in records if isinstance(item, dict)})
    ignored: list[dict[str, str]] = []
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        slide_id = str(entry.get("slide_id") or "")
        element_id = str(entry.get("element_id") or "")
        if f"{slide_id}:{element_id}" in unlocked:
            continue
        values = slide_values.get(slide_id)
        if values is None or "text" not in entry:
            continue
        if entry.get("kind") == "title" or element_id == "__title__":
            incoming = values[0]
        else:
            record = values[1].get(element_id)
            if record is None:
                continue
            incoming = record.get("text", "")
        if str(incoming or "") != str(entry.get("text") or ""):
            ignored.append({"slide_id": slide_id, "element_id": element_id, "field": "text"})
    return ignored


def _guard_pptx_before_write(deck_dir: Path, metadata: dict[str, Any], pptx_path: Path) -> list[str]:
    """Reject unimported PPTX edits, or safely back up decks without a recorded hash."""
    if not pptx_path.is_file():
        return []
    current_hash = _sha256(pptx_path)
    saved_hash = metadata.get("pptx_sha256")
    if saved_hash and current_hash != saved_hash:
        raise DeckError("Saved PPTX has unimported manual edits. Call deck_import_freeform_edits before changing it.")
    if not saved_hash:
        backup_rel = Path("preserved") / f"pre-update-{current_hash[:8]}.pptx"
        backup = _safe_deck_write_path(deck_dir, backup_rel)
        backup.parent.mkdir(parents=True, exist_ok=True)
        backup = _safe_deck_write_path(deck_dir, backup_rel)
        if not backup.exists():
            shutil.copy2(pptx_path, backup)
        return [f"No saved PPTX hash existed; prior PPTX backed up to {backup_rel.as_posix()}"]
    return []


def _restore_update_files(snapshot: dict[Path, bytes | None]) -> list[str]:
    """Best-effort restore of a failed update, without stopping at the first file error."""
    errors: list[str] = []
    for path, original in snapshot.items():
        try:
            if original is None:
                with suppress(FileNotFoundError):
                    path.unlink()
                continue
            path.parent.mkdir(parents=True, exist_ok=True)
            temporary = None
            try:
                with tempfile.NamedTemporaryFile(dir=path.parent, prefix=f".{path.name}.", suffix=".restore", delete=False) as handle:
                    temporary = Path(handle.name)
                    handle.write(original)
                    handle.flush()
                    os.fsync(handle.fileno())
                os.replace(temporary, path)
            finally:
                if temporary is not None:
                    with suppress(FileNotFoundError):
                        temporary.unlink()
        except Exception as exc:
            errors.append(f"{path}: {exc}")
    return errors


def _rollback_unlock_update(snapshot: dict[Path, bytes | None], image_dir: Path,
                            original_image_paths: set[Path], image_dir_existed: bool) -> list[str]:
    """Restore files written by an unlock update, including its complete image directory."""
    errors: list[str] = []
    # A first M3 render can create assets and its checkpoint/baseline together.
    # Discover the rendered document id before restoring assets so files created
    # for a new id are removed too; setdefault keeps prior snapshots for old ids.
    for assets_path, original in list(snapshot.items()):
        if not assets_path.name.endswith(".assets.json") or not assets_path.is_file():
            continue
        try:
            assets = json.loads(assets_path.read_text(encoding="utf-8"))
            document_id = assets.get("documentId") if isinstance(assets, dict) else None
            scripts_path = str(ROOT / "scripts")
            if scripts_path not in sys.path:
                sys.path.insert(0, scripts_path)
            from m3_core import valid_document_id

            if valid_document_id(document_id):
                from m3_checkpoint import baseline_path, checkpoint_path

                snapshot.setdefault(checkpoint_path(assets_path.parent, document_id), None)
                snapshot.setdefault(baseline_path(assets_path.parent, document_id), None)
        except (OSError, ValueError, TypeError):
            errors.append(f"could not resolve new M3 management files from {assets_path}")
    try:
        if image_dir.is_dir() and not image_dir.is_symlink():
            for path in image_dir.iterdir():
                if path.is_file() and path not in original_image_paths:
                    try:
                        path.unlink()
                    except Exception as exc:
                        errors.append(f"{path}: {exc}")
            if not image_dir_existed:
                try:
                    image_dir.rmdir()
                except FileNotFoundError:
                    pass
                except Exception as exc:
                    errors.append(f"{image_dir}: {exc}")
    except Exception as exc:
        errors.append(f"{image_dir}: {exc}")
    try:
        errors.extend(_restore_update_files(snapshot))
    except Exception as exc:
        errors.append(f"file restore: {exc}")
    return errors


def _preserved_elements(deck_dir: Path) -> list[dict[str, Any]]:
    manifest_path = Path(deck_dir) / "deck.preserved.yaml"
    if not manifest_path.is_file():
        return []
    try:
        import yaml
        manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8")) or {}
    except (OSError, ValueError):
        return []
    return list(manifest.get("entries", [])) if isinstance(manifest, dict) else []


def _remove_unlocked_markers(body: str, selectors: set[str], slide_level: int = 2) -> str:
    if not selectors:
        return body
    scripts_path = str(ROOT / "scripts")
    if scripts_path not in sys.path:
        sys.path.insert(0, scripts_path)
    from freeform_import import _records, _slide_elements_ranges
    import yaml

    changed = body
    for slide_id, start, end, block in reversed(_slide_elements_ranges(body, slide_level)):
        records = _records(block)
        dirty = False
        for item in records:
            selector = f"{slide_id}:{item.get('id')}"
            if selector in selectors and "locked" in item:
                item.pop("locked", None)
                dirty = True
        if dirty:
            replacement = "\n" + yaml.safe_dump(records, sort_keys=False, allow_unicode=True).rstrip() + "\n"
            changed = changed[:start] + replacement + changed[end:]
    return changed


def _design_check(qmd: Path, mode: str, rendered_count: int) -> dict[str, Any]:
    if mode == "legacy":
        return {"state": "accepted_simple", "generation_mode": "legacy", "issues": [], "next_action": "review"}
    try:
        scripts_path = str(ROOT / "scripts")
        if scripts_path not in sys.path:
            sys.path.insert(0, scripts_path)
        from freeform_pptx import _extract_elements, _extract_notes, _front_matter, _split_slides

        metadata, body = _front_matter(qmd.read_text(encoding="utf-8"))
        fmt = metadata.get("format")
        pptx_format = fmt.get("pptx") if isinstance(fmt, dict) else None
        slide_level = pptx_format.get("slide-level", 2) if isinstance(pptx_format, dict) else 2
        if not isinstance(slide_level, int) or not 1 <= slide_level <= 6:
            slide_level = 2
        slides = _split_slides(body, slide_level)
        if len(slides) != rendered_count:
            raise ValueError("rendered slide count does not match parsed QMD")
        if mode == "separated":
            return {"state": "passed" if len(slides) == rendered_count else "blocked", "generation_mode": "separated",
                    "issues": [] if len(slides) == rendered_count else [{"code": "rendered_slide_count_mismatch", "slide_number": 1, "slide_id": None, "title": "", "blocking": True}],
                    "next_action": "review" if len(slides) == rendered_count else "revise_with_deck_update"}
        issues = []
        for number, slide in enumerate(slides, 1):
            _extract_notes(slide)
            fence_present = any(line.strip().startswith("```slide-elements") for line in slide["lines"])
            _remaining, elements = _extract_elements(slide["lines"], number)
            # Notes, slide-level headings, and slide-elements fences have
            # already been removed; every remaining non-empty line is drawn
            # as body text and would overlap the designed composition.
            has_body = any(line.strip() for line in _remaining)
            effective = []
            for element in elements:
                if not isinstance(element, dict):
                    continue
                kind = element.get("type")
                if kind == "text" and not str(element.get("text", "")).strip():
                    continue
                if kind == "image" and not str(element.get("src", "")).strip():
                    continue
                # Mirror the renderer's normalization: width/height are
                # aliases only when w/h are absent (setdefault semantics).
                width_value = element["w"] if "w" in element else element.get("width")
                height_value = element["h"] if "h" in element else element.get("height")
                if kind in {"line", "arrow"}:
                    if all(k in element for k in ("x1", "y1", "x2", "y2")):
                        if element.get("x1") == element.get("x2") and element.get("y1") == element.get("y2"):
                            continue
                    elif not width_value and not height_value:
                        continue
                if kind in {"shape", "text", "image", "line", "arrow"}:
                    if kind in {"shape", "text", "image"} and (width_value == 0 or height_value == 0):
                        continue
                    effective.append(element)
            if not fence_present:
                code = "missing_slide_elements"
            elif not elements:
                code = "empty_slide_elements"
            elif not effective:
                code = "no_effective_elements"
            else:
                if has_body:
                    code = "body_with_slide_elements"
                else:
                    continue
            issues.append({"code": code, "slide_number": number, "slide_id": slide.get("slide_id"), "title": slide.get("title", ""), "blocking": True})
        return {"state": "blocked" if issues else "passed", "generation_mode": "freeform", "issues": issues, "next_action": "revise_with_deck_update" if issues else "review"}
    except Exception:
        return {"state": "not_checked", "generation_mode": "freeform", "issues": [{"code": "design_check_unavailable", "slide_number": 1, "slide_id": None, "title": "", "blocking": True}], "next_action": "retry"}


def _missing_images(qmd: Path, separated_design: Path | None = None, *, include_valid: bool = False) -> list[dict[str, Any]]:
    """Return structured missing/unsupported references for QMD image mechanisms."""
    import yaml

    if separated_design is None and _qmd_generation_mode(qmd) == "separated":
        separated_design = qmd.with_name("deck.design.yaml")
    text = qmd.read_text(encoding="utf-8")
    slide_level = 2
    if text.startswith("---\n") and "\n---\n" in text[4:]:
        try:
            front = yaml.safe_load(text[4:text.index("\n---\n", 4)]) or {}
            if isinstance(front, dict):
                fmt = front.get("format", {})
                pptx = fmt.get("pptx", {}) if isinstance(fmt, dict) else {}
                level = pptx.get("slide-level") if isinstance(pptx, dict) else None
                if isinstance(level, int) and 1 <= level <= 6:
                    slide_level = level
        except yaml.YAMLError:
            pass
    records: list[tuple[int, str, str, str]] = []
    slide_ids_by_page: dict[int, str] = {}
    try:
        scripts_path = str(ROOT / "scripts")
        if scripts_path not in sys.path:
            sys.path.insert(0, scripts_path)
        from freeform_pptx import _front_matter, _split_slides
        _metadata, source_body = _front_matter(text)
        slide_ids_by_page = {
            number: slide["slide_id"] for number, slide in enumerate(_split_slides(source_body, slide_level), start=1)
            if isinstance(slide.get("slide_id"), str) and slide["slide_id"]
        }
    except Exception:
        slide_ids_by_page = {}
    image_fence = re.compile(r"(?ms)^```slide-elements\s*\r?\n(.*?)^```\s*$")
    if separated_design is None:
        for match in image_fence.finditer(text):
            slide = len(re.findall(rf"(?m)^#{{{slide_level}}}\s+", text[:match.start()])) or 1
            try:
                elements = yaml.safe_load(match.group(1)) or []
            except yaml.YAMLError:
                elements = []
            if isinstance(elements, list):
                for item in elements:
                    if isinstance(item, dict) and item.get("type") == "image" and isinstance(item.get("src"), str):
                        records.append((slide, "element_id", str(item.get("id", "")), item["src"]))
    if separated_design is not None:
        # Use the same slide parser and ID contract as separated generation.
        # Design order is intentionally irrelevant; QMD order determines page numbers.
        scripts_path = str(ROOT / "scripts")
        if scripts_path not in sys.path:
            sys.path.insert(0, scripts_path)
        from freeform_pptx import _front_matter, _split_slides
        from separated_content_design import _design_indexes

        _metadata, body = _front_matter(text)
        qmd_slides = _split_slides(body, slide_level)
        design = yaml.safe_load(separated_design.read_text(encoding="utf-8"))
        if not isinstance(design, dict):
            raise ValueError("design must be a mapping")
        design_slides = _design_indexes(design)
        qmd_ids = [slide.get("slide_id") for slide in qmd_slides]
        if any(not slide_id for slide_id in qmd_ids) or len(set(qmd_ids)) != len(qmd_ids) or set(qmd_ids) != set(design_slides):
            raise ValueError("slide_id mismatch between saved QMD and design")
        for slide_number, slide in enumerate(qmd_slides, start=1):
            elements = design_slides[slide["slide_id"]].get("elements", [])
            if not isinstance(elements, list):
                raise ValueError(f"slide {slide['slide_id']}: elements must be an array")
            for item in elements:
                if isinstance(item, dict) and item.get("type") == "image" and isinstance(item.get("src"), str):
                    records.append((slide_number, "element_id", str(item.get("id", "")), item["src"]))
    lines = text.splitlines()
    slide = 0
    in_fence = False
    block_kind = ""
    for line in lines:
        if re.match(r"^\s*(```+|~~~+)", line):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        if re.match(rf"^#{{{slide_level}}}\s+", line):
            slide += 1
        if re.match(r"^\s*:::\s*\{[^}]*\.slot\b", line):
            attrs = {key: next((value for value in groups if value is not None), "")
                     for key, *groups in re.findall(r"([\w-]+)\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|([^\s}]+))", line)}
            if attrs.get("src"):
                records.append((max(1, slide), "slot", attrs.get("name", ""), attrs["src"]))
        if re.match(r"^\s*:::\s*\{", line):
            variant = re.search(r"\bvariant\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|([^\s}]+))", line)
            variant_value = next((value for value in variant.groups() if value is not None), "cards") if variant else "cards"
            block_kind = "cards" if re.search(r"\.(?:flowh|cols3h)\b", line) and variant_value != "text" else ""
        elif line.strip() == ":::":
            block_kind = ""
        elif block_kind == "cards":
            card_image = re.search(r"\|\s*img:(?P<src>[^|\s]+)", line)
            if card_image:
                records.append((max(1, slide), "slot", Path(card_image.group("src")).name, card_image.group("src")))

    missing = []
    image_root = _validated_images_dir(qmd.parent)
    for slide_no, owner_key, owner, source in records:
        normalized = source.replace("\\", "/")
        relative = Path(normalized)
        if relative.is_absolute():
            reason = "unsafe_path"
        else:
            parts = relative.parts
            if parts and parts[0].lower() == "images":
                relative = Path(*parts[1:])
            candidate = (image_root / relative).resolve()
            try:
                candidate.relative_to(image_root)
            except ValueError:
                reason = "unsafe_path"
            else:
                if candidate.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
                    reason = "unsupported_format"
                elif not candidate.is_file():
                    reason = "not_found"
                else:
                    try:
                        from PIL import Image
                        with Image.open(candidate) as image:
                            image.verify()
                    except Exception:
                        reason = "unreadable"
                    else:
                        if include_valid:
                            missing.append({"slide": slide_no, owner_key: owner, "src": source, "reason": "valid",
                                            "slide_id": slide_ids_by_page.get(slide_no)})
                        continue
        result = {"slide": slide_no, owner_key: owner, "src": source, "reason": reason}
        if include_valid:
            result["slide_id"] = slide_ids_by_page.get(slide_no)
        missing.append(result)
    return missing


def _slot_shapes(presentation) -> dict[str, list[dict[str, Any]]]:
    """Find M7-generated coordinate and card image placeholders by their labels."""
    from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
    from pptx.util import Cm

    slots: dict[str, list[dict[str, Any]]] = {}
    for slide_number, slide in enumerate(presentation.slides, start=1):
        for label in slide.shapes:
            if label.shape_type not in (MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.AUTO_SHAPE) or not getattr(label, "has_text_frame", False):
                continue
            lines = [line.strip() for line in label.text.splitlines()]
            if not lines or not lines[0]:
                continue
            coordinate_match = SLOT_LABEL_RE.match(lines[0])
            coordinate = coordinate_match is not None
            slot_name = coordinate_match.group(1).strip() if coordinate else lines[0]
            if not slot_name:
                continue
            center_x = label.left + label.width // 2
            center_y = label.top + label.height // 2
            backgrounds = []
            for shape in slide.shapes:
                if shape is label or shape.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
                    continue
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    continue
                try:
                    if shape.auto_shape_type != MSO_SHAPE.ROUNDED_RECTANGLE:
                        continue
                except (AttributeError, ValueError):
                    continue
                if not coordinate and not (shape.left <= center_x <= shape.left + shape.width and shape.top <= center_y <= shape.top + shape.height):
                    continue
                if coordinate:
                    # Coordinate-slot labels are inset from their own 2.25pt
                    # placeholder by fixed margins. A different card can also
                    # contain the label center, so center containment alone can
                    # select and delete that card when the slot overlaps it.
                    expected_left = label.left - Cm(0.15)
                    expected_top = label.top - Cm(0.12)
                    if abs(shape.left - expected_left) > 100 or abs(shape.top - expected_top) > 100:
                        continue
                    # _draw_slot clamps the label dimensions to 0.1cm for
                    # narrow or short slots, so only compare an axis when its
                    # inverse inset can recover the original slot dimension.
                    if label.width > Cm(0.1) + 100 and abs(shape.width - (label.width + Cm(0.30))) > 100:
                        continue
                    if label.height > Cm(0.1) + 100 and abs(shape.height - (label.height + Cm(0.24))) > 100:
                        continue
                else:
                    # Card image placeholders are the smaller, 1.5pt rounded boxes
                    # drawn by _draw_card_image_slot. Main cards use a 2.25pt line.
                    line_width = getattr(getattr(shape, "line", None), "width", None)
                    if line_width is None or abs(line_width - 19050) > 100:
                        continue
                backgrounds.append(shape)
            if coordinate:
                # Do not let slide shape traversal order break a tie between
                # equally matching coordinate placeholders.
                background = backgrounds[0] if len(backgrounds) == 1 else None
            else:
                background = min(backgrounds, key=lambda shape: shape.width * shape.height) if backgrounds else None
            if not coordinate and background is None:
                continue
            slots.setdefault(slot_name, []).append({
                "name": slot_name,
                "description": "\n".join(line for line in lines[1:] if line),
                "slide_number": slide_number,
                "label_shape": label,
                "background_shape": background,
            })
    return slots


def _delete_shape(shape) -> None:
    if shape is not None:
        shape._element.getparent().remove(shape._element)


def _add_cropped_picture(slide, image_path: Path, placeholder) -> None:
    from PIL import Image

    left, top, width, height = placeholder.left, placeholder.top, placeholder.width, placeholder.height
    if width <= 0 or height <= 0:
        raise DeckError("Image slot has invalid dimensions")
    with Image.open(image_path) as image:
        source_width, source_height = image.size
    if source_width <= 0 or source_height <= 0:
        raise DeckError(f"Image has invalid dimensions: {image_path}")
    picture = slide.shapes.add_picture(os.fspath(image_path), left, top, width=width, height=height)
    source_aspect = source_width / source_height
    target_aspect = width / height
    if source_aspect > target_aspect:
        cropped = 1 - (target_aspect / source_aspect)
        picture.crop_left = cropped / 2
        picture.crop_right = cropped / 2
    elif source_aspect < target_aspect:
        cropped = 1 - (source_aspect / target_aspect)
        picture.crop_top = cropped / 2
        picture.crop_bottom = cropped / 2


def _image_fill_report(deck_id: str) -> dict[str, Any]:
    return {
        "deck_id": deck_id,
        "status": "no_op",
        "partial_success": False,
        "filled": [],
        "not_found": [],
        "ambiguous_slots": [],
        "missing_files": [],
        "errors": [],
        "warnings": [],
        "images": [],
    }


def _persist_fill_reference(qmd: Path, deck_dir: Path, slot_name: str, source: Path) -> tuple[Path | None, str | None]:
    """Copy a filled image into the deck and bind it to a QMD slot/card reference."""
    suffix = source.suffix.lower()
    if suffix not in {".png", ".jpg", ".jpeg"}:
        return None, "Only PNG, JPG, and JPEG are supported; convert SVG to PNG first"
    image_dir = deck_dir / "images"
    image_dir.mkdir(exist_ok=True)
    if image_dir.is_symlink() or image_dir.resolve().parent != deck_dir.resolve():
        return None, "deck images directory is not a safe deck subdirectory"
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(slot_name).name).strip("._") or "filled-image"
    if Path(safe_name).suffix.lower() != suffix:
        safe_name = Path(safe_name).stem + suffix
    safe_name = f"{Path(safe_name).stem}-{uuid.uuid4().hex[:8]}{suffix}"
    destination = image_dir / safe_name
    try:
        from PIL import Image
        with Image.open(source) as image:
            image.verify()
            expected = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG"}[suffix]
            if image.format != expected:
                return None, f"Image content does not match {suffix}"
        shutil.copy2(source, destination)
        text = qmd.read_text(encoding="utf-8")
        blocks = re.compile(r"(?ms)(^\s*:::\s*\{[^\n]*\.slot[^\n]*\}[^\n]*\n.*?^\s*:::\s*$)")
        updated = False
        for match in blocks.finditer(text):
            block = match.group(1)
            name_match = re.search(r"\bname\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|([^\s}]+))", block.splitlines()[0])
            name = next((value for value in name_match.groups() if value is not None), "") if name_match else ""
            if name != slot_name:
                continue
            src_match = re.search(r"\bsrc\s*=\s*(?:\"[^\"]*\"|'[^']*'|[^\s}]+)", block.splitlines()[0])
            if src_match:
                replacement = f'src="images/{safe_name}"'
                new_first = block.splitlines()[0][:src_match.start()] + replacement + block.splitlines()[0][src_match.end():]
            else:
                lines = block.splitlines()
                lines[0] = lines[0].rstrip(" }\t") + f' src="images/{safe_name}"' + ("}" if "{" in lines[0] else "")
                new_first = lines[0]
            replacement_block = "\n".join([new_first, *block.splitlines()[1:]])
            text = text[:match.start(1)] + replacement_block + text[match.end(1):]
            updated = True
            break
        if not updated:
            # Card image placeholders already carry their source filename in img:: QMD syntax.
            card_source = Path(slot_name).name
            image_ref = re.compile(r"(?<![\w.-])img:" + re.escape(card_source) + r"(?![\w.-])")
            if image_ref.search(text):
                text = image_ref.sub("img:" + safe_name, text)
                destination = image_dir / safe_name
                shutil.copy2(source, destination)
                updated = True
        if not updated:
            return destination, "No matching QMD .slot name or card img: reference; this fill remains PPTX-only and may be removed by deck_update"
        qmd.write_text(text, encoding="utf-8")
        return destination, None
    except Exception as exc:
        return None, f"Could not persist image/QMD reference: {exc}"


@mcp.tool()
def deck_slots(deck_id: str) -> dict[str, Any]:
    """List unfilled image slots in the current deck PPTX, including slot name, description, and slide number."""
    deck_dir, _metadata, qmd = _read_deck(deck_id)
    pptx_path = qmd.with_suffix(".pptx")
    if not pptx_path.is_file():
        raise DeckError(f"Rendered PowerPoint is missing: {deck_id}")
    presentation = Presentation(str(pptx_path))
    slots = _slot_shapes(presentation)
    return {
        "deck_id": deck_id,
        "slots": [
            {"name": slot["name"], "description": slot["description"], "slide_number": slot["slide_number"]}
            for name in sorted(slots)
            for slot in slots[name]
        ],
    }


@mcp.tool()
def deck_assets(deck_id: str) -> dict[str, Any]:
    """List saved-source image references, unreferenced registered images, and empty PPTX slots. This is read-only; priority is required for references and unknown for unreferenced candidates."""
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        raise DeckError(f"deck lock timed out after {RENDER_TIMEOUT_SECONDS} seconds")
    try:
        deck_dir, metadata, qmd = _read_deck(deck_id)
        image_dir = deck_dir / "images"
        _validated_images_dir(deck_dir)
        references = _missing_images(qmd, include_valid=True)
        grouped: dict[str, dict[str, Any]] = {}
        for ref in references:
            source = str(ref.get("src", "" )).replace("\\", "/")
            relative = Path(source)
            unsafe = relative.is_absolute() or any(part == ".." for part in relative.parts)
            if relative.parts and relative.parts[0].lower() == "images":
                relative = Path(*relative.parts[1:])
            normalized = relative.as_posix()
            key = normalized if not unsafe else f"invalid:{source}"
            reason = ref.get("reason")
            asset_status = "registered" if reason == "valid" else "missing" if reason == "not_found" else "invalid"
            entry = grouped.setdefault(key, {
                "key": key, "references": [], "reference_state": "referenced",
                "asset_status": asset_status, "invalid_reason": reason if asset_status == "invalid" else None,
                "priority": "required", "source": "saved_qmd",
            })
            owner = "slot" if "slot" in ref else "element_id"
            page = ref.get("slide")
            is_legacy = _qmd_generation_mode(qmd) == "legacy"
            entry["references"].append({
                "page": None if is_legacy else page, "slide_id": ref.get("slide_id"),
                "qmd_reference_position": {"slide_ordinal": page} if is_legacy else None,
                "element_id": ref.get("element_id") if owner == "element_id" else None,
                "slot": ref.get("slot") if owner == "slot" else None,
            })
            if asset_status != "registered":
                entry["asset_status"] = asset_status
                entry["invalid_reason"] = reason if asset_status == "invalid" else None

        if image_dir.is_dir():
            resolved_root = _validated_images_dir(deck_dir)
            is_junction = getattr(os.path, "isjunction", None)
            for candidate in sorted(image_dir.rglob("*")):
                if is_junction is not None and is_junction(candidate):
                    continue
                if candidate.is_symlink():
                    resolved = candidate.resolve()
                elif candidate.is_file():
                    resolved = candidate.resolve()
                else:
                    continue
                rel = candidate.relative_to(image_dir).as_posix()
                try:
                    resolved.relative_to(resolved_root)
                except ValueError:
                    status, invalid_reason = "invalid", "unsafe_path"
                else:
                    status, invalid_reason = "registered", None
                    if candidate.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
                        status, invalid_reason = "invalid", "unsupported_format"
                    else:
                        try:
                            from PIL import Image
                            with Image.open(candidate) as image:
                                image.verify()
                        except Exception:
                            status, invalid_reason = "invalid", "unreadable"
                if rel not in grouped:
                    grouped[rel] = {
                        "key": rel, "references": [], "reference_state": "unreferenced",
                        "asset_status": status, "invalid_reason": invalid_reason,
                        "priority": "unknown", "source": "images_directory",
                    }

        pptx_path = qmd.with_suffix(".pptx")
        slots: list[dict[str, Any]] = []
        if pptx_path.is_file():
            slots_by_name = _slot_shapes(Presentation(str(pptx_path)))
            for name in sorted(slots_by_name):
                for slot in slots_by_name[name]:
                    slots.append({
                        "key": f"slot:{name}@page:{slot['slide_number']}",
                        "references": [{"page": slot["slide_number"], "slide_id": None,
                                        "element_id": None, "slot": name}],
                        "reference_state": "referenced", "asset_status": "missing",
                        "priority": "unknown", "source": "saved_pptx_slot",
                    })
        return {
            "deck_id": deck_id, "assets": list(grouped.values()) + slots,
            "diagnostics": {"state": "not_checked" if metadata.get("render_failed") else "checked",
                            "render_failed": bool(metadata.get("render_failed"))},
        }
    finally:
        _render_lock.release()


@mcp.tool()
def deck_fill_images(deck_id: str, images: list[dict[str, str]]) -> list[TextContent | ImageContent]:
    """Fill named image placeholders and persist supported images in deck images/ with matching QMD slot or card references. Unmatched references are reported as warnings."""
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        result = _image_fill_report(deck_id)
        result["status"] = "error"
        result["errors"].append(f"image fill lock timed out after {RENDER_TIMEOUT_SECONDS} seconds")
        return [TextContent(type="text", text=json.dumps(result, ensure_ascii=False))]
    try:
        return _deck_fill_images_locked(deck_id, images)
    finally:
        _render_lock.release()


def _deck_fill_images_locked(deck_id: str, images: list[dict[str, str]]) -> list[TextContent | ImageContent]:
    deck_dir, metadata, qmd = _read_deck(deck_id)
    pptx_path = qmd.with_suffix(".pptx")
    report = _image_fill_report(deck_id)
    if not pptx_path.is_file():
        report["status"] = "error"
        report["errors"].append(f"Rendered PowerPoint is missing: {deck_id}")
        return [TextContent(type="text", text=json.dumps(report, ensure_ascii=False))]
    try:
        report["warnings"].extend(_guard_pptx_before_write(deck_dir, metadata, pptx_path))
    except DeckError as exc:
        report["status"] = "error"
        report["errors"].append(f"{exc} First call deck_import_freeform_edits to import the edits.")
        return [TextContent(type="text", text=json.dumps(report, ensure_ascii=False))]

    try:
        presentation = Presentation(str(pptx_path))
        slots = _slot_shapes(presentation)
    except Exception as exc:
        report["status"] = "error"
        report["errors"].append(f"Could not inspect PowerPoint: {exc}")
        return [TextContent(type="text", text=json.dumps(report, ensure_ascii=False))]

    requests: dict[str, list[dict[str, str]]] = {}
    for item in images:
        if not isinstance(item, dict) or not isinstance(item.get("slot"), str) or not isinstance(item.get("path"), str):
            report["errors"].append("Each image requires a slot name and an absolute local path")
            continue
        requests.setdefault(item["slot"], []).append(item)

    valid: list[tuple[str, Path, dict[str, Any]]] = []
    original_qmd = qmd.read_bytes()
    image_dir = deck_dir / "images"
    existing_images = set(image_dir.iterdir()) if image_dir.is_dir() else set()
    for slot_name, items in requests.items():
        candidates = slots.get(slot_name, [])
        if len(items) > 1:
            report["errors"].append({"slot": slot_name, "error": "slot was requested more than once"})
            continue
        if not candidates:
            report["not_found"].append(slot_name)
            continue
        if len(candidates) > 1:
            report["ambiguous_slots"].append({"slot": slot_name, "slide_numbers": [slot["slide_number"] for slot in candidates]})
            continue
        candidate = candidates[0]
        if candidate["background_shape"] is None:
            report["errors"].append({"slot": slot_name, "error": "placeholder shape was not found"})
            continue
        try:
            image_path = Path(items[0]["path"])
            if not image_path.is_absolute():
                report["errors"].append({"slot": slot_name, "path": items[0]["path"], "error": "image path must be absolute"})
                continue
            image_path = image_path.resolve()
            if not image_path.is_file():
                report["missing_files"].append({"slot": slot_name, "path": str(image_path)})
                continue
        except (OSError, ValueError) as exc:
            report["missing_files"].append({"slot": slot_name, "path": items[0]["path"], "error": str(exc)})
            continue
        try:
            from PIL import Image
            with Image.open(image_path) as image:
                image.verify()
        except Exception as exc:
            report["errors"].append({"slot": slot_name, "path": str(image_path), "error": f"invalid image: {exc}"})
            continue
        persisted_path, persist_error = _persist_fill_reference(qmd, deck_dir, slot_name, image_path)
        if persisted_path is None:
            report["warnings"].append({"slot": slot_name, "path": str(image_path), "warning": persist_error})
            continue
        if persist_error:
            report["warnings"].append({"slot": slot_name, "path": str(image_path), "warning": persist_error})
        valid.append((slot_name, persisted_path, candidate))

    if valid:
        temp_pptx = None
        temp_metadata = None
        backup_pptx = None
        committed = False
        metadata_path = deck_dir / "deck.json"
        try:
            for slot_name, image_path, candidate in valid:
                slide = presentation.slides[candidate["slide_number"] - 1]
                target = candidate["background_shape"]
                _add_cropped_picture(slide, image_path, target)
                _delete_shape(candidate["label_shape"])
                _delete_shape(target)
                report["filled"].append({"slot": slot_name, "path": str(image_path), "slide_number": candidate["slide_number"]})

            with tempfile.NamedTemporaryFile(prefix=".mcp-filled-", suffix=".pptx", dir=deck_dir, delete=False) as handle:
                temp_pptx = Path(handle.name)
            presentation.save(str(temp_pptx))
            metadata["pptx_sha256"] = _sha256(temp_pptx)
            fill_record = metadata.setdefault("image_fills", {})
            filled_at = _now()
            for slot_name, image_path, _candidate in valid:
                fill_record[slot_name] = {"path": str(image_path), "filled_at": filled_at}
            metadata["updated_at"] = filled_at
            with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", newline="\n", prefix=".mcp-metadata-", suffix=".json", dir=deck_dir, delete=False) as handle:
                temp_metadata = Path(handle.name)
                handle.write(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n")
            with tempfile.NamedTemporaryFile(prefix=".mcp-original-", suffix=".pptx", dir=deck_dir, delete=False) as handle:
                backup_pptx = Path(handle.name)
            shutil.copy2(pptx_path, backup_pptx)
            os.replace(temp_pptx, pptx_path)
            temp_pptx = None
            try:
                os.replace(temp_metadata, metadata_path)
                temp_metadata = None
            except OSError:
                os.replace(backup_pptx, pptx_path)
                backup_pptx = None
                raise
            committed = True
        except Exception as exc:
            report["errors"].append(f"Could not complete image fill: {exc}")
            report["filled"] = []
            qmd.write_bytes(original_qmd)
            if image_dir.is_dir():
                for path in image_dir.iterdir():
                    if path not in existing_images and path.is_file():
                        path.unlink(missing_ok=True)
            if not committed and backup_pptx is not None and backup_pptx.exists():
                with suppress(OSError):
                    if pptx_path.exists():
                        os.replace(backup_pptx, pptx_path)
                    else:
                        shutil.copy2(backup_pptx, pptx_path)
        finally:
            for temporary in (temp_pptx, temp_metadata, backup_pptx):
                if temporary is not None:
                    temporary.unlink(missing_ok=True)
        if committed:
            try:
                report["images"] = [path.name for path in _powerpoint_export(deck_dir, pptx_path)]
            except Exception as exc:
                report["errors"].append(f"Could not export updated slide images: {exc}")

    blocks: list[TextContent | ImageContent] = [TextContent(type="text", text=json.dumps(report, ensure_ascii=False))]
    for image_name in report["images"]:
        image_path = deck_dir / "previews" / image_name
        if image_path.is_file():
            blocks.append(ImageContent(type="image", data=base64.b64encode(image_path.read_bytes()).decode("ascii"), mimeType="image/png"))
    failed = bool(report["not_found"] or report["ambiguous_slots"] or report["missing_files"] or report["errors"] or report["warnings"])
    report["partial_success"] = bool(report["filled"] and failed)
    report["status"] = "partial_success" if report["partial_success"] else "success" if report["filled"] else "error" if failed else "no_op"
    blocks[0] = TextContent(type="text", text=json.dumps(report, ensure_ascii=False))
    return blocks


def _mark_render_failed(deck_dir: Path, metadata: dict[str, Any]) -> None:
    metadata["render_failed"] = True
    metadata["diagnostics_qmd_sha256"] = None
    metadata["diagnostics_pptx_sha256"] = None
    try:
        (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except OSError:
        pass


def _failed_render_response(details: dict[str, Any], generation_mode: str) -> list[TextContent]:
    details.update({
        "warnings": [],
        "warning_details": [],
        "design_warning": "Design check could not be completed.",
        "design_check": {
            "state": "not_checked",
            "generation_mode": generation_mode,
            "issues": [{"code": "design_check_unavailable", "slide_number": 1, "slide_id": None, "title": "", "blocking": True}],
            "next_action": "retry",
        },
    })
    return [TextContent(type="text", text=json.dumps(details, ensure_ascii=False))]


def _separation_incomplete_response(deck_id: str, qmd: Path, error: str) -> list[TextContent]:
    warning = f"Separated content/design contract failed: {error}"
    details = {
        "deck_id": deck_id, "status": "incomplete", "qmd_path": str(qmd.resolve()),
        "pptx_path": str(qmd.with_suffix(".pptx").resolve()), "warnings": [warning],
        "warning_details": [{"code": "legacy_warning", "message": warning, "page": None,
                             "slide_id": None, "element_id": None, "severity": "warning"}],
        "design_warning": warning,
        "design_check": {"state": "blocked", "generation_mode": "separated",
                         "issues": [{"code": "separated_contract_violation", "slide_number": 1,
                                     "slide_id": None, "title": "", "blocking": True, "message": error}],
                         "next_action": "revise_with_deck_update"},
    }
    return [TextContent(type="text", text=json.dumps(details, ensure_ascii=False))]


def _run_render(deck_id: str) -> list[TextContent | ImageContent]:
    deck_dir, metadata, qmd = _read_deck(deck_id)
    def failed_response(details: dict[str, Any]) -> list[TextContent]:
        return _failed_render_response(details, _qmd_generation_mode(qmd))

    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        # The updated QMD is not paired with a successful PPTX generation. Persist
        # the failure state even though the global render lock was unavailable.
        _mark_render_failed(deck_dir, metadata)
        return failed_response({"deck_id": deck_id, "status": "failed", "timed_out": True, "error": f"render lock timed out after {RENDER_TIMEOUT_SECONDS} seconds"})
    _render_context.deadline = time.monotonic() + RENDER_TIMEOUT_SECONDS
    try:
        try:
            output, _ = _render_in_container(qmd)
            metadata.pop("render_failed", None)
            if _qmd_generation_mode(qmd) == "separated":
                try:
                    separated_result = json.loads(output.strip().splitlines()[-1])
                except (ValueError, IndexError):
                    separated_result = {}
                metadata["last_warnings"] = [f"M7-WARNING: {warning}" for warning in separated_result.get("warnings", [])]
                metadata["last_warning_details"] = separated_result.get("warning_details", [])
            else:
                metadata["last_warnings"] = WARNING_RE.findall(output)
                metadata["last_warning_details"] = []
                for raw_detail in WARNING_DETAIL_RE.findall(output):
                    try:
                        candidate = json.loads(raw_detail)
                    except ValueError:
                        continue
                    if isinstance(candidate, dict):
                        metadata["last_warning_details"].append(candidate)
            pptx_path = qmd.with_suffix(".pptx")
            if pptx_path.is_file():
                metadata["pptx_sha256"] = _sha256(pptx_path)
                metadata["rendered_qmd_sha256"] = _sha256(qmd)
                metadata["diagnostics_qmd_sha256"] = metadata["rendered_qmd_sha256"]
                metadata["diagnostics_pptx_sha256"] = metadata["pptx_sha256"]
            metadata.pop("render_failed", None)
            metadata["updated_at"] = _now()
            (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            return _render_deck(deck_id)
        except TimeoutError as exc:
            metadata["last_warnings"] = []
            metadata["last_warning_details"] = []
            _mark_render_failed(deck_dir, metadata)
            return failed_response({"deck_id": deck_id, "status": "failed", "timed_out": True, "error": str(exc)})
        except StageError as exc:
            if exc.stage == "separation":
                error = exc.stderr_tail or str(exc)
                try:
                    payload = json.loads(error)
                    error = str(payload.get("error", error))
                except (ValueError, AttributeError):
                    pass
                metadata["last_warnings"] = [f"Separated content/design contract failed: {error}"]
                _mark_render_failed(deck_dir, metadata)
                return _separation_incomplete_response(deck_id, qmd, error)
            metadata["last_warnings"] = []
            metadata["last_warning_details"] = []
            _mark_render_failed(deck_dir, metadata)
            return failed_response({"deck_id": deck_id, "status": "failed", "stage": exc.stage, "exit_code": exc.exit_code, "error": str(exc), "stderr_tail": exc.stderr_tail})
        except Exception as exc:
            metadata["last_warnings"] = []
            metadata["last_warning_details"] = []
            _mark_render_failed(deck_dir, metadata)
            return failed_response({"deck_id": deck_id, "status": "failed", "stage": "powerpoint_export", "exit_code": None, "error": str(exc), "stderr_tail": ""})
    finally:
        del _render_context.deadline
        _render_lock.release()


@mcp.tool()
def templates_list() -> dict[str, Any]:
    """List available template IDs and names."""
    registered_templates = _template_registry()
    for template_id in registered_templates:
        _template_dir(template_id)
    return {
        "templates": [
            {"id": template_id, "name": name}
            for template_id, name in registered_templates.items()
        ]
    }


@mcp.tool()
def template_info(template_id: str) -> dict[str, Any]:
    """Return measured facts (slide size, masters, layouts, placeholders, theme and fonts) and template role materials. For unknown templates, facts remain measured while role materials are null with a reason. Layout indexes are scoped to each master and can be passed to deck_render/deck_update as template_selection."""
    return _template_info(template_id)


@mcp.tool()
def get_creation_guide(include_examples: bool = False) -> dict[str, str]:
    """First step for slide creation or revision. Return the canonical design guide and workflow. Set include_examples=True only when optional composition/QMD examples are needed."""
    guide_path = ROOT / "docs" / "SLIDE_DESIGN_GUIDE.md"
    result = {
        "path": "docs/SLIDE_DESIGN_GUIDE.md",
        "content": guide_path.read_text(encoding="utf-8"),
        "workflow_path": "docs/AI_DECK_WORKFLOW.md",
        "workflow": (ROOT / "docs" / "AI_DECK_WORKFLOW.md").read_text(encoding="utf-8"),
    }
    if include_examples:
        result["examples_path"] = "docs/SLIDE_COMPOSITION_EXAMPLES.md"
        result["examples"] = (ROOT / result["examples_path"]).read_text(encoding="utf-8")
    return result


def _decode_image_payloads(images: list[dict[str, str]] | None) -> list[tuple[str, bytes]]:
    """Validate every image before any deck state is changed."""
    if images is None:
        return []
    if not isinstance(images, list):
        raise DeckError("images must be a list of {filename, content_base64} objects")
    from PIL import Image, UnidentifiedImageError

    seen: set[str] = set()
    decoded: list[tuple[str, bytes]] = []
    for item in images:
        if not isinstance(item, dict):
            raise DeckError("each image requires filename and content_base64")
        filename = item.get("filename")
        payload = item.get("content_base64")
        if not isinstance(filename, str) or not filename or filename != Path(filename).name or WINDOWS_INVALID_FILENAME_RE.search(filename):
            raise DeckError("image filename must be a safe filename without path separators")
        if WINDOWS_RESERVED_NAME_RE.fullmatch(filename):
            raise DeckError("image filename is a reserved device name")
        suffix = Path(filename).suffix.lower()
        if suffix not in {".png", ".jpg", ".jpeg"}:
            raise DeckError("Only PNG, JPG, and JPEG images are supported. Convert SVG to PNG first.")
        if filename.casefold() in seen:
            raise DeckError(f"duplicate image filename: {filename}")
        seen.add(filename.casefold())
        if not isinstance(payload, str):
            raise DeckError(f"content_base64 must be a base64 string for {filename}")
        try:
            data = base64.b64decode(payload, validate=True)
            with Image.open(io.BytesIO(data)) as image:
                expected = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG"}[suffix]
                if image.format != expected:
                    raise DeckError(f"Image data does not match {filename}; convert SVG to PNG first if needed")
                image.verify()
        except (ValueError, base64.binascii.Error, OSError, UnidentifiedImageError) as exc:
            raise DeckError(f"Invalid or corrupt image payload for {filename}") from exc
        decoded.append((filename, data))
    return decoded


def _store_image_payloads(deck_dir: Path, images: list[tuple[str, bytes]]) -> None:
    """Persist previously validated image bytes inside the deck."""
    if not images:
        return
    image_dir = deck_dir / "images"
    image_dir.mkdir(exist_ok=True)
    if image_dir.is_symlink() or image_dir.resolve().parent != deck_dir.resolve():
        raise DeckError("deck images directory must be a normal subdirectory of the deck")
    for filename, data in images:
        destination = image_dir / filename
        with tempfile.NamedTemporaryFile(prefix=".payload-", suffix=".tmp", dir=image_dir, delete=False) as handle:
            temporary = Path(handle.name)
            handle.write(data)
        try:
            os.replace(temporary, destination)
        finally:
            temporary.unlink(missing_ok=True)


@mcp.tool()
def deck_render(template_id: str, name: str, title: str, subtitle: str, qmd_body: str, generation_mode: str = "freeform", images: list[ImagePayload] | None = None, design_yaml: str | None = None, template_selection: dict[str, Any] | None = None) -> list[TextContent | ImageContent]:
    """Create a deck from complete QMD. Follow get_creation_guide first. Complete the content and wording review in the guide before submitting QMD. Default generation_mode='freeform'; explicit legacy and separated modes are supported. template_selection chooses master_index and layout_index, with optional cover_layout_index and validation-only master_name/layout_name, in every generation mode. Optional images contain {filename, content_base64}. Return deck_id, missing_images, preserved_elements, qmd_path and pptx_path in the first JSON text block and previews. In later freeform revisions, locked preserved_elements follow their saved manual PowerPoint design; do not change or remove them unless explicitly unlocking with deck_update. Read status and design_check separately; read warnings and design_warning separately in the confirmation record, and inspect warning_details for structured locations. Overflow warnings use generated element geometry; preserved manual geometry may be unevaluated. A success means rendering and the design-path check passed, not that the deck is complete."""
    if generation_mode not in {"freeform", "legacy", "separated"}:
        raise DeckError("generation_mode must be freeform, legacy, or separated")
    if design_yaml is not None and not isinstance(design_yaml, str):
        raise DeckError("design_yaml must be a YAML string")
    try:
        template_selection = _validate_template_selection(template_id, template_selection)
    except DeckError as exc:
        return _failed_render_response({"status": "failed", "error": str(exc)}, generation_mode)
    title, subtitle, qmd_body = _normalize_qmd_input(qmd_body, title, subtitle)
    title, subtitle = title or "", subtitle or ""
    decoded_images = _decode_image_payloads(images)
    template = _template_dir(template_id)
    deck_id = uuid.uuid4().hex
    deck_dir = _new_deck_dir(name, deck_id)
    deck_dir.mkdir(parents=True, exist_ok=False)
    shutil.copy2(template / "template.pptx", deck_dir / "template.pptx")
    shutil.copy2(template / "style.css", deck_dir / "style.css")
    qmd = deck_dir / "deck.qmd"
    if design_yaml is not None:
        (deck_dir / "deck.design.yaml").write_text(design_yaml, encoding="utf-8", newline="\n")
    _store_image_payloads(deck_dir, decoded_images)
    _write_qmd(qmd, title, subtitle, qmd_body, generation_mode, template_id if generation_mode == "separated" else None)
    now = _now()
    metadata = {"deck_id": deck_id, "name": name, "title": title, "subtitle": subtitle, "template_id": template_id, "created_at": now, "updated_at": now}
    if template_selection is not None:
        metadata["template_selection"] = template_selection
    (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    result = _run_render(deck_id)
    if result and result[0].type == "text":
        try:
            summary = json.loads(result[0].text)
        except (TypeError, json.JSONDecodeError):
            summary = {}
        if "error" not in summary and "deck_id" in summary:
            result.append(TextContent(
                type="text",
                text=(
                    f"Saved files: QMD {qmd.resolve()}; PPTX {qmd.with_suffix('.pptx').resolve()}. "
                    "Read deck.pptx directly from the deck folder for file retrieval. "
                    "For revisions and completion checks, follow get_creation_guide using the same deck_id."
                ),
            ))
    return result


@mcp.tool()
def deck_update(deck_id: str, qmd_body: str, title: str | None = None, subtitle: str | None = None, generation_mode: str | None = None, images: list[ImagePayload] | None = None, design_yaml: str | None = None, discard_manual_edits: bool = False, unlock_preserved: list[str] | None = None, template_selection: dict[str, Any] | None = None) -> list[TextContent | ImageContent]:
    """Replace complete QMD and regenerate the same deck_id. Follow get_creation_guide. Complete the content and wording review in the guide before submitting QMD. Freeform locked elements keep the preserved manual design; inspect preserved_elements and use unlock_preserved=[\"<slide_id>:<element_id>\"] to remove selected preservation entries. If the saved PPTX changed since its last render/import/image fill, call deck_import_freeform_edits first; discard_manual_edits=true explicitly permits overwriting it. Preserve existing generation mode unless explicitly changed. template_selection omitted reuses the saved selection; an object replaces it; {\"clear\": true} clears it. For separated mode, design_yaml replaces the saved deck.design.yaml; omit it to reuse. Optional images contain {filename, content_base64}. Return missing_images, preserved_elements, qmd_path and pptx_path. Read status and design_check separately; read warnings and design_warning separately in the confirmation record, and inspect warning_details for structured locations. Overflow warnings use generated element geometry; preserved manual geometry may be unevaluated. A success means rendering and the design-path check passed, not that the deck is complete."""
    if generation_mode is not None and generation_mode not in {"freeform", "legacy", "separated"}:
        raise DeckError("generation_mode must be freeform, legacy, or separated")
    if design_yaml is not None and not isinstance(design_yaml, str):
        raise DeckError("design_yaml must be a YAML string")
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        try:
            _deck_dir, _metadata, qmd = _read_deck(deck_id)
            lock_mode = _qmd_generation_mode(qmd)
        except Exception:
            lock_mode = generation_mode if generation_mode in {"freeform", "legacy", "separated"} else "legacy"
        return _failed_render_response({"deck_id": deck_id, "status": "failed", "timed_out": True, "error": f"render lock timed out after {RENDER_TIMEOUT_SECONDS} seconds"}, lock_mode)
    try:
        deck_dir, metadata, qmd = _read_deck(deck_id)
        selected_template = metadata.get("template_selection")
        clear_template_selection = template_selection == {"clear": True}
        if clear_template_selection:
            selected_template = None
        elif template_selection is not None:
            selected_template = template_selection
        try:
            if selected_template is not None:
                deck_template = deck_dir / "template.pptx"
                if not deck_template.is_file():
                    deck_template = _template_dir(str(metadata.get("template_id", ""))) / "template.pptx"
                selected_template = _validate_template_selection(
                    str(metadata.get("template_id", "")), selected_template, deck_template)
            if clear_template_selection:
                metadata.pop("template_selection", None)
            elif template_selection is not None:
                metadata["template_selection"] = selected_template
        except DeckError as exc:
            return _failed_render_response(
                {"deck_id": deck_id, "status": "failed", "error": str(exc)},
                _qmd_generation_mode(qmd),
            )
        update_warnings: list[str] = []
        pptx_path = qmd.with_suffix(".pptx")
        if pptx_path.is_file():
            current_hash = _sha256(pptx_path)
            saved_hash = metadata.get("pptx_sha256")
            if saved_hash and current_hash != saved_hash and not discard_manual_edits:
                raise DeckError("Saved PPTX has unimported manual edits. Call deck_import_freeform_edits before deck_update, or set discard_manual_edits=true to overwrite them.")
            if not saved_hash:
                backup_warnings = _guard_pptx_before_write(deck_dir, metadata, pptx_path)
                update_warnings.extend(backup_warnings)
        unlock_warnings: list[str] = []
        unlock_manifest: dict[str, Any] | None = None
        requested_unlocks = set(unlock_preserved or [])
        if unlock_preserved:
            manifest_path = deck_dir / "deck.preserved.yaml"
            import yaml
            manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8")) if manifest_path.is_file() else {}
            manifest = manifest if isinstance(manifest, dict) else {}
            entries = manifest.get("entries", [])
            entries = entries if isinstance(entries, list) else []
            existing = {f"{entry.get('slide_id')}:{entry.get('element_id')}" for entry in entries if isinstance(entry, dict)}
            unlock_warnings.extend(f"No preserved entry found for {selector}" for selector in sorted(requested_unlocks - existing))
            manifest["schema_version"] = manifest.get("schema_version", 1)
            manifest["entries"] = [entry for entry in entries
                                   if not isinstance(entry, dict) or f"{entry.get('slide_id')}:{entry.get('element_id')}" not in requested_unlocks]
            unlock_manifest = manifest
        decoded_images = _decode_image_payloads(images)
        old_title, old_subtitle, old_body = _parse_qmd(qmd.read_text(encoding="utf-8"))
        normalized_title, normalized_subtitle, qmd_body = _normalize_qmd_input(qmd_body, title, subtitle)
        current_mode = _qmd_generation_mode(qmd)
        new_mode = generation_mode or current_mode
        new_title = normalized_title if normalized_title is not None else old_title
        new_subtitle = normalized_subtitle if normalized_subtitle is not None else old_subtitle
        if new_mode == "freeform":
            scripts_path = str(ROOT / "scripts")
            if scripts_path not in sys.path:
                sys.path.insert(0, scripts_path)
            from freeform_pptx import _front_matter, preserve_matching_slide_ids

            current_metadata, _current_body = _front_matter(qmd.read_text(encoding="utf-8"))
            fmt = current_metadata.get("format")
            pptx_format = fmt.get("pptx") if isinstance(fmt, dict) else None
            slide_level = pptx_format.get("slide-level", 2) if isinstance(pptx_format, dict) else 2
            qmd_body = preserve_matching_slide_ids(qmd_body, old_body, slide_level)
            qmd_body = _remove_unlocked_markers(qmd_body, requested_unlocks, slide_level)
            manifest_path = deck_dir / "deck.preserved.yaml"
            if manifest_path.is_file():
                import yaml
                manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8")) or {}
                entries = manifest.get("entries", []) if isinstance(manifest, dict) else []
                locked_changes = _locked_text_changes(qmd_body, entries if isinstance(entries, list) else [],
                                                      slide_level, requested_unlocks)
            else:
                locked_changes = []
        else:
            locked_changes = []
        design_path = deck_dir / "deck.design.yaml"
        image_dir = deck_dir / "images"
        assets_path = qmd.with_suffix(".assets.json")
        update_snapshot = {}
        image_dir_existed = False
        original_image_paths: set[Path] = set()
        if unlock_manifest is not None:
            for path in (qmd, deck_dir / "deck.json", deck_dir / "deck.preserved.yaml", pptx_path, design_path, assets_path):
                update_snapshot[path] = path.read_bytes() if path.is_file() else None
            if assets_path.is_file():
                try:
                    assets = json.loads(assets_path.read_text(encoding="utf-8"))
                    document_id = assets.get("documentId") if isinstance(assets, dict) else None
                    scripts_path = str(ROOT / "scripts")
                    if scripts_path not in sys.path:
                        sys.path.insert(0, scripts_path)
                    from m3_core import valid_document_id

                    if valid_document_id(document_id):
                        from m3_checkpoint import baseline_path, checkpoint_path

                        for path in (checkpoint_path(deck_dir, document_id), baseline_path(deck_dir, document_id)):
                            update_snapshot[path] = path.read_bytes() if path.is_file() else None
                except (OSError, ValueError, TypeError):
                    # Non-M3 or malformed assets have no associated M3 checkpoint files.
                    pass
            image_dir_existed = image_dir.is_dir() and not image_dir.is_symlink()
            original_image_paths = set(image_dir.iterdir()) if image_dir_existed else set()
            for path in original_image_paths:
                if path.is_file():
                    update_snapshot[path] = path.read_bytes()
        try:
            if design_yaml is not None:
                design_path.write_text(design_yaml, encoding="utf-8", newline="\n")
            _store_image_payloads(deck_dir, decoded_images)
            _write_qmd(qmd, new_title, new_subtitle, qmd_body, new_mode,
                       (str(metadata.get("template_id", "")) or None) if new_mode == "separated" else None)
            metadata["title"] = new_title
            metadata["subtitle"] = new_subtitle
            metadata["updated_at"] = _now()
            (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            if unlock_manifest is not None:
                import yaml
                (deck_dir / "deck.preserved.yaml").write_text(yaml.safe_dump(unlock_manifest, sort_keys=False, allow_unicode=True), encoding="utf-8")
            result = _run_render(deck_id)
            failed_render = False
            if result and result[0].type == "text":
                try:
                    render_payload = json.loads(result[0].text)
                    status = render_payload.get("status")
                    failed_render = (status is not None and status != "success") or bool(render_payload.get("error"))
                except (TypeError, json.JSONDecodeError):
                    pass
            if failed_render and unlock_manifest is not None:
                rollback_errors = _rollback_unlock_update(update_snapshot, image_dir, original_image_paths, image_dir_existed)
                if rollback_errors:
                    payload = json.loads(result[0].text)
                    payload.setdefault("warnings", []).append("Unlock rollback had errors: " + "; ".join(rollback_errors))
                    result[0] = TextContent(type="text", text=json.dumps(payload, ensure_ascii=False))
                return result
        except Exception as exc:
            if unlock_manifest is not None:
                rollback_errors = _rollback_unlock_update(update_snapshot, image_dir, original_image_paths, image_dir_existed)
                if rollback_errors and hasattr(exc, "add_note"):
                    exc.add_note("Unlock rollback had errors: " + "; ".join(rollback_errors))
            raise
        if locked_changes and result and result[0].type == "text":
            payload = json.loads(result[0].text)
            payload["locked_changes_ignored"] = locked_changes
            payload.setdefault("warnings", []).append(
                "保全中のため変更は反映されていない。反映するには unlock_preserved で明示解除すること"
            )
            result[0] = TextContent(type="text", text=json.dumps(payload, ensure_ascii=False))
        if (unlock_warnings or update_warnings) and result and result[0].type == "text":
            payload = json.loads(result[0].text)
            payload.setdefault("warnings", []).extend(update_warnings + unlock_warnings)
            result[0] = TextContent(type="text", text=json.dumps(payload, ensure_ascii=False))
        return result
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


def _qmd_generation_mode(qmd_path: Path) -> str:
    text = qmd_path.read_text(encoding="utf-8")
    front = re.match(r"\A\ufeff?---[ \t]*\r?\n(.*?)\r?\n---[ \t]*(?:\r?\n|\Z)", text, re.DOTALL)
    if front and re.search(r"(?m)^md-slide-tool-format:\s*['\"]?freeform-v1['\"]?\s*(?:#.*)?$", front.group(1)):
        return "freeform"
    if front and re.search(r"(?m)^md-slide-tool-format:\s*['\"]?separated-v1['\"]?\s*(?:#.*)?$", front.group(1)):
        return "separated"
    return "legacy"


@mcp.tool()
def deck_import_freeform_edits(deck_id: str) -> dict[str, Any]:
    """Import supported freeform edits and preserve unsupported manual designs across regeneration. This applies only to freeform-v1; separated/legacy imports cannot preserve manual changes."""
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        raise DeckError(f"deck lock timed out after {RENDER_TIMEOUT_SECONDS} seconds")
    try:
        _deck_dir_path, _metadata, qmd = _read_deck(deck_id)
        if _qmd_generation_mode(qmd) != "freeform":
            raise DeckError("Manual-edit import is not supported for separated or legacy decks; their manual PPTX edits will not be preserved. Use a freeform-v1 deck.")
        pptx = qmd.with_suffix(".pptx")
        if not pptx.is_file():
            raise DeckError(f"Saved PowerPoint is missing: {pptx.name}")
        scripts_path = str(ROOT / "scripts")
        if scripts_path not in sys.path:
            sys.path.insert(0, scripts_path)
        from freeform_import import import_edits

        before = qmd.read_bytes()
        result = import_edits(pptx, qmd)
        if qmd.read_bytes() != before:
            result["qmd_updated"] = True
        deck_dir, metadata, _ = _read_deck(deck_id)
        current_pptx_hash = _sha256(pptx)
        if qmd.read_bytes() != before or current_pptx_hash != metadata.get("diagnostics_pptx_sha256"):
            metadata["last_warnings"] = []
            metadata["last_warning_details"] = []
            metadata["diagnostics_qmd_sha256"] = None
            metadata["diagnostics_pptx_sha256"] = None
        metadata["pptx_sha256"] = current_pptx_hash
        metadata["rendered_qmd_sha256"] = _sha256(qmd)
        (deck_dir / "deck.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        result["deck_id"] = deck_id
        result.setdefault("qmd_updated", result.get("updated_elements", 0) > 0 or bool(result.get("deleted_elements")) or bool(result.get("added_elements")))
        return result
    finally:
        _render_lock.release()


@mcp.tool()
def deck_preview(deck_id: str) -> list[TextContent | ImageContent]:
    """Return every slide preview, presenter notes coverage, warnings, and warning_details for the verification steps in get_creation_guide. Preview does not independently certify completion or clear an incomplete design check."""
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        _deck_dir = None
        try:
            _deck_dir, _metadata, qmd = _read_deck(deck_id)
            pptx_path = qmd.with_suffix(".pptx")
            slide_count = len(Presentation(str(pptx_path)).slides) if pptx_path.is_file() else 0
            qmd_path = str(qmd.resolve())
            saved_pptx_path = str(pptx_path.resolve())
            mode = _qmd_generation_mode(qmd)
        except Exception:
            slide_count = 0
            qmd_path = ""
            saved_pptx_path = ""
            mode = "unknown"
        error = f"preview lock timed out after {RENDER_TIMEOUT_SECONDS} seconds"
        check = {"state": "not_checked", "generation_mode": mode,
                 "issues": [{"code": "preview_timeout", "slide_number": 1,
                             "slide_id": None, "title": "", "blocking": True}],
                 "next_action": "retry"}
        summary = {
            "deck_id": deck_id, "qmd_path": qmd_path, "pptx_path": saved_pptx_path,
            "slide_count": 0,
            "presenter_notes": {"slides_with_notes": 0, "slide_count": slide_count,
                                "complete": False, "slides": []},
            "warnings": [error], "missing_images": [], "images": [],
            "warning_details": [{"code": "legacy_warning", "message": error, "page": None,
                                 "slide_id": None, "element_id": None, "severity": "warning"}],
            "preserved_elements": _preserved_elements(_deck_dir) if _deck_dir is not None else [],
            "design_check": check, "status": "failed", "design_warning": error,
            "timed_out": True, "error": error,
        }
        return [TextContent(type="text", text=json.dumps(summary, ensure_ascii=False))]
    try:
        return _render_deck(deck_id)
    finally:
        _render_lock.release()


@mcp.tool()
def deck_export(deck_id: str, format: Literal["png", "pdf"], pages: list[int] | None = None) -> dict[str, Any]:
    """Export selected saved-PPTX pages as PNG files or one PDF. Page numbers are 1-based; omitted pages means all pages. The saved PPTX is opened read-only and is never regenerated."""
    if format not in {"png", "pdf"}:
        raise DeckError("format must be 'png' or 'pdf'")
    if pages is not None:
        if not isinstance(pages, list) or not pages:
            raise DeckError("pages must be omitted or a non-empty array of 1-based page numbers")
        if any(isinstance(page, bool) or not isinstance(page, int) for page in pages):
            raise DeckError("every pages entry must be an integer")
        if len(set(pages)) != len(pages):
            raise DeckError("pages must not contain duplicates")
    if not _render_lock.acquire(timeout=RENDER_TIMEOUT_SECONDS):
        raise DeckError(f"deck lock timed out after {RENDER_TIMEOUT_SECONDS} seconds")
    try:
        deck_dir, metadata, qmd = _read_deck(deck_id)
        pptx_path = qmd.with_suffix(".pptx")
        rendered_qmd_sha256 = metadata.get("rendered_qmd_sha256")
        if metadata.get("render_failed"):
            raise DeckError("The current QMD has no matching successful render; the previous PPTX is not eligible for export")
        if rendered_qmd_sha256 and rendered_qmd_sha256 != _sha256(qmd):
            raise DeckError("The current QMD has no matching saved PPTX generation; the previous PPTX is not eligible for export")
        if not pptx_path.is_file():
            raise DeckError("Saved PowerPoint is missing")
        source_hash = _sha256(pptx_path)
        presentation = Presentation(str(pptx_path))
        slide_count = len(presentation.slides)
        selected = list(range(1, slide_count + 1)) if pages is None else sorted(pages)
        if not selected:
            raise DeckError("The saved PowerPoint has no slides")
        if any(page < 1 or page > slide_count for page in selected):
            raise DeckError(f"page number is outside 1..{slide_count}")
        page_set = "all" if pages is None else "pages-" + "-".join(f"{page:04d}" for page in selected)
        relative_base = Path("exports") / source_hash[:12] / format / page_set
        destination = _safe_deck_write_path(deck_dir, relative_base)
        # Refuse any symlink/junction in the output path before creating files.
        current = deck_dir.resolve()
        for part in relative_base.parts:
            current = current / part
            is_junction = getattr(os.path, "isjunction", None)
            if current.is_symlink() or (is_junction is not None and is_junction(current)):
                raise DeckError("export output path contains a symlink or junction")
        export_root = _safe_deck_write_path(deck_dir, "exports")
        export_root.mkdir(exist_ok=True)
        stage = export_root / f".staging-{uuid.uuid4().hex}"
        stage.mkdir()
        try:
            outputs = _powerpoint_export(deck_dir, pptx_path, output_dir=stage,
                                         export_format=format, pages=None if pages is None else selected,
                                         clear_existing=False)
            if _sha256(pptx_path) != source_hash:
                raise DeckError("Saved PPTX changed during export; result was discarded")
            if format == "pdf":
                from pypdf import PdfReader
                if len(PdfReader(str(outputs[0])).pages) != len(selected):
                    raise DeckError("PowerPoint produced a PDF with an unexpected page count")
            destination.parent.mkdir(parents=True, exist_ok=True)
            old = destination.with_name(destination.name + ".old-" + uuid.uuid4().hex)
            if destination.exists():
                os.replace(destination, old)
            try:
                os.replace(stage, destination)
            except Exception:
                if old.exists() and not destination.exists():
                    os.replace(old, destination)
                raise
            if old.exists():
                shutil.rmtree(old)
            output_paths = [destination / path.name for path in outputs]
            design_check = _design_check(qmd, _qmd_generation_mode(qmd), slide_count)
            missing_images = _missing_images(qmd)
            return {
                "deck_id": deck_id, "format": format, "pages": selected,
                "source_pptx_sha256": source_hash, "generated_at": _now(),
                "files": [{"path": path.relative_to(deck_dir).as_posix(), "size_bytes": path.stat().st_size}
                          for path in output_paths],
                "status": "success" if design_check["state"] in {"passed", "accepted_simple"} and not missing_images else "incomplete",
                "design_check": design_check,
                "missing_images": missing_images,
            }
        finally:
            if stage.exists():
                shutil.rmtree(stage)
    finally:
        _render_lock.release()


@mcp.tool()
def deck_get_qmd(deck_id: str) -> dict[str, Any]:
    """Return the current QMD and preserved manual design list for a deck."""
    folder, _metadata, qmd = _read_deck(deck_id)
    return {"deck_id": deck_id, "qmd": qmd.read_text(encoding="utf-8"), "preserved_elements": _preserved_elements(folder)}


@mcp.tool()
def decks_list() -> dict[str, Any]:
    """List decks and their slide counts."""
    decks = []
    folders: dict[str, list[tuple[Path, dict[str, Any]]]] = {}
    for root in _deck_search_roots():
        if not root.is_dir():
            continue
        try:
            folders_in_root = sorted(root.iterdir())
        except OSError:
            continue
        for folder in folders_in_root:
            if folder.is_symlink() or not folder.is_dir() or not (folder.name.startswith("mcp-") or DECK_ID_RE.fullmatch(folder.name)):
                continue
            if folder.resolve().parent != root.resolve():
                continue
            try:
                metadata = json.loads((folder / "deck.json").read_text(encoding="utf-8"))
                deck_id = metadata.get("deck_id")
                if not isinstance(deck_id, str) or not DECK_ID_RE.fullmatch(deck_id):
                    continue
                entry = (folder.resolve(), metadata)
                entries = folders.setdefault(deck_id, [])
                if all(existing[0] != entry[0] for existing in entries):
                    entries.append(entry)
            except (OSError, ValueError, AttributeError):
                continue
    ambiguous = sorted(deck_id for deck_id, entries in folders.items() if len(entries) > 1)
    if ambiguous:
        raise DeckError(f"Ambiguous deck_id values found in multiple folders: {', '.join(ambiguous)}")
    for deck_id, entries in sorted(folders.items()):
        folder, metadata = entries[0]
        try:
            qmd = _qmd_path(folder)
            pptx = qmd.with_suffix(".pptx")
            slides = len(Presentation(str(pptx)).slides) if pptx.is_file() else 0
            decks.append({"deck_id": deck_id, "name": metadata["name"], "title": metadata["title"], "slide_count": slides, "updated_at": metadata["updated_at"]})
        except (OSError, ValueError, KeyError):
            continue
    return {"decks": decks}


if __name__ == "__main__":
    mcp.run(transport="streamable-http")
