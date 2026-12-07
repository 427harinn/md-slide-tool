"""Canonical QMD/assets/image content fingerprints shared by sync paths."""
from __future__ import annotations
import hashlib
import json
import re
import shutil
import subprocess
from pathlib import Path
from m3_core import split_front_matter

def _normalize_import_ast(ast: dict) -> dict:
    """Merge Pandoc's spaced image attribute spelling into its Image node."""
    attribute_pattern = re.compile(r'^\{element-id="([^"{}]+)"\}$')

    def inline_literal(node) -> str | None:
        if not isinstance(node, dict):
            return None
        if node.get("t") == "Str" and isinstance(node.get("c"), str):
            return node["c"]
        if node.get("t") == "Quoted":
            quoted = node.get("c")
            if (isinstance(quoted, list) and len(quoted) == 2
                    and quoted[0] == {"t": "DoubleQuote"}
                    and isinstance(quoted[1], list)):
                parts = []
                for child in quoted[1]:
                    if not isinstance(child, dict) or child.get("t") != "Str" \
                            or not isinstance(child.get("c"), str):
                        return None
                    parts.append(child["c"])
                return '"' + "".join(parts) + '"'
        return None

    def visit(value):
        if isinstance(value, list):
            index = 0
            while index + 2 < len(value):
                image = value[index]
                separator = value[index + 1]
                element_id = None
                remove_count = 0
                if (isinstance(image, dict) and image.get("t") == "Image"
                        and isinstance(image.get("c"), list) and len(image["c"]) == 3
                        and isinstance(separator, dict) and separator.get("t") == "Space"):
                    marker_text = ""
                    token_count = 0
                    for token in value[index + 2:index + 10]:
                        literal = inline_literal(token)
                        if literal is None:
                            break
                        marker_text += literal
                        token_count += 1
                        match = attribute_pattern.fullmatch(marker_text)
                        if match:
                            element_id = match.group(1)
                            remove_count = token_count + 1  # separator plus marker tokens
                            break
                        if len(marker_text) > 80 or "}" in marker_text:
                            break
                if element_id:
                    image_attributes, _alt, target = image["c"]
                    if (isinstance(image_attributes, list) and len(image_attributes) == 3
                            and isinstance(image_attributes[2], list)
                            and isinstance(target, list) and len(target) == 2
                            and not any(item[0] == "element-id"
                                        for item in image_attributes[2]
                                        if isinstance(item, list) and item)):
                        image_attributes[2].append(["element-id", element_id])
                        if target[1] in ("fig:", "#fig:"):
                            target[1] = ""
                        del value[index + 1:index + 1 + remove_count]
                        continue
                index += 1
            for child in value:
                visit(child)
        elif isinstance(value, dict):
            if value.get("t") == "Image" and isinstance(value.get("c"), list) \
                    and len(value["c"]) == 3:
                image_attributes, _alt, target = value["c"]
                has_element_id = (
                    isinstance(image_attributes, list) and len(image_attributes) == 3
                    and isinstance(image_attributes[2], list)
                    and any(isinstance(item, list) and len(item) == 2
                            and item[0] == "element-id" and item[1]
                            for item in image_attributes[2])
                )
                if (has_element_id and isinstance(target, list) and len(target) == 2
                        and target[1] in ("fig:", "#fig:")):
                    target[1] = ""
            for child in value.values():
                visit(child)

    visit(ast)
    return ast


def _normalize_soft_breaks_for_comparison(ast: dict) -> dict:
    """Treat paragraph soft breaks like spaces in comparison-only ASTs."""
    def normalize_inlines(value):
        if isinstance(value, list):
            for index, child in enumerate(value):
                if isinstance(child, dict) and child.get("t") == "SoftBreak":
                    value[index] = {"t": "Space"}
                else:
                    normalize_inlines(child)
        elif isinstance(value, dict):
            for child in value.values():
                normalize_inlines(child)

    def visit_blocks(value):
        if isinstance(value, list):
            for child in value:
                visit_blocks(child)
        elif isinstance(value, dict):
            if value.get("t") in ("Para", "Plain"):
                normalize_inlines(value.get("c"))
            else:
                for child in value.values():
                    visit_blocks(child)

    visit_blocks(ast)
    return ast


def _qmd_import_content(raw: bytes) -> tuple[bytes, bytes]:
    """Return front matter and a canonical Markdown AST (or exact body fallback)."""
    front, body = split_front_matter(raw)
    pandoc = shutil.which("pandoc")
    if pandoc:
        try:
            parsed = subprocess.run(
                [pandoc, "--from=markdown+header_attributes+link_attributes", "--to=json"],
                input=body,
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False,
            )
            if parsed.returncode == 0:
                ast = _normalize_soft_breaks_for_comparison(
                    _normalize_import_ast(json.loads(parsed.stdout.decode("utf-8")))
                )
                return front, json.dumps(
                    ast, ensure_ascii=False, sort_keys=True, separators=(",", ":"),
                ).encode("utf-8")
        except (OSError, UnicodeDecodeError, json.JSONDecodeError):
            pass
    # A missing or unusable parser must never turn a real difference into a
    # silent checkpoint advance. Exact comparison may prompt on formatting-only
    # changes, which is the safe fallback.
    return front, body


def same_import_body_content(left: bytes, right: bytes) -> bool:
    """Compare Markdown body fragments using the import soft-break rules."""
    # Keep the comparison on the exact same AST normalization path as M5a.
    # With no usable Pandoc, _qmd_import_content deliberately falls back to
    # exact bytes; joining QMD soft-break lines before this call still permits
    # the safe, formatting-only case without weakening that fallback.
    empty_front_matter = b"---\n---\n"
    return (_qmd_import_content(empty_front_matter + left)[1]
            == _qmd_import_content(empty_front_matter + right)[1])


def _strict_qmd_import_content(raw: bytes) -> tuple[bytes, bytes]:
    """Canonicalize QMD content; fingerprint generation requires Pandoc."""
    front, body = split_front_matter(raw)
    pandoc = shutil.which("pandoc")
    if not pandoc:
        raise RuntimeError("Pandoc is required to calculate contentHash")
    parsed = subprocess.run(
        [pandoc, "--from=markdown+header_attributes+link_attributes", "--to=json"],
        input=body, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False,
    )
    if parsed.returncode != 0:
        raise RuntimeError(parsed.stderr.decode("utf-8", errors="replace").strip()
                           or "Pandoc failed to calculate contentHash")
    ast = _normalize_soft_breaks_for_comparison(
        _normalize_import_ast(json.loads(parsed.stdout.decode("utf-8")))
    )
    return front, json.dumps(ast, ensure_ascii=False, sort_keys=True,
                             separators=(",", ":")).encode("utf-8")


def front_matter_hash_from_bytes(raw: bytes) -> str:
    """Hash the exact front matter bytes without persisting the text itself."""
    front, _ = split_front_matter(raw)
    return hashlib.sha256(front).hexdigest()


def checkpoint_content_hashes_or_legacy(qmd: bytes, assets: bytes,
                                        image_bytes: dict[str, bytes]) -> tuple[str | None, str | None]:
    """Return optional checkpoint hashes, falling back to the legacy schema on failure."""
    try:
        return content_hash_from_bytes(qmd, assets, image_bytes), front_matter_hash_from_bytes(qmd)
    except Exception:
        # Missing/unusable Pandoc or invalid hash inputs must not make a
        # successful operation fail while writing a checkpoint. Legacy
        # checkpoints are treated conservatively by conflict judgment.
        return None, None


def normalized_assets_bytes(raw: bytes) -> bytes:
    """Canonical JSON used for content-level asset comparison and hashing."""
    value = json.loads(raw.decode("utf-8"))
    if not isinstance(value, dict):
        raise ValueError("invalid assets record for contentHash")
    return json.dumps(value, ensure_ascii=False, sort_keys=True,
                      separators=(",", ":")).encode("utf-8")


def content_hash_from_bytes(qmd: bytes, assets: bytes, image_bytes: dict[str, bytes],
                            front_matter_hash: str | None = None) -> str:
    """Hash the normalized QMD/assets/image components without storing source text."""
    front, ast = _strict_qmd_import_content(qmd)
    front_hash = (hashlib.sha256(front).hexdigest()
                  if front_matter_hash is None else front_matter_hash)
    if (not isinstance(front_hash, str) or len(front_hash) != 64
            or any(c not in "0123456789abcdef" for c in front_hash)):
        raise ValueError("frontMatterHash must be a lowercase SHA-256 digest")
    normalized_assets = normalized_assets_bytes(assets)
    asset_record = json.loads(normalized_assets.decode("utf-8"))
    if not isinstance(asset_record.get("elements"), list):
        raise ValueError("invalid assets record for contentHash")
    referenced = sorted({item["path"] for item in asset_record["elements"]
                         if isinstance(item, dict) and isinstance(item.get("path"), str)})
    image_hashes = {}
    for image_path in referenced:
        if image_path not in image_bytes:
            raise ValueError(f"referenced image is unavailable for contentHash: {image_path}")
        image_hashes[image_path] = hashlib.sha256(image_bytes[image_path]).hexdigest()
    normalized = json.dumps({
        "frontMatterHash": front_hash,
        "ast": json.loads(ast.decode("utf-8")),
        "assets": json.loads(normalized_assets.decode("utf-8")),
        "images": image_hashes,
    }, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(normalized).hexdigest()


def content_hash_for_pair(qmd_path: Path, qmd: bytes, assets: bytes,
                          image_overrides: dict[str, bytes] | None = None,
                          front_matter_hash: str | None = None) -> str:
    """Fingerprint candidate bytes with referenced images from disk or overrides."""
    root = qmd_path.resolve().parent
    record = json.loads(assets.decode("utf-8"))
    images = dict(image_overrides or {})
    for element in record.get("elements", []):
        image_path = element.get("path") if isinstance(element, dict) else None
        if not isinstance(image_path, str) or image_path in images:
            continue
        image = (root / image_path).resolve()
        try:
            image.relative_to(root)
        except ValueError as exc:
            raise ValueError(f"referenced image escapes project for contentHash: {image_path}") from exc
        images[image_path] = image.read_bytes()
    return content_hash_from_bytes(qmd, assets, images, front_matter_hash)


def read_content_inputs(qmd_path: Path, assets_path: Path) -> tuple[bytes, bytes, dict[str, bytes]]:
    """Read one coherent candidate's QMD/assets and all referenced image bytes."""
    qmd_path = qmd_path.resolve()
    root = qmd_path.parent
    qmd_bytes = qmd_path.read_bytes()
    assets_bytes = assets_path.read_bytes()
    record = json.loads(assets_bytes.decode("utf-8"))
    if not isinstance(record, dict) or not isinstance(record.get("elements"), list):
        raise ValueError("invalid assets record for contentHash")
    images: dict[str, bytes] = {}
    referenced = sorted({item["path"] for item in record["elements"]
                         if isinstance(item, dict) and isinstance(item.get("path"), str)})
    for image_path in referenced:
        image = (root / image_path).resolve()
        try:
            image.relative_to(root)
        except ValueError as exc:
            raise ValueError(f"referenced image escapes project for contentHash: {image_path}") from exc
        images[image_path] = image.read_bytes()
    return qmd_bytes, assets_bytes, images


def content_hash_for_files(qmd_path: Path, assets_path: Path) -> str:
    """Calculate a strict fingerprint from a QMD/assets pair and referenced files."""
    qmd_bytes, assets_bytes, images = read_content_inputs(qmd_path, assets_path)
    return content_hash_from_bytes(qmd_bytes, assets_bytes, images)
