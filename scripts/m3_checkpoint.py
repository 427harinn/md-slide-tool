#!/usr/bin/env python3
"""Durable M4 sync checkpoints for an M3-managed QMD/PPTX pair."""

from __future__ import annotations

import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path


SCHEMA_VERSION = 1


def checkpoint_path(project_dir: Path, document_id: str) -> Path:
    return project_dir / ".md-slide-tool" / "checkpoints" / f"{document_id}.json"


def baseline_path(project_dir: Path, document_id: str) -> Path:
    return project_dir / ".md-slide-tool" / "checkpoints" / f"{document_id}.baseline.qmd"


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def fingerprint_bytes(qmd: bytes, pptx: bytes, assets: bytes) -> dict[str, str]:
    return {"qmd": sha256_bytes(qmd), "pptx": sha256_bytes(pptx),
            "assets": sha256_bytes(assets)}


def fingerprint_paths(qmd_path: Path, pptx_path: Path, assets_path: Path) -> dict[str, str | None]:
    """Fingerprint the complete QMD file, managed PPTX, and same-stem assets."""
    return {
        "qmd": _fingerprint_path(qmd_path),
        "pptx": _fingerprint_path(pptx_path),
        "assets": _fingerprint_path(assets_path),
    }


def _fingerprint_path(path: Path) -> str | None:
    try:
        with path.open("rb") as stream:
            digest = hashlib.sha256()
            for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(chunk)
            return digest.hexdigest()
    except FileNotFoundError:
        return None


def checkpoint_record(document_id: str, operation: str,
                      fingerprints: dict[str, str | None],
                      content_hash: str | None = None,
                      front_matter_hash: str | None = None) -> dict:
    if operation not in ("render", "import"):
        raise ValueError("checkpoint operation must be render or import")
    if set(fingerprints) != {"qmd", "pptx", "assets"}:
        raise ValueError("checkpoint fingerprints must include qmd, pptx, and assets")
    if content_hash is not None and (not isinstance(content_hash, str) or len(content_hash) != 64 or
                                     any(c not in "0123456789abcdef" for c in content_hash)):
        raise ValueError("contentHash must be a lowercase SHA-256 digest")
    if front_matter_hash is not None and (
            not isinstance(front_matter_hash, str) or len(front_matter_hash) != 64 or
            any(c not in "0123456789abcdef" for c in front_matter_hash)):
        raise ValueError("frontMatterHash must be a lowercase SHA-256 digest")
    record = {
        "documentId": document_id,
        "schemaVersion": SCHEMA_VERSION,
        "fingerprints": fingerprints,
        "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        "operation": operation,
    }
    if content_hash is not None:
        record["contentHash"] = content_hash
    if front_matter_hash is not None:
        record["frontMatterHash"] = front_matter_hash
    return record


def checkpoint_bytes(document_id: str, operation: str,
                     fingerprints: dict[str, str | None],
                     content_hash: str | None = None,
                     front_matter_hash: str | None = None) -> bytes:
    record = checkpoint_record(document_id, operation, fingerprints, content_hash,
                               front_matter_hash)
    return (json.dumps(record, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def load_checkpoint(project_dir: Path, document_id: str) -> dict | None:
    path = checkpoint_path(project_dir, document_id)
    try:
        record = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return None
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"invalid sync checkpoint: {exc}") from exc
    if (not isinstance(record, dict) or record.get("documentId") != document_id or
            record.get("schemaVersion") != SCHEMA_VERSION or
            record.get("operation") not in ("render", "import") or
            not isinstance(record.get("updatedAt"), str)):
        raise ValueError("invalid sync checkpoint schema")
    stored = record.get("fingerprints")
    if (not isinstance(stored, dict) or set(stored) != {"qmd", "pptx", "assets"} or
            any(value is not None and (not isinstance(value, str) or len(value) != 64 or
                                       any(c not in "0123456789abcdef" for c in value))
                for value in stored.values())):
        raise ValueError("invalid sync checkpoint fingerprints")
    content_hash = record.get("contentHash")
    if content_hash is not None and (not isinstance(content_hash, str) or len(content_hash) != 64 or
                                     any(c not in "0123456789abcdef" for c in content_hash)):
        raise ValueError("invalid sync checkpoint contentHash")
    front_matter_hash = record.get("frontMatterHash")
    if front_matter_hash is not None and (
            not isinstance(front_matter_hash, str) or len(front_matter_hash) != 64 or
            any(c not in "0123456789abcdef" for c in front_matter_hash)):
        raise ValueError("invalid sync checkpoint frontMatterHash")
    return record


def compare_checkpoint(checkpoint: dict | None,
                       current: dict[str, str | None]) -> dict:
    if set(current) != {"qmd", "pptx", "assets"}:
        raise ValueError("current fingerprints must include qmd, pptx, and assets")
    if checkpoint is None:
        return {"status": "no_checkpoint", "matches": {key: False for key in current}}
    baseline = checkpoint["fingerprints"]
    matches = {key: current[key] == baseline[key] for key in ("qmd", "pptx", "assets")}
    qmd_changed = not matches["qmd"] or not matches["assets"]
    pptx_changed = not matches["pptx"]
    if qmd_changed and pptx_changed:
        status = "conflict"
    elif qmd_changed:
        status = "qmd_changed"
    elif pptx_changed:
        status = "pptx_changed"
    else:
        status = "in_sync"
    return {"status": status, "matches": matches}
