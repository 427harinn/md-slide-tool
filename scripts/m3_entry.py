#!/usr/bin/env python3
"""M3 CLI entry orchestration: lock, recover, then invoke Core operations."""

import argparse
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
from m3_core import (new_document_id, valid_document_id, read_custom_properties, split_front_matter,
                     qmd_body_sha256, write_custom_properties)
from m3_content import (
    _qmd_import_content, content_hash_from_bytes,
    front_matter_hash_from_bytes, normalized_assets_bytes, read_content_inputs,
)
from m3_transaction import _atomic_lock, bootstrap_key, recover_transactions, recover_bootstrap_transactions
from m3_checkpoint import (
    checkpoint_bytes, checkpoint_path, compare_checkpoint, fingerprint_bytes,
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
                              allow_stale_qmd: bool = False) -> tuple[bytes, bytes, dict[str, bytes]]:
    """Run a real import in an isolated workspace and return candidate QMD/assets."""
    with tempfile.TemporaryDirectory(prefix="pptx-import-preview-", dir=work_dir) as temp_name:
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
        if allow_stale_qmd:
            # Trial-only: permit inspection against current QMD while keeping
            # the real PPTX and the actual import guard untouched.
            write_custom_properties(trial_pptx, {
                "md-slide-tool.qmd-body-sha256": qmd_body_sha256(trial_qmd.read_bytes()),
            })
        importer = Path(__file__).resolve().parent / "import-pptx.py"
        result = subprocess.run(
            [sys.executable, str(importer), "--pptx", str(trial_pptx),
             "--qmd", str(trial_qmd), "--locked", "--read-only-pptx"],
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
        return trial_qmd.read_bytes(), candidate_assets, candidate_images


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
        content_hash = content_hash_from_bytes(qmd_bytes, assets_bytes, image_bytes)
        front_hash = front_matter_hash_from_bytes(qmd_bytes)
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

        target = checkpoint_path(project_dir, document_id)
        target.parent.mkdir(parents=True, exist_ok=True)
        temp_path = target.parent / f".{target.name}.{uuid.uuid4()}.tmp"
        try:
            temp_path.write_bytes(data)
            if not state_is_unchanged():
                return False
            os.replace(temp_path, target)
        finally:
            try:
                temp_path.unlink()
            except FileNotFoundError:
                pass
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

        target = checkpoint_path(project_dir, document_id)
        target.parent.mkdir(parents=True, exist_ok=True)
        temp_path = target.parent / f".{target.name}.{uuid.uuid4()}.tmp"
        try:
            temp_path.write_bytes(data)
            if not state_is_unchanged():
                return False
            os.replace(temp_path, target)
        finally:
            try:
                temp_path.unlink()
            except FileNotFoundError:
                pass
    return True


def utc_timestamp() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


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


def write_reopen_request(project_dir: Path, pptx: Path) -> dict:
    """Atomically publish a host-side PowerPoint reopen request."""
    requested_at = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
    request = {
        "pptxFileName": pptx.name,
        "requestedAt": requested_at,
        "requestId": str(uuid.uuid4()),
    }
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


def write_reopen_prompt(project_dir: Path, pptx: Path) -> dict:
    """Atomically publish a host-side prompt for an open PowerPoint file."""
    requested_at = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
    prompt = {
        "pptxFileName": pptx.name,
        "requestId": str(uuid.uuid4()),
        "requestedAt": requested_at,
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
    conflict_episode_active = False
    content_recheck_cache = None
    conflict_resolved_event_episode = None
    attempted_sync_qmd = None
    attempted_sync_pptx = None
    attempted_pending_render = None
    paused_event_keys = set()
    import_prompt_episode = None
    import_prompt_request_id = None
    import_prompt_write_failed_episode = None
    qmd_dirty_blocked_episode = None
    sync_state_judgment = None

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

    def publish_sync_state(status):
        nonlocal sync_state_judgment
        if status == sync_state_judgment:
            return
        sync_state_judgment = status
        try:
            atomic_write_json(sync_state_dir(project_dir) / "sync-state.json", {
                "judgment": status,
                "updatedAt": utc_timestamp(),
            }, "sync-state")
        except OSError:
            # UI state is advisory and must not stop synchronization.
            pass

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
                    byte_status = status
                    was_byte_conflict = byte_status == "conflict"
                    if sync and was_byte_conflict:
                        sync_state.observe(byte_status, fingerprints)
                    byte_conflict_stable = sync and was_byte_conflict and sync_state.last_state == (
                        byte_status, tuple(sorted(fingerprints.items()))
                    )
                    reclassified = False
                    if (byte_conflict_stable and record is not None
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
                    publish_sync_state(status)
                    is_sync_paused = sync and sync_pause_path(project_dir).exists()
                    if not is_sync_paused:
                        paused_event_keys.clear()

                    if sync and not was_byte_conflict:
                        sync_state.observe(status, fingerprints)
                    sync_is_stable = (
                        byte_conflict_stable if was_byte_conflict else
                        sync and sync_state.last_state == (status, tuple(sorted(fingerprints.items())))
                    )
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
                    if sync_is_stable and status == "conflict" and not conflict_episode_active:
                        changed_sides = []
                        if not result["matches"]["qmd"] or not result["matches"]["assets"]:
                            changed_sides.append("qmd")
                        if not result["matches"]["pptx"]:
                            changed_sides.append("pptx")
                        emit_sync_event(
                            "sync_conflict", status, result,
                            changed_sides=changed_sides,
                            message="両側の変更が競合したため同期を停止しました。手動で解決してください。",
                        )
                        conflict_episode_active = True
                    elif sync_is_stable and status != "conflict":
                        conflict_episode_active = False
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
                                        if qmd_open_blocked_episode == episode:
                                            try:
                                                request = write_reopen_request(project_dir, pptx)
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
                                if qmd_dirty_blocked_episode != episode:
                                    emit_sync_event("sync_blocked", status, result,
                                                    reason="qmd_dirty",
                                                    message="VS Code の QMD に未保存の変更があるため同期を保留しています。保存すると再開します。")
                                    qmd_dirty_blocked_episode = episode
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
            time.sleep(interval_ms / 1000)
    finally:
        signal.signal(signal.SIGINT, previous_handler)
    return 0


def run_locked(qmd: Path, operation: list[str], render_stdout=None,
               require_pptx_closed: bool = False, render_started=None,
               read_only_pptx: bool = False, defer_render: bool = False) -> int:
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
        command = [sys.executable, str(importer), "--pptx", operation[1],
                   "--qmd", str(qmd), "--locked"]
        if read_only_pptx:
            command.append("--read-only-pptx")
        if defer_render:
            command.append("--defer-render")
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
