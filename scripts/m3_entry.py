#!/usr/bin/env python3
"""M3 CLI entry orchestration: lock, recover, then invoke Core operations."""

import argparse
import json
import os
import subprocess
import sys
import signal
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from m3_core import new_document_id, valid_document_id, read_custom_properties
from m3_transaction import _atomic_lock, bootstrap_key, recover_transactions, recover_bootstrap_transactions
from m3_checkpoint import compare_checkpoint, fingerprint_paths, load_checkpoint


def assets_path(qmd: Path) -> Path:
    return qmd.with_name(qmd.stem + ".assets.json")


def sync_pause_path(project_dir: Path) -> Path:
    return project_dir / ".md-slide-tool" / "sync-paused"


def sync_state_dir(project_dir: Path) -> Path:
    return project_dir / ".md-slide-tool"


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
    attempted_sync_qmd = None
    attempted_sync_pptx = None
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
                    publish_sync_state(status)
                    is_sync_paused = sync and sync_pause_path(project_dir).exists()
                    if not is_sync_paused:
                        paused_event_keys.clear()

                    if sync:
                        sync_state.observe(status, fingerprints)
                    sync_is_stable = sync and sync_state.last_state == (
                        status, tuple(sorted(fingerprints.items()))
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
                            elif pptx_lock.exists():
                                if sync_block_episode != episode:
                                    emit_sync_event(
                                        "sync_blocked", status, result,
                                        reason="pptx_open",
                                        message="PPTX が開かれているため同期を停止しました。PowerPoint で保存して閉じてください。",
                                    )
                                sync_block_episode = episode
                            elif sync_pause_path(project_dir).exists():
                                emit_sync_paused_once(status, result, fingerprints)
                            else:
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
                                        time.sleep(interval_ms / 1000)
                                        continue
                                sync_block_episode = None
                                phase = "import"
                                failure_reason = None
                                emit_sync_event("sync_started", status, result, phase=phase)
                                try:
                                    import_code = run_locked(
                                        qmd, ["import", str(pptx)],
                                        render_stdout=sys.stderr,
                                        require_pptx_closed=True,
                                    )
                                    if import_code != 0:
                                        failure_reason = f"import exited with status {import_code}"
                                    else:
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
                                        emit_sync_event(
                                            "sync_succeeded", status, result,
                                            phase="render",
                                        )
            time.sleep(interval_ms / 1000)
    finally:
        signal.signal(signal.SIGINT, previous_handler)
    return 0


def run_locked(qmd: Path, operation: list[str], render_stdout=None,
               require_pptx_closed: bool = False, render_started=None) -> int:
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
        return subprocess.call(
            [sys.executable, str(importer), "--pptx", operation[1], "--locked"],
            stdout=render_stdout,
        )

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
