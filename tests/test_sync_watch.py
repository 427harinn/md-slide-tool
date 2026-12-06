import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from m3_checkpoint import checkpoint_bytes, fingerprint_paths
from m3_core import qmd_body_sha256, write_custom_properties
from m3_entry import StableJudgment
from m3_transaction import _atomic_lock
from pptx import Presentation


DOCUMENT_ID = "document-123e4567-e89b-42d3-a456-426614174000"


class StableJudgmentTests(unittest.TestCase):
    def test_transitions_require_two_identical_poll_samples(self):
        debounce = StableJudgment()
        baseline = {"qmd": "q0", "pptx": "p0", "assets": "a0"}
        qmd_change = {"qmd": "q1", "pptx": "p0", "assets": "a0"}
        pptx_change = {"qmd": "q1", "pptx": "p1", "assets": "a0"}
        in_sync = {"qmd": "q1", "pptx": "p1", "assets": "a0"}

        self.assertFalse(debounce.observe("in_sync", baseline))  # initial state
        self.assertFalse(debounce.observe("qmd_changed", qmd_change))
        self.assertTrue(debounce.observe("qmd_changed", qmd_change))
        self.assertFalse(debounce.observe("qmd_changed", qmd_change))  # one event per state
        self.assertFalse(debounce.observe("pptx_changed", pptx_change))
        self.assertTrue(debounce.observe("pptx_changed", pptx_change))
        self.assertFalse(debounce.observe("in_sync", in_sync))
        self.assertTrue(debounce.observe("in_sync", in_sync))

    def test_fingerprint_change_restarts_the_stability_count(self):
        debounce = StableJudgment()
        debounce.observe("in_sync", {"qmd": "q0", "pptx": "p0", "assets": "a0"})
        self.assertFalse(debounce.observe("qmd_changed", {"qmd": "q1", "pptx": "p0", "assets": "a0"}))
        self.assertFalse(debounce.observe("qmd_changed", {"qmd": "q2", "pptx": "p0", "assets": "a0"}))
        self.assertTrue(debounce.observe("qmd_changed", {"qmd": "q2", "pptx": "p0", "assets": "a0"}))


class SyncWatchIntegrationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.project = Path(self.temp.name)
        self.qmd = self.project / "deck.qmd"
        self.pptx = self.project / "deck.pptx"
        self.assets = self.project / "deck.assets.json"
        self.qmd.write_text("---\ntitle: Deck\n---\n\n## Slide\n", encoding="utf-8")
        presentation = Presentation()
        presentation.slides.add_slide(presentation.slide_layouts[1])
        presentation.save(self.pptx)
        write_custom_properties(self.pptx, {
            "md-slide-tool.managed": "1",
            "md-slide-tool.format-version": "1",
            "md-slide-tool.document-id": DOCUMENT_ID,
            "md-slide-tool.qmd-body-sha256": qmd_body_sha256(self.qmd.read_bytes()),
        })
        self.assets.write_text(json.dumps({
            "schemaVersion": 2, "documentId": DOCUMENT_ID, "elements": [],
        }), encoding="utf-8")
        self.checkpoint = self.project / ".md-slide-tool" / "checkpoints" / f"{DOCUMENT_ID}.json"
        self.checkpoint.parent.mkdir(parents=True)
        self._save_checkpoint("render")
        self.events = queue.Queue()
        self.process = subprocess.Popen(
            ["node", str(ROOT / "cli" / "slidegen.js"), "watch", str(self.qmd), "--interval-ms", "50", "--emit-initial"],
            cwd=ROOT, text=True, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, bufsize=1,
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
        )
        self.reader = threading.Thread(target=self._read_events, daemon=True)
        self.reader.start()
        # Explicit initial emission acts as a readiness handshake for this subprocess test.
        initial = self.events.get(timeout=10)
        self.assertEqual(initial["judgment"], "in_sync")

    def tearDown(self):
        if self.process.poll() is None:
            if os.name == "nt":
                kill = subprocess.run(
                    ["taskkill", "/PID", str(self.process.pid), "/T", "/F"],
                    capture_output=True, check=False, text=True,
                )
                if self.process.poll() is None:
                    self.process.kill()
            else:
                self.process.send_signal(getattr(__import__("signal"), "SIGINT"))
            self.process.wait(timeout=5)
        if self.process.stdout:
            self.process.stdout.close()
        self.temp.cleanup()

    def _read_events(self):
        assert self.process.stdout is not None
        for line in self.process.stdout:
            self.events.put(json.loads(line))

    def _save_checkpoint(self, operation):
        self.checkpoint.write_bytes(checkpoint_bytes(
            DOCUMENT_ID, operation, fingerprint_paths(self.qmd, self.pptx, self.assets),
        ))

    def _next(self, judgment):
        event = self.events.get(timeout=4)
        self.assertEqual(event["judgment"], judgment)
        self.assertIn("timestamp", event)
        self.assertEqual(set(event["matches"]), {"qmd", "pptx", "assets"})
        return event

    def _assert_silent(self, seconds=0.18):
        with self.assertRaises(queue.Empty):
            self.events.get(timeout=seconds)

    def test_live_watch_debounces_pair_state_and_suppresses_locked_render_writes(self):
        self._assert_silent()

        # A sequence of partial QMD writes remains one settled qmd_changed event.
        for text in ("partial one", "partial two", "settled"):
            self.qmd.write_text(f"---\ntitle: Deck\n---\n\n{text}\n", encoding="utf-8")
            time.sleep(0.015)
        self._next("qmd_changed")
        self._assert_silent()

        # Model render's critical section and its committed outputs/checkpoint.
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / DOCUMENT_ID / "owner.lock"
        with _atomic_lock(lock_path):
            self.pptx.write_bytes(self.pptx.read_bytes() + b"rendered")
            self._save_checkpoint("render")
            time.sleep(0.12)
        self._next("in_sync")
        self._assert_silent()

        # A render that leaves the pair in_sync must not emit a duplicate event.
        with _atomic_lock(lock_path):
            self.pptx.write_bytes(self.pptx.read_bytes() + b"no-op render")
            self._save_checkpoint("render")
            time.sleep(0.12)
        self._assert_silent()

        self.pptx.write_bytes(self.pptx.read_bytes() + b"manual pptx edit")
        self._next("pptx_changed")
        self._assert_silent()

        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD edit\n", encoding="utf-8")
        self.pptx.write_bytes(self.pptx.read_bytes() + b"second pptx edit")
        self._next("conflict")
        self._assert_silent()

    def test_pause_resume_commands_update_project_marker_and_status(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"

        paused = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "pause", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(paused.returncode, 0, paused.stderr)
        self.assertTrue(marker.is_file())
        status = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(status.returncode, 0, status.stderr)
        self.assertIn("Sync: paused", status.stdout)

        # Both operations are idempotent and accept the paired QMD path.
        again = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "pause", str(self.pptx)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(again.returncode, 0, again.stderr)
        self.assertIn("already paused", again.stdout)
        self.assertTrue(marker.is_file())

        resumed = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "resume", str(self.pptx)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(resumed.returncode, 0, resumed.stderr)
        self.assertFalse(marker.exists())
        status = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(status.returncode, 0, status.stderr)
        self.assertIn("Sync: active", status.stdout)
        again = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "resume", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(again.returncode, 0, again.stderr)
        self.assertIn("already active", again.stdout)
        self.assertFalse(marker.exists())


RENDER_INTEGRATION_AVAILABLE = shutil.which("quarto") and shutil.which("bash")


@unittest.skipUnless(RENDER_INTEGRATION_AVAILABLE,
                     "real render integration requires Quarto and Bash (run in Dev Container)")
class SyncRenderIntegrationTests(unittest.TestCase):
    """End-to-end watch --sync checks using the real slidegen render pipeline."""

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.project = Path(self.temp.name)
        self.image = self.project / "picture.png"
        self.reference = self.project / "reference.pptx"
        self.qmd = self.project / "deck.qmd"
        self.pptx = self.project / "deck.pptx"
        self.assets = self.project / "deck.assets.json"
        self.reopen_prompt = self.project / ".md-slide-tool" / "reopen-prompt.json"
        self.reopen_request = self.project / ".md-slide-tool" / "reopen-request.json"
        from PIL import Image
        Image.new("RGB", (320, 180), "navy").save(self.image)
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: reference.pptx\n---\n\n## Slide\n",
            encoding="utf-8",
        )
        self.qmd.write_text(
            self.qmd.read_text(encoding="utf-8")
            + "\nOriginal body.\n\n![Original caption](picture.png)\n",
            encoding="utf-8",
        )
        shutil.copyfile(ROOT / "templates" / "pptx" / "template" / "template.pptx", self.reference)
        rendered = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "render", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=60,
        )
        if rendered.returncode:
            self.fail(f"initial fixture render failed: {rendered.stderr}")
        status = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(status.returncode, 0, status.stderr)
        self.assertIn("Status: in_sync", status.stdout)
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        self.checkpoint = self.project / ".md-slide-tool" / "checkpoints" / f"{document_id}.json"
        self.events = queue.Queue()
        self.process = subprocess.Popen(
            ["node", str(ROOT / "cli" / "slidegen.js"), "watch", str(self.qmd),
             "--interval-ms", "50", "--emit-initial", "--sync"],
            cwd=ROOT, text=True, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, bufsize=1,
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
        )
        self.reader = threading.Thread(target=self._read_events, daemon=True)
        self.reader.start()
        self.assertEqual(self.events.get(timeout=10)["judgment"], "in_sync")

    def tearDown(self):
        if self.process.poll() is None:
            if os.name == "nt":
                subprocess.run(
                    ["taskkill", "/PID", str(self.process.pid), "/T", "/F"],
                    capture_output=True, check=False,
                )
            else:
                self.process.send_signal(getattr(__import__("signal"), "SIGINT"))
            self.process.wait(timeout=5)
        if self.process.stdout:
            self.process.stdout.close()
        self.temp.cleanup()

    def _read_events(self):
        assert self.process.stdout is not None
        for line in self.process.stdout:
            self.events.put(json.loads(line))

    def _assert_silent(self, seconds=0.18):
        with self.assertRaises(queue.Empty):
            self.events.get(timeout=seconds)

    def _assert_no_type(self, event_type, seconds=0.18):
        deadline = time.monotonic() + seconds
        while time.monotonic() < deadline:
            try:
                event = self.events.get(timeout=max(0.01, deadline - time.monotonic()))
            except queue.Empty:
                return
            self.assertNotEqual(event.get("type"), event_type, event)

    def _next(self, judgment, timeout=8):
        event = self.events.get(timeout=timeout)
        self.assertEqual(event.get("judgment"), judgment, event)
        return event

    def _next_type(self, event_type, timeout=30):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            event = self.events.get(timeout=max(0.1, deadline - time.monotonic()))
            if event.get("type") == event_type:
                return event
            if event.get("type") in ("sync_started", "sync_succeeded", "sync_failed"):
                self.fail(f"expected {event_type}, received {event}")
        self.fail(f"timed out waiting for {event_type}")

    def _edit_pptx(self, unsupported=False):
        script = """
from pptx import Presentation
from pptx.util import Inches
import sys
path = sys.argv[1]
prs = Presentation(path)
body = next(shape for slide in prs.slides for shape in slide.shapes
            if shape.is_placeholder and int(shape.placeholder_format.type) == 7)
body.text = "Edited in PowerPoint."
picture = next(shape for slide in prs.slides for shape in slide.shapes if shape.shape_type == 13)
picture.left += Inches(0.5)
if sys.argv[2] == "unsupported":
    slide = next(slide for slide in prs.slides if any(shape.shape_type == 13 for shape in slide.shapes))
    slide.shapes.add_textbox(Inches(1), Inches(5), Inches(2), Inches(.3)).text = "Unsupported"
prs.save(path)
"""
        result = subprocess.run(
            [sys.executable, "-c", script, str(self.pptx), "unsupported" if unsupported else ""],
            text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)

    def _assert_status(self, expected):
        result = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn(f"Status: {expected}", result.stdout)

    def _run_pause_command(self, command):
        result = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), command, str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        return result

    def _write_vscode_state(self, dirty=False):
        path = self.project / ".md-slide-tool" / "vscode-state.json"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps({"documents": [{
            "relativePath": "deck.qmd",
            "isDirty": dirty,
            "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }]}), encoding="utf-8")
        return path

    def _assert_sync_state(self, expected):
        result = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn(f"Sync: {expected}", result.stdout)

    def test_pause_holds_qmd_sync_once_then_resume_renders(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        before_pptx = self.pptx.read_bytes()
        before_checkpoint = self.checkpoint.read_bytes()

        self._run_pause_command("pause")
        self.assertTrue(marker.is_file())
        self._assert_sync_state("paused")
        # Creating an already-present marker is an idempotent success.
        self._run_pause_command("pause")
        self.assertTrue(marker.is_file())

        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Paused slide\n\nThis must wait for resume.\n",
            encoding="utf-8",
        )
        changed = self._next("qmd_changed")
        self.assertEqual(changed["judgment"], "qmd_changed")
        paused = self._next_type("sync_paused")
        self.assertEqual(paused["judgment"], "qmd_changed")
        self.assertEqual(set(paused["matches"]), {"qmd", "pptx", "assets"})
        self._assert_no_type("sync_paused", 0.35)
        self.assertEqual(self.pptx.read_bytes(), before_pptx)
        self.assertEqual(self.checkpoint.read_bytes(), before_checkpoint)
        self._assert_sync_state("paused")

        self._run_pause_command("resume")
        self.assertFalse(marker.exists())
        self._assert_sync_state("active")
        # Removing a missing marker is also an idempotent success.
        self._run_pause_command("resume")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self.assertNotEqual(self.pptx.read_bytes(), before_pptx)
        self._assert_status("in_sync")

    def test_pause_holds_pptx_import_once_then_resume_imports_and_renders(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        before_qmd = self.qmd.read_bytes()
        before_assets = self.assets.read_bytes()
        before_checkpoint = self.checkpoint.read_bytes()

        self._run_pause_command("pause")
        self._edit_pptx()
        changed = self._next("pptx_changed")
        self.assertEqual(changed["judgment"], "pptx_changed")
        paused = self._next_type("sync_paused")
        self.assertEqual(paused["judgment"], "pptx_changed")
        self.assertEqual(set(paused["matches"]), {"qmd", "pptx", "assets"})
        self._assert_no_type("sync_paused", 0.35)
        self.assertEqual(self.qmd.read_bytes(), before_qmd)
        self.assertEqual(self.assets.read_bytes(), before_assets)
        self.assertEqual(self.checkpoint.read_bytes(), before_checkpoint)

        self._run_pause_command("resume")
        self.assertFalse(marker.exists())
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        succeeded = self._next_type("sync_succeeded")
        self.assertEqual(succeeded["phase"], "render")
        self._next("in_sync")
        self.assertNotEqual(self.qmd.read_bytes(), before_qmd)
        self._assert_status("in_sync")

    def test_watch_starting_with_pause_marker_emits_paused_for_pending_change(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")

        # Restart the watcher so the marker is present before its first poll.
        if os.name == "nt":
            subprocess.run(
                ["taskkill", "/PID", str(self.process.pid), "/T", "/F"],
                capture_output=True, check=False,
            )
        else:
            self.process.send_signal(getattr(__import__("signal"), "SIGINT"))
        self.process.wait(timeout=3)
        if self.process.stdout:
            self.process.stdout.close()
        self.events = queue.Queue()
        self.process = subprocess.Popen(
            ["node", str(ROOT / "cli" / "slidegen.js"), "watch", str(self.qmd),
             "--interval-ms", "50", "--emit-initial", "--sync"],
            cwd=ROOT, text=True, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, bufsize=1,
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
        )
        self.reader = threading.Thread(target=self._read_events, daemon=True)
        self.reader.start()
        self.assertEqual(self.events.get(timeout=10)["judgment"], "in_sync")

        before_pptx = self.pptx.read_bytes()
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Startup paused slide\n",
            encoding="utf-8",
        )
        self._next("qmd_changed")
        paused = self._next_type("sync_paused")
        self.assertEqual(paused["judgment"], "qmd_changed")
        self._assert_no_type("sync_paused", 0.3)
        self.assertEqual(self.pptx.read_bytes(), before_pptx)

    def test_watch_sync_renders_qmd_change_and_returns_to_in_sync(self):
        before = self.pptx.read_bytes()
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Updated slide\n\nRendered by watch sync.\n",
                            encoding="utf-8")
        started = self._next_type("sync_started")
        self.assertEqual(started["judgment"], "qmd_changed")
        self._next_type("sync_succeeded")
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.1)
        self._next("in_sync")
        self.assertNotEqual(self.pptx.read_bytes(), before)
        self._assert_status("in_sync")
        self._assert_no_type("sync_started", 0.2)

    def test_open_pptx_lock_blocks_once_then_syncs_when_removed(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Locked change\n", encoding="utf-8")
        blocked = self._next_type("sync_blocked")
        self.assertEqual(blocked["reason"], "pptx_open")
        self.assertIn("保存して閉じて", blocked["message"])
        prompt_event = self._next_type("sync_reopen_prompt_requested")
        prompt = json.loads(self.reopen_prompt.read_text(encoding="utf-8"))
        self.assertEqual(prompt["pptxFileName"], "deck.pptx")
        self.assertEqual(prompt_event["pptxFileName"], "deck.pptx")
        self.assertTrue(prompt["requestId"])
        self.assertEqual(prompt_event["requestId"], prompt["requestId"])
        self.assertTrue(prompt["requestedAt"].endswith("Z"))
        datetime.fromisoformat(prompt["requestedAt"].replace("Z", "+00:00"))
        self._assert_no_type("sync_blocked", 0.25)
        self._assert_no_type("sync_reopen_prompt_requested", 0.25)
        lock.unlink()
        self._next_type("sync_started")
        self.assertFalse(self.reopen_prompt.exists())
        self._next_type("sync_succeeded")
        requested = self._next_type("sync_reopen_requested")
        request = json.loads(self.reopen_request.read_text(encoding="utf-8"))
        self.assertEqual(request["pptxFileName"], "deck.pptx")
        self.assertEqual(requested["pptxFileName"], "deck.pptx")
        self.assertTrue(request["requestId"])
        self.assertEqual(requested["requestId"], request["requestId"])
        self.assertTrue(request["requestedAt"].endswith("Z"))
        datetime.fromisoformat(request["requestedAt"].replace("Z", "+00:00"))
        self.assertEqual(requested["requestedAt"], request["requestedAt"])
        self._next("in_sync")
        self._assert_no_type("sync_reopen_requested", 0.3)
        self._assert_status("in_sync")

    def test_blocked_qmd_render_failure_does_not_request_reopen(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self.qmd.write_text("---\ntitle: [broken\n---\n\n## Broken\n", encoding="utf-8")
        blocked = self._next_type("sync_blocked")
        self.assertEqual(blocked["judgment"], "qmd_changed")
        self.assertEqual(blocked["reason"], "pptx_open")
        lock.unlink()
        self._next_type("sync_started")
        self._next_type("sync_failed")
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.3)

    def test_reopen_request_write_failure_does_not_fail_sync(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: reference.pptx\n---\n\n## Locked change\n",
            encoding="utf-8",
        )
        self._next_type("sync_blocked")
        self.reopen_request.mkdir()
        lock.unlink()
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        warning = self._next_type("sync_reopen_request_failed")
        self.assertTrue(warning["reason"])
        self._next("in_sync")
        self._assert_status("in_sync")
        self._assert_no_type("sync_reopen_requested", 0.3)

    def test_reopen_prompt_write_failure_does_not_fail_sync(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: reference.pptx\n---\n\n## Locked change\n",
            encoding="utf-8",
        )
        self.reopen_prompt.mkdir(parents=True)
        self._next_type("sync_blocked")
        warning = self._next_type("sync_reopen_prompt_failed")
        self.assertTrue(warning["reason"])
        self._assert_no_type("sync_reopen_prompt_failed", 0.25)
        self.reopen_prompt.rmdir()
        lock.unlink()
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next_type("sync_reopen_requested")
        self._next("in_sync")
        self._assert_status("in_sync")

    def test_failed_render_is_not_retried_for_same_change_episode(self):
        self.qmd.write_text("---\ntitle: [broken\n---\n\n## Broken\n", encoding="utf-8")
        self._next_type("sync_started")
        failed = self._next_type("sync_failed")
        self.assertIn("status", failed["reason"])
        self._assert_no_type("sync_started", 0.4)
        self.qmd.write_text("---\ntitle: [still broken\n---\n\n## New failure episode\n",
                            encoding="utf-8")
        self._next_type("sync_started")
        self._next_type("sync_failed")

    def test_conflict_does_not_start_sync(self):
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Concurrent QMD edit\n",
            encoding="utf-8",
        )
        self.pptx.write_bytes(self.pptx.read_bytes() + b"external PPTX edit")
        self._next("conflict")
        self._assert_no_type("sync_started", 0.2)
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.1)

    def test_watch_sync_reports_conflict_once_without_mutating_then_resumes_and_rearms(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        pptx_at_start = self.pptx.read_bytes()
        qmd_at_start = self.qmd.read_bytes()
        lock_path = (
            self.project / ".md-slide-tool" / "locks" / "document" /
            json.loads(self.assets.read_text(encoding="utf-8"))["documentId"] / "owner.lock"
        )

        with _atomic_lock(lock_path):
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8") + "\nConcurrent QMD edit.\n",
                encoding="utf-8",
            )
            self._edit_pptx()
        conflict_files = {
            "qmd": self.qmd.read_bytes(),
            "pptx": self.pptx.read_bytes(),
            "assets": self.assets.read_bytes(),
            "checkpoint": self.checkpoint.read_bytes(),
        }
        conflict = self._next_type("sync_conflict")
        self.assertEqual(conflict["judgment"], "conflict")
        self.assertEqual(conflict["changed_sides"], ["qmd", "pptx"])
        self.assertEqual(conflict["matches"], {"qmd": False, "pptx": False, "assets": True})
        self.assertIn("手動で解決してください", conflict["message"])
        self._assert_no_type("sync_paused", 0.2)
        self.assertNotEqual(conflict_files["qmd"], qmd_at_start)
        self.assertNotEqual(conflict_files["pptx"], pptx_at_start)
        self.assertEqual(self.qmd.read_bytes(), conflict_files["qmd"])
        self.assertEqual(self.pptx.read_bytes(), conflict_files["pptx"])
        self.assertEqual(self.assets.read_bytes(), conflict_files["assets"])
        self.assertEqual(self.checkpoint.read_bytes(), conflict_files["checkpoint"])
        self._assert_no_type("sync_conflict", 0.3)
        self._assert_no_type("sync_started", 0.1)

        # Revert PPTX to its checkpoint version. The remaining QMD-only change
        # should return to the normal render path and establish a new checkpoint.
        marker.unlink()
        self.pptx.write_bytes(pptx_at_start)
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self._assert_status("in_sync")
        resolved_checkpoint = self.checkpoint.read_bytes()
        self.assertNotEqual(resolved_checkpoint, conflict_files["checkpoint"])

        with _atomic_lock(lock_path):
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8") + "\nSecond concurrent QMD edit.\n",
                encoding="utf-8",
            )
            self._edit_pptx()
        second_conflict_files = {
            "qmd": self.qmd.read_bytes(),
            "pptx": self.pptx.read_bytes(),
            "assets": self.assets.read_bytes(),
            "checkpoint": self.checkpoint.read_bytes(),
        }
        second_conflict = self._next_type("sync_conflict")
        self.assertEqual(second_conflict["changed_sides"], ["qmd", "pptx"])
        self.assertEqual(second_conflict["matches"], {"qmd": False, "pptx": False, "assets": True})
        self.assertEqual(self.qmd.read_bytes(), second_conflict_files["qmd"])
        self.assertEqual(self.pptx.read_bytes(), second_conflict_files["pptx"])
        self.assertEqual(self.assets.read_bytes(), second_conflict_files["assets"])
        self.assertEqual(self.checkpoint.read_bytes(), second_conflict_files["checkpoint"])
        self._assert_no_type("sync_conflict", 0.3)
        self._assert_no_type("sync_started", 0.1)

    def test_watch_sync_imports_pptx_edits_then_renders_and_returns_to_in_sync(self):
        before_assets = json.loads(self.assets.read_text(encoding="utf-8"))
        self._edit_pptx()
        changed = self._next("pptx_changed")
        self.assertEqual(changed["judgment"], "pptx_changed")
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        self._next_type("sync_succeeded")
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.1)
        self._next("in_sync")
        qmd_text = self.qmd.read_text(encoding="utf-8")
        self.assertIn(r"Edited in PowerPoint\.", qmd_text)
        after_assets = json.loads(self.assets.read_text(encoding="utf-8"))
        self.assertNotEqual(after_assets["elements"], before_assets["elements"])
        self.assertEqual(after_assets["elements"][0]["x"], before_assets["elements"][0]["x"] + 457200)
        self._assert_status("in_sync")

    def test_open_clean_qmd_prompts_before_pptx_import_and_matching_approval_imports(self):
        self._write_vscode_state(dirty=False)
        before_qmd = self.qmd.read_bytes()
        self._edit_pptx()
        changed = self._next("pptx_changed")
        prompt_event = self._next_type("sync_import_prompt_requested")
        self.assertEqual(prompt_event["judgment"], "pptx_changed")
        prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(prompt["requestId"], prompt_event["requestId"])
        self.assertEqual(prompt["pptxFileName"], "deck.pptx")
        self.assertEqual(self.qmd.read_bytes(), before_qmd)
        self._assert_no_type("sync_started", 0.25)

        (self.project / ".md-slide-tool" / "import-approved.json").write_text(json.dumps({
            "pptxFileName": "deck.pptx",
            "promptRequestId": prompt["requestId"],
            "approvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }), encoding="utf-8")
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self.assertFalse((self.project / ".md-slide-tool" / "import-prompt.json").exists())
        self.assertFalse((self.project / ".md-slide-tool" / "import-approved.json").exists())
        self.assertIn(r"Edited in PowerPoint\.", self.qmd.read_text(encoding="utf-8"))

    def test_dirty_qmd_blocks_both_directions_once_and_clean_state_resumes(self):
        state_path = self._write_vscode_state(dirty=True)
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nSaved QMD edit.\n", encoding="utf-8")
        blocked = self._next_type("sync_blocked")
        self.assertEqual(blocked["reason"], "qmd_dirty")
        self.assertEqual(blocked["judgment"], "qmd_changed")
        self._assert_no_type("sync_blocked", 0.25)
        state_path.unlink()
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next("in_sync")

        self._write_vscode_state(dirty=True)
        self._edit_pptx()
        blocked = self._next_type("sync_blocked")
        self.assertEqual(blocked["reason"], "qmd_dirty")
        self.assertEqual(blocked["judgment"], "pptx_changed")
        self._assert_no_type("sync_import_prompt_requested", 0.2)
        self._write_vscode_state(dirty=False)
        prompt = self._next_type("sync_import_prompt_requested")
        approval = self.project / ".md-slide-tool" / "import-approved.json"
        prompt_data = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        approval.write_text(json.dumps({
            "pptxFileName": "deck.pptx",
            "promptRequestId": prompt_data["requestId"],
            "approvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }), encoding="utf-8")
        self.assertEqual(prompt["requestId"], prompt_data["requestId"])
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next("in_sync")

    def test_pause_suppresses_prompt_for_open_clean_qmd(self):
        self._write_vscode_state(dirty=False)
        self._run_pause_command("pause")
        self._edit_pptx()
        self._next_type("sync_paused")
        self._assert_no_type("sync_import_prompt_requested", 0.3)
        self.assertFalse((self.project / ".md-slide-tool" / "import-prompt.json").exists())

    def test_import_prompt_write_failure_holds_import_without_fallback_or_reissue(self):
        self._write_vscode_state(dirty=False)
        prompt_path = self.project / ".md-slide-tool" / "import-prompt.json"
        prompt_path.mkdir(parents=True)
        self._edit_pptx()
        failed = self._next_type("sync_import_prompt_failed")
        self.assertEqual(failed["judgment"], "pptx_changed")
        self.assertTrue(failed["reason"])
        self._assert_no_type("sync_started", 0.3)
        prompt_path.rmdir()
        self._assert_no_type("sync_import_prompt_failed", 0.3)
        self._assert_no_type("sync_import_prompt_requested", 0.1)
        self._assert_no_type("sync_started", 0.3)

    def test_watch_sync_end_to_end_qmd_pptx_conflict_and_pause_resume(self):
        # Initial render and watcher readiness are established by setUp.
        self._assert_status("in_sync")

        # QMD-only change automatically renders and returns the pair to sync.
        before_qmd_render = self.pptx.read_bytes()
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n"
            "## QMD stage\n\nRendered from QMD.\n\n![Original caption](picture.png)\n",
            encoding="utf-8",
        )
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self.assertNotEqual(self.pptx.read_bytes(), before_qmd_render)

        # PPTX-only change imports into QMD/assets, then render closes the loop.
        before_assets = json.loads(self.assets.read_text(encoding="utf-8"))
        self._edit_pptx()
        self._next("pptx_changed")
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self.assertIn(r"Edited in PowerPoint\.", self.qmd.read_text(encoding="utf-8"))
        after_assets = json.loads(self.assets.read_text(encoding="utf-8"))
        self.assertNotEqual(after_assets["elements"], before_assets["elements"])
        synced_pptx = self.pptx.read_bytes()

        # Concurrent saved changes stop at conflict without mutating either side.
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = (
            self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        )
        with _atomic_lock(lock_path):
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8") + "\nConcurrent QMD edit.\n",
                encoding="utf-8",
            )
            self._edit_pptx()
        conflicted = {
            "qmd": self.qmd.read_bytes(),
            "pptx": self.pptx.read_bytes(),
            "assets": self.assets.read_bytes(),
            "checkpoint": self.checkpoint.read_bytes(),
        }
        conflict = self._next_type("sync_conflict")
        self.assertEqual(conflict["judgment"], "conflict")
        self.assertEqual(conflict["changed_sides"], ["qmd", "pptx"])
        self.assertEqual(self.qmd.read_bytes(), conflicted["qmd"])
        self.assertEqual(self.pptx.read_bytes(), conflicted["pptx"])
        self.assertEqual(self.assets.read_bytes(), conflicted["assets"])
        self.assertEqual(self.checkpoint.read_bytes(), conflicted["checkpoint"])
        self._assert_no_type("sync_started", 0.2)

        # Pause, resolve the PPTX side back to its checkpoint, and keep the
        # remaining QMD change untouched until resume triggers the render.
        self._run_pause_command("pause")
        self.pptx.write_bytes(synced_pptx)
        self.qmd.write_text(
            self.qmd.read_text(encoding="utf-8") + "\nEdit while paused.\n",
            encoding="utf-8",
        )
        self._next("qmd_changed")
        paused = self._next_type("sync_paused")
        self.assertEqual(paused["judgment"], "qmd_changed")
        held = {
            "qmd": self.qmd.read_bytes(),
            "pptx": self.pptx.read_bytes(),
            "assets": self.assets.read_bytes(),
            "checkpoint": self.checkpoint.read_bytes(),
        }
        self._assert_no_type("sync_started", 0.25)
        self.assertEqual(self.qmd.read_bytes(), held["qmd"])
        self.assertEqual(self.pptx.read_bytes(), held["pptx"])
        self.assertEqual(self.assets.read_bytes(), held["assets"])
        self.assertEqual(self.checkpoint.read_bytes(), held["checkpoint"])

        self._run_pause_command("resume")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self._assert_status("in_sync")

    def test_pptx_lock_blocks_import_once_then_imports_after_unlock(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._edit_pptx()
        blocked = self._next_type("sync_blocked")
        self.assertEqual(blocked["judgment"], "pptx_changed")
        self.assertEqual(blocked["reason"], "pptx_open")
        self.assertIn("保存して閉じて", blocked["message"])
        self._assert_no_type("sync_reopen_prompt_requested", 0.15)
        self.assertFalse(self.reopen_prompt.exists())
        self._assert_no_type("sync_blocked", 0.25)
        lock.unlink()
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        self._next_type("sync_succeeded")
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.1)
        self._next("in_sync")
        self.assertIn(r"Edited in PowerPoint\.", self.qmd.read_text(encoding="utf-8"))
        self._assert_status("in_sync")

    def test_failed_pptx_import_is_not_retried_for_same_change_episode(self):
        self._edit_pptx(unsupported=True)
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        failed = self._next_type("sync_failed")
        self.assertEqual(failed["phase"], "import")
        self.assertIn("import exited with status", failed["reason"])
        self._assert_no_type("sync_started", 0.4)

    def test_failed_pptx_render_reports_render_phase_without_retry(self):
        self.reference.unlink()
        self._edit_pptx()
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        failed = self._next_type("sync_failed")
        self.assertEqual(failed["phase"], "render")
        self.assertIn("render exited with status", failed["reason"])
        self._assert_no_type("sync_started", 0.4)


if __name__ == "__main__":
    unittest.main()
