import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import time
import unittest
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
                self.process.terminate()
            else:
                self.process.send_signal(getattr(__import__("signal"), "SIGINT"))
            self.process.wait(timeout=3)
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


if __name__ == "__main__":
    unittest.main()
