import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from m3_checkpoint import compare_checkpoint, fingerprint_paths, load_checkpoint
from m3_core import qmd_body_sha256, write_custom_properties
from m3_transaction import FileTransaction
from pptx import Presentation
from m3_entry import (
    atomic_write_json, buffer_diff_episode_matches, consume_buffer_diff_applied,
    create_buffer_diff_record, sync_state_dir,
)


DOCUMENT_ID = "document-123e4567-e89b-42d3-a456-426614174000"


class SyncCheckpointTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.project = Path(self.temp.name)
        self.qmd = self.project / "deck.qmd"
        self.pptx = self.project / "deck.pptx"
        self.assets = self.project / "deck.assets.json"
        self.qmd.write_bytes(b"---\ntitle: Deck\n---\nBody\n")
        self.pptx.write_bytes(b"pptx baseline")
        self.assets.write_bytes(b'{"schemaVersion":2,"documentId":"' + DOCUMENT_ID.encode() + b'"}')
        self.baseline = fingerprint_paths(self.qmd, self.pptx, self.assets)
        self.checkpoint = {
            "documentId": DOCUMENT_ID,
            "schemaVersion": 1,
            "fingerprints": self.baseline,
            "updatedAt": "2026-12-05T00:00:00Z",
            "operation": "render",
        }

    def tearDown(self):
        self.temp.cleanup()

    def current(self):
        return fingerprint_paths(self.qmd, self.pptx, self.assets)

    def test_unchanged_pair_is_in_sync(self):
        result = compare_checkpoint(self.checkpoint, self.current())
        self.assertEqual(result, {
            "status": "in_sync",
            "matches": {"qmd": True, "pptx": True, "assets": True},
        })

    def _buffer_diff_fixture(self):
        qmd = self.project / "deck.qmd"
        assets = self.project / "deck.assets.json"
        qmd.write_text(
            '---\ntitle: Deck\n---\n\n## Slide {slide-id="slide-11111111-1111-4111-8111-111111111111"}\n\nBuffer body.\n',
            encoding="utf-8",
        )
        assets.write_text(json.dumps({"schemaVersion": 2, "documentId": DOCUMENT_ID, "elements": []}),
                          encoding="utf-8")
        candidate = qmd.read_bytes().replace(b"Buffer body.", b"PPTX body.")
        diff = create_buffer_diff_record(
            self.project, qmd, qmd.read_bytes().replace(b"Buffer body.", b"Unsaved body."),
            "2026-12-07T00:00:00Z", "pptx-fingerprint", candidate, assets.read_bytes(), {},
        )
        return qmd, diff

    def test_buffer_diff_uses_unsaved_text_and_consumes_matching_saved_choice(self):
        qmd, diff = self._buffer_diff_fixture()
        self.assertEqual(set(diff), {
            "diffId", "detectedAt", "relativePath", "bufferUpdatedAt", "bufferHash",
            "pptxFingerprint", "slides",
        })
        self.assertIn("Unsaved body.", "\n".join(diff["slides"][0]["qmdText"]))
        self.assertIn("PPTX body.", "\n".join(diff["slides"][0]["pptxText"]))
        state_dir = sync_state_dir(self.project)
        atomic_write_json(state_dir / "buffer-diff.json", diff, "buffer-diff")
        slide = diff["slides"][0]
        atomic_write_json(state_dir / "buffer-diff-applied.json", {
            "diffId": diff["diffId"], "appliedAt": "2026-12-07T00:01:00Z",
            "pptxFingerprint": "pptx-fingerprint", "choices": {slide["slideId"]: "qmd"},
            "decidedTexts": {slide["slideId"]: {"qmdText": slide["qmdText"], "pptxText": slide["pptxText"]}},
        }, "buffer-diff-applied")
        qmd.write_bytes(qmd.read_bytes().replace(b"Buffer body.", b"Unsaved body."))
        episode = consume_buffer_diff_applied(self.project, qmd, "pptx-fingerprint", DOCUMENT_ID)
        self.assertEqual(episode["consumedSlideIds"], [slide["slideId"]])
        self.assertEqual(buffer_diff_episode_matches(
            self.project, qmd, "pptx-fingerprint", DOCUMENT_ID,
        )["matchedChoices"], {slide["slideId"]: "qmd"})

    def test_buffer_episode_is_permanently_retired_after_fingerprint_changes(self):
        qmd, diff = self._buffer_diff_fixture()
        state_dir = sync_state_dir(self.project)
        atomic_write_json(state_dir / "buffer-diff.json", diff, "buffer-diff")
        slide = diff["slides"][0]
        atomic_write_json(state_dir / "buffer-diff-applied.json", {
            "diffId": diff["diffId"], "appliedAt": "2026-12-07T00:01:00Z",
            "pptxFingerprint": "pptx-fingerprint", "choices": {slide["slideId"]: "qmd"},
            "decidedTexts": {slide["slideId"]: {"qmdText": slide["qmdText"], "pptxText": slide["pptxText"]}},
        }, "buffer-diff-applied")
        qmd.write_bytes(qmd.read_bytes().replace(b"Buffer body.", b"Unsaved body."))
        self.assertIsNotNone(consume_buffer_diff_applied(
            self.project, qmd, "pptx-fingerprint", DOCUMENT_ID,
        ))
        episode_path = state_dir / "buffer-diff-episode.json"
        self.assertIsNotNone(buffer_diff_episode_matches(
            self.project, qmd, "pptx-fingerprint", DOCUMENT_ID,
        ))
        self.assertIsNone(buffer_diff_episode_matches(
            self.project, qmd, "changed-fingerprint", DOCUMENT_ID,
        ))
        self.assertFalse(episode_path.exists())
        self.assertIsNone(buffer_diff_episode_matches(
            self.project, qmd, "pptx-fingerprint", DOCUMENT_ID,
        ))

    def test_buffer_diff_edited_after_apply_and_changed_fingerprint_are_not_consumed(self):
        qmd, diff = self._buffer_diff_fixture()
        state_dir = sync_state_dir(self.project)
        atomic_write_json(state_dir / "buffer-diff.json", diff, "buffer-diff")
        slide = diff["slides"][0]
        atomic_write_json(state_dir / "buffer-diff-applied.json", {
            "diffId": diff["diffId"], "appliedAt": "2026-12-07T00:01:00Z",
            "pptxFingerprint": "pptx-fingerprint", "choices": {slide["slideId"]: "qmd"},
            "decidedTexts": {slide["slideId"]: {"qmdText": slide["qmdText"], "pptxText": slide["pptxText"]}},
        }, "buffer-diff-applied")
        qmd.write_bytes(qmd.read_bytes().replace(b"Buffer body.", b"Further user edit."))
        episode = consume_buffer_diff_applied(self.project, qmd, "pptx-fingerprint", DOCUMENT_ID)
        self.assertEqual(episode["consumedSlideIds"], [])
        self.assertIsNone(buffer_diff_episode_matches(self.project, qmd, "another-pptx", DOCUMENT_ID))

    def test_image_or_mixed_row_is_never_consumed_by_text_buffer_apply(self):
        qmd, diff = self._buffer_diff_fixture()
        slide = diff["slides"][0]
        slide["kind"] = "both"
        state_dir = sync_state_dir(self.project)
        atomic_write_json(state_dir / "buffer-diff.json", diff, "buffer-diff")
        atomic_write_json(state_dir / "buffer-diff-applied.json", {
            "diffId": diff["diffId"], "appliedAt": "2026-12-07T00:01:00Z",
            "pptxFingerprint": "pptx-fingerprint", "choices": {slide["slideId"]: "qmd"},
            "decidedTexts": {slide["slideId"]: {"qmdText": slide["qmdText"], "pptxText": slide["pptxText"]}},
        }, "buffer-diff-applied")
        qmd.write_bytes(qmd.read_bytes().replace(b"Buffer body.", b"Unsaved body."))
        episode = consume_buffer_diff_applied(self.project, qmd, "pptx-fingerprint", DOCUMENT_ID)
        self.assertEqual(episode["consumedSlideIds"], [])
        self.assertEqual(buffer_diff_episode_matches(
            self.project, qmd, "pptx-fingerprint", DOCUMENT_ID,
        )["matchedChoices"], {})

    def test_qmd_body_change_is_qmd_changed(self):
        self.qmd.write_bytes(b"---\ntitle: Deck\n---\nEdited body\n")
        result = compare_checkpoint(self.checkpoint, self.current())
        self.assertEqual(result["status"], "qmd_changed")
        self.assertEqual(result["matches"], {"qmd": False, "pptx": True, "assets": True})

    def test_front_matter_only_change_is_qmd_changed(self):
        self.qmd.write_bytes(b"---\ntitle: Updated title\n---\nBody\n")
        result = compare_checkpoint(self.checkpoint, self.current())
        self.assertEqual(result["status"], "qmd_changed")
        self.assertFalse(result["matches"]["qmd"])

    def test_assets_only_change_is_qmd_changed(self):
        self.assets.write_bytes(b'{"schemaVersion":2,"documentId":"' + DOCUMENT_ID.encode() + b'","extra":true}')
        result = compare_checkpoint(self.checkpoint, self.current())
        self.assertEqual(result["status"], "qmd_changed")
        self.assertEqual(result["matches"], {"qmd": True, "pptx": True, "assets": False})

    def test_pptx_only_change_is_pptx_changed(self):
        self.pptx.write_bytes(b"edited pptx")
        result = compare_checkpoint(self.checkpoint, self.current())
        self.assertEqual(result["status"], "pptx_changed")
        self.assertEqual(result["matches"], {"qmd": True, "pptx": False, "assets": True})

    def test_changes_on_both_sides_are_conflict(self):
        self.qmd.write_bytes(b"---\ntitle: Edited\n---\nBody\n")
        self.pptx.write_bytes(b"edited pptx")
        result = compare_checkpoint(self.checkpoint, self.current())
        self.assertEqual(result["status"], "conflict")
        self.assertEqual(result["matches"], {"qmd": False, "pptx": False, "assets": True})

    def test_missing_checkpoint_is_reported_without_creating_one(self):
        result = compare_checkpoint(None, self.current())
        self.assertEqual(result["status"], "no_checkpoint")
        self.assertEqual(result["matches"], {"qmd": False, "pptx": False, "assets": False})
        self.assertIsNone(load_checkpoint(self.project, DOCUMENT_ID))
        checkpoint_dir = self.project / ".md-slide-tool" / "checkpoints"
        self.assertFalse(checkpoint_dir.exists())

    def test_load_checkpoint_reads_document_scoped_json(self):
        checkpoint_dir = self.project / ".md-slide-tool" / "checkpoints"
        checkpoint_dir.mkdir(parents=True)
        expected = checkpoint_dir / f"{DOCUMENT_ID}.json"
        expected.write_text(json.dumps(self.checkpoint), encoding="utf-8")
        self.assertEqual(load_checkpoint(self.project, DOCUMENT_ID), self.checkpoint)


class SyncCheckpointTransactionTests(unittest.TestCase):
    def test_failed_commit_restores_outputs_and_prior_checkpoint(self):
        with tempfile.TemporaryDirectory() as temp:
            project = Path(temp)
            targets = [project / name for name in ("deck.qmd", "deck.pptx", "deck.assets.json")]
            checkpoint = project / ".md-slide-tool" / "checkpoints" / f"{DOCUMENT_ID}.json"
            checkpoint.parent.mkdir(parents=True)
            for index, target in enumerate(targets):
                target.write_bytes(f"old-{index}".encode())
            checkpoint.write_bytes(b'{"fingerprints":{"old":true}}')
            prior = [target.read_bytes() for target in targets] + [checkpoint.read_bytes()]

            tx = FileTransaction(project, DOCUMENT_ID, "checkpoint-failure")
            for index, target in enumerate(targets):
                tx.stage(target, f"new-{index}".encode())
            tx.stage(checkpoint, b'{"fingerprints":{"new":true}}')

            with self.assertRaisesRegex(OSError, "injected commit failure"):
                tx.commit(fail_after=4)

            self.assertEqual([target.read_bytes() for target in targets] + [checkpoint.read_bytes()], prior)


class SyncCheckpointCliTests(unittest.TestCase):
    def test_status_reports_no_checkpoint_without_creating_one(self):
        with tempfile.TemporaryDirectory() as temp:
            project = Path(temp)
            qmd = project / "deck.qmd"
            qmd.write_text("---\ntitle: Deck\n---\n\n## Slide\n", encoding="utf-8")
            pptx = project / "deck.pptx"
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[1])
            presentation.save(pptx)
            write_custom_properties(pptx, {
                "md-slide-tool.managed": "1",
                "md-slide-tool.format-version": "1",
                "md-slide-tool.document-id": DOCUMENT_ID,
                "md-slide-tool.qmd-body-sha256": qmd_body_sha256(qmd.read_bytes()),
            })
            (project / "deck.assets.json").write_text(json.dumps({
                "schemaVersion": 2, "documentId": DOCUMENT_ID, "elements": [],
            }), encoding="utf-8")

            result = subprocess.run(
                ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(qmd)],
                cwd=ROOT, text=True, capture_output=True, check=False,
            )

            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn("Status: no_checkpoint", result.stdout)
            self.assertIn("QMD: NO_CHECKPOINT", result.stdout)
            self.assertIn("PPTX: NO_CHECKPOINT", result.stdout)
            self.assertIn("assets.json: NO_CHECKPOINT", result.stdout)
            self.assertFalse((project / ".md-slide-tool" / "checkpoints").exists())
