import json
import hashlib
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from types import SimpleNamespace
from unittest.mock import patch
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from m3_checkpoint import (checkpoint_bytes, compare_checkpoint, fingerprint_paths, load_checkpoint,
                           baseline_path)
from m3_core import qmd_body_sha256, split_front_matter, write_custom_properties, read_custom_properties
from m3_entry import (
    StableJudgment, _qmd_import_content, preflight_snapshot_import,
    _paragraph_line_runs, _restore_qmd_soft_break_lines,
    read_fresh_vscode_document, normalized_assets_bytes, recheck_conflict_content,
    build_conflict_slides, _merge_conflict_lines, _compose_conflict_choice, atomic_write_json, sync_state_dir,
    retire_stale_buffer_diff_state, validate_conflict_whole_resolution, validate_conflict_resolution,
    apply_qmd_conflict_resolution, apply_conflict_resolution,
)
import m3_content
from m3_content import content_hash_for_files, content_hash_from_bytes, front_matter_hash_from_bytes
from m3_transaction import _atomic_lock
from pptx import Presentation


DOCUMENT_ID = "document-123e4567-e89b-42d3-a456-426614174000"


class StableJudgmentTests(unittest.TestCase):
    def test_m3_text_normalization_drops_image_nodes_and_keeps_neighboring_text(self):
        ast = {"blocks": [
            {"t": "Para", "c": [
                {"t": "Str", "c": "before"},
                {"t": "Image", "c": [["", [], []], [], ["legacy.png", ""]]},
                {"t": "Space"},
                {"t": "Str", "c": "after"},
            ]},
            {"t": "Para", "c": [
                {"t": "Image", "c": [["", [], []], [], ["only.png", ""]]},
            ]},
            {"t": "Para", "c": [{"t": "Link", "c": [
                ["", [], []],
                [{"t": "Image", "c": [["", [], []], [], ["linked.png", ""]]}],
                ["https://example.test", ""],
            ]}]},
        ]}
        self.assertEqual(m3_content._drop_image_nodes(ast), {"blocks": [{
            "t": "Para", "c": [
                {"t": "Str", "c": "before"}, {"t": "Space"}, {"t": "Str", "c": "after"},
            ],
        }]})

    def test_legacy_image_assets_are_ignored_without_reading_missing_files(self):
        with tempfile.TemporaryDirectory() as temp_name:
            project = Path(temp_name)
            qmd = project / "deck.qmd"
            assets = project / "deck.assets.json"
            qmd.write_text("---\ntitle: Deck\n---\n\n## Slide\n\nText.\n", encoding="utf-8")
            assets.write_text(json.dumps({"schemaVersion": 2, "elements": [{
                "type": "image", "slideId": "slide-old", "path": "missing.png",
                "x": 10, "y": 20, "width": 30, "height": 40,
            }]}), encoding="utf-8")

            qmd_bytes, assets_bytes, image_bytes = m3_content.read_content_inputs(qmd, assets)
            self.assertEqual(qmd_bytes, qmd.read_bytes())
            self.assertEqual(image_bytes, {})
            self.assertEqual(json.loads(normalized_assets_bytes(assets_bytes))["elements"], [])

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


class QmdImportContentTests(unittest.TestCase):
    @staticmethod
    def _qmd(body):
        return b"---\ntitle: Deck\n---\n\n" + body.encode("utf-8")

    @staticmethod
    def _slide(slide_id, body):
        return f'## Slide {{slide-id="slide-{slide_id}"}}\n{body}'

    def test_trial_import_restores_equivalent_line_and_preserves_changed_line_per_paragraph(self):
        slide_id = "00000000-0000-0000-0000-000000000001"
        qmd = self._qmd(self._slide(
            slide_id,
            "First source line.\nSecond source line.\n\nStable text.\nAnother source line.\n",
        ))
        candidate = self._qmd(self._slide(
            slide_id,
            "First source line. Second source line.\n\nStable text.\nPPTX changed line.\n",
        ))

        restored = _restore_qmd_soft_break_lines(candidate, qmd)

        self.assertEqual(restored, self._qmd(self._slide(
            slide_id,
            "First source line.\nSecond source line.\n\nStable text.\nPPTX changed line.\n",
        )))

    def test_trial_import_does_not_match_across_structure_or_non_paragraph_lines(self):
        slide_id = "00000000-0000-0000-0000-000000000002"
        source_body = (
            "alpha\n\nbeta\n"
            "gamma\n### Heading\ndelta\n"
            "epsilon\n- list item\nzeta\n"
            "eta\n```text\ninside code\n```\ntheta\n"
            "iota\n![image](image.png)\nkappa\n"
            "lambda\n[link](https://example.test)\nmu\n"
        )
        candidate_body = (
            "alpha beta\n"
            "gamma Heading delta\n"
            "epsilon list item zeta\n"
            "eta inside code theta\n"
            "iota image kappa\n"
            "lambda link mu\n"
        )
        source = self._qmd(self._slide(slide_id, source_body))
        candidate = self._qmd(self._slide(slide_id, candidate_body))

        self.assertEqual(_restore_qmd_soft_break_lines(candidate, source), candidate)

    def test_thematic_break_rows_delimit_paragraph_runs(self):
        for marker in ("---", "***", "___"):
            with self.subTest(marker=marker):
                self.assertEqual(
                    _paragraph_line_runs(["before\n", marker + "\n", "after\n"], 0),
                    [[0], [2]],
                )

    def test_trial_import_restores_a_matching_row_inside_multiline_candidate_paragraph(self):
        slide_id = "00000000-0000-0000-0000-000000000007"
        source = self._qmd(self._slide(
            slide_id,
            "first source row\nsecond source row\nPPTX changed row\n",
        ))
        candidate = self._qmd(self._slide(
            slide_id,
            "first source row second source row\nPPTX changed row\n",
        ))

        restored = _restore_qmd_soft_break_lines(candidate, source)

        self.assertEqual(restored, self._qmd(self._slide(
            slide_id,
            "first source row\nsecond source row\nPPTX changed row\n",
        )))

    def test_trial_import_treats_reference_links_images_and_autolinks_as_boundaries(self):
        slide_id = "00000000-0000-0000-0000-000000000008"
        source = self._qmd(self._slide(
            slide_id,
            "before image\n![alt][pic]\nafter image\n"
            "before link\n[label][ref]\nafter link\n"
            "before linked image\n[![linked alt](image.png)](https://example.test)\nafter linked image\n"
            "before url\n<https://example.test>\nafter url\n"
            "\n[pic]: image.png\n[re