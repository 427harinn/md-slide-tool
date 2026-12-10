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
            "\n[pic]: image.png\n[ref]: https://example.test\n",
        ))
        candidate = self._qmd(self._slide(
            slide_id,
            "before image ![alt][pic] after image\n"
            "before link [label][ref] after link\n"
            "before linked image [![linked alt](image.png)](https://example.test) after linked image\n"
            "before url <https://example.test> after url\n"
            "\n[pic]: image.png\n[ref]: https://example.test\n",
        ))

        self.assertEqual(_restore_qmd_soft_break_lines(candidate, source), candidate)

    def test_trial_import_keeps_unresolved_bracket_text_eligible_but_excludes_shortcut_links(self):
        slide_id = "00000000-0000-0000-0000-000000000009"
        unresolved_source = self._qmd(self._slide(
            slide_id, "before\n[label]\nafter\n",
        ))
        unresolved_candidate = self._qmd(self._slide(
            slide_id, "before [label] after\n",
        ))
        self.assertEqual(
            _restore_qmd_soft_break_lines(unresolved_candidate, unresolved_source),
            self._qmd(self._slide(slide_id, "before\n[label]\nafter\n")),
        )

        linked_source = self._qmd(self._slide(
            slide_id, "before\n[label]\nafter\n\n[label]: https://example.test\n",
        ))
        linked_candidate = self._qmd(self._slide(
            slide_id, "before [label] after\n\n[label]: https://example.test\n",
        ))
        self.assertEqual(_restore_qmd_soft_break_lines(linked_candidate, linked_source),
                         linked_candidate)

    def test_trial_import_uses_document_reference_definitions_outside_the_slide(self):
        first_id = "00000000-0000-0000-0000-000000000010"
        second_id = "00000000-0000-0000-0000-000000000011"
        source = self._qmd(
            self._slide(first_id, "before\n[label]\nafter\n")
            + self._slide(second_id, "[label]: https://example.test\n")
        )
        candidate = self._qmd(
            self._slide(first_id, "before [label] after\n")
            + self._slide(second_id, "[label]: https://example.test\n")
        )

        self.assertEqual(_restore_qmd_soft_break_lines(candidate, source), candidate)

    def test_trial_import_does_not_resolve_reference_definitions_inside_fences(self):
        slide_id = "00000000-0000-0000-0000-000000000012"
        source = self._qmd(self._slide(
            slide_id,
            "before\n[label]\nafter\n\n```markdown\n[label]: https://example.test\n```\n",
        ))
        candidate = self._qmd(self._slide(
            slide_id,
            "before [label] after\n\n```markdown\n[label]: https://example.test\n```\n",
        ))

        self.assertEqual(_restore_qmd_soft_break_lines(candidate, source), self._qmd(self._slide(
            slide_id,
            "before\n[label]\nafter\n\n```markdown\n[label]: https://example.test\n```\n",
        )))

    def test_trial_import_does_not_restore_hard_breaks(self):
        slide_id = "00000000-0000-0000-0000-000000000003"
        for source_body in ("one  \ntwo\n", "one\\\ntwo\n"):
            with self.subTest(source_body=source_body):
                source = self._qmd(self._slide(slide_id, source_body))
                candidate = self._qmd(self._slide(slide_id, "one two\n"))
                self.assertEqual(_restore_qmd_soft_break_lines(candidate, source), candidate)

    def test_trial_import_greedily_uses_longest_run_without_reusing_source_lines(self):
        slide_id = "00000000-0000-0000-0000-000000000004"
        source = self._qmd(self._slide(
            slide_id,
            "alpha\nbeta\ngamma\n\nalpha\nbeta\n",
        ))
        candidate = self._qmd(self._slide(
            slide_id,
            "alpha beta gamma\nalpha beta\nalpha beta\n",
        ))

        restored = _restore_qmd_soft_break_lines(candidate, source)

        self.assertEqual(restored, self._qmd(self._slide(
            slide_id,
            "alpha\nbeta\ngamma\nalpha\nbeta\nalpha beta\n",
        )))

    def test_trial_import_only_matches_body_in_slides_with_same_id(self):
        qmd = self._qmd(
            self._slide("00000000-0000-0000-0000-000000000005", "source\nlines\n")
            + self._slide("00000000-0000-0000-0000-000000000006", "other\nsource\n")
        )
        candidate = self._qmd(
            self._slide("00000000-0000-0000-0000-000000000005", "source lines\n")
            + self._slide("00000000-0000-0000-0000-000000000099", "other source\n")
        )

        restored = _restore_qmd_soft_break_lines(candidate, qmd)

        self.assertEqual(restored, self._qmd(
            self._slide("00000000-0000-0000-0000-000000000005", "source\nlines\n")
            + self._slide("00000000-0000-0000-0000-000000000099", "other source\n")
        ))

    def test_import_equivalence_does_not_erase_inline_code_differences(self):
        source = self._qmd("Literal code: `value.`\n")
        changed = self._qmd("Literal code: `value\\.`\n")
        self.assertNotEqual(_qmd_import_content(source), _qmd_import_content(changed))

    def test_import_equivalence_keeps_emphasis_distinct_from_escaped_literal(self):
        emphasized = self._qmd("This is *word*.\n")
        literal = self._qmd("This is \\*word\\*.\n")
        self.assertNotEqual(_qmd_import_content(emphasized), _qmd_import_content(literal))

    def test_import_equivalence_does_not_rewrite_image_like_fenced_code(self):
        source = self._qmd('```text\n![alt](image.png) {element-id="one"}\n```\n')
        changed = self._qmd('```text\n![alt](image.png){element-id="one"}\n```\n')
        self.assertNotEqual(_qmd_import_content(source), _qmd_import_content(changed))

    def test_import_equivalence_does_not_normalize_image_like_raw_html(self):
        source = self._qmd('<pre>\n![alt](image.png) {element-id="one"}\n</pre>\n')
        changed = self._qmd('<pre>\n![alt](image.png){element-id="one"}\n</pre>\n')
        self.assertNotEqual(_qmd_import_content(source), _qmd_import_content(changed))

    def test_import_equivalence_preserves_blank_lines_inside_fenced_code(self):
        source = self._qmd("```text\nfirst\n\n\nsecond\n```\n")
        changed = self._qmd("```text\nfirst\n\nsecond\n```\n")
        self.assertNotEqual(_qmd_import_content(source), _qmd_import_content(changed))

    def test_content_hash_collapses_softbreaks_but_preserves_linebreaks_and_structure(self):
        assets = b'{"elements":[]}'

        def ast_for(body):
            if body == b"soft\nline\n":
                blocks = [{"t": "Para", "c": [
                    {"t": "Str", "c": "soft"}, {"t": "SoftBreak"},
                    {"t": "Str", "c": "line"},
                ]}]
            elif body == b"soft line\n":
                blocks = [{"t": "Para", "c": [
                    {"t": "Str", "c": "soft"}, {"t": "Space"},
                    {"t": "Str", "c": "line"},
                ]}]
            elif body == b"hard\nline\n":
                blocks = [{"t": "Para", "c": [
                    {"t": "Str", "c": "hard"}, {"t": "LineBreak"},
                    {"t": "Str", "c": "line"},
                ]}]
            elif body == b"hard line\n":
                blocks = [{"t": "Para", "c": [
                    {"t": "Str", "c": "hard"}, {"t": "Space"},
                    {"t": "Str", "c": "line"},
                ]}]
            elif body == b"- list\n":
                blocks = [{"t": "BulletList", "c": [[{"t": "Plain", "c": [
                    {"t": "Str", "c": "list"},
                ]}]]}]
            elif body == b"heading\nline\n":
                blocks = [{"t": "Header", "c": [2, ["", [], []], [
                    {"t": "Str", "c": "heading"}, {"t": "SoftBreak"},
                    {"t": "Str", "c": "line"},
                ]]}]
            elif body == b"heading line\n":
                blocks = [{"t": "Header", "c": [2, ["", [], []], [
                    {"t": "Str", "c": "heading"}, {"t": "Space"},
                    {"t": "Str", "c": "line"},
                ]]}]
            else:
                blocks = [{"t": "Para", "c": [{"t": "Str", "c": "list"}]}]
            return {"pandoc-api-version": [1, 23], "meta": {}, "blocks": blocks}

        def parse_qmd(*_args, input, **_kwargs):
            return SimpleNamespace(returncode=0, stderr=b"",
                                   stdout=json.dumps(ast_for(input)).encode())

        with patch("m3_content.shutil.which", return_value="pandoc"), \
                patch("m3_content.subprocess.run", side_effect=parse_qmd):
            def digest(body):
                return m3_content.content_hash_from_bytes(
                    b"---\ntitle: Deck\n---\n" + body, assets, {},
                )

            self.assertEqual(digest(b"soft\nline\n"), digest(b"soft line\n"))
            self.assertNotEqual(digest(b"hard\nline\n"), digest(b"hard line\n"))
            self.assertNotEqual(digest(b"- list\n"), digest(b"list\n"))
            self.assertNotEqual(digest(b"heading\nline\n"), digest(b"heading line\n"))


class ConflictDiffTests(unittest.TestCase):
    def test_whole_conflict_resolution_requires_no_selectable_slides(self):
        resolution = {
            "conflictId": "conflict-1",
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "source": "qmd",
        }
        with self.assertRaisesRegex(ValueError, "requires an unavailable slide diff"):
            validate_conflict_whole_resolution(
                {"conflictId": "conflict-1", "slides": [{"slideId": "slide-1"}]}, resolution,
            )
        validate_conflict_whole_resolution({"conflictId": "conflict-1", "slides": []}, resolution)

    def test_whole_resolution_rechecks_stored_slides_without_external_tools(self):
        conflict_id = "conflict-locked-recheck"
        resolution = {
            "conflictId": conflict_id,
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "source": "qmd",
        }
        stored_conflict = {
            "conflictId": conflict_id,
            "slides": [{"slideId": "slide-1"}],
        }
        with tempfile.TemporaryDirectory() as temp_dir:
            project = Path(temp_dir)
            state_dir = project / ".md-slide-tool"
            state_dir.mkdir()
            conflict_path = state_dir / "conflict.json"
            resolution_path = state_dir / "conflict-whole-resolution.json"
            conflict_path.write_text(json.dumps(stored_conflict), encoding="utf-8")
            resolution_path.write_text(json.dumps(resolution), encoding="utf-8")
            conflict_before = conflict_path.read_bytes()
            resolution_before = resolution_path.read_bytes()

            with patch("m3_entry.read_content_inputs", return_value=(b"qmd", b"assets", {})), \
                    patch("m3_entry.checkpoint_content_hashes_or_legacy", return_value=("hash", "front")):
                accepted = apply_qmd_conflict_resolution(
                    project, project / "deck.qmd", project / "deck.pptx",
                    project / "deck.assets.json", DOCUMENT_ID,
                    {"conflictId": conflict_id, "slides": []}, resolution, {}, False,
                )

            self.assertFalse(accepted)
            self.assertEqual(conflict_path.read_bytes(), conflict_before)
            self.assertEqual(resolution_path.read_bytes(), resolution_before)
            self.assertTrue(json.loads(conflict_path.read_text(encoding="utf-8"))["slides"])

    def test_slide_diff_ignores_softbreak_only_text_difference(self):
        slide_id = "slide-11111111-1111-4111-8111-111111111111"
        qmd = (f"---\ntitle: Deck\n---\n\n## Same {{slide-id=\"{slide_id}\"}}\n\n"
               "first\nsecond\n").encode()
        pptx = (f"---\ntitle: Deck\n---\n\n## Same {{slide-id=\"{slide_id}\"}}\n\n"
                "first second\n").encode()
        assets = b'{"elements":[]}'
        hard_break = (f"---\ntitle: Deck\n---\n\n## Same {{slide-id=\"{slide_id}\"}}\n\n"
                      "first  \nsecond\n").encode()
        self.assertTrue(build_conflict_slides(hard_break, pptx, assets, assets, {}, {}))

        list_text = (f"---\ntitle: Deck\n---\n\n## Same {{slide-id=\"{slide_id}\"}}\n\n"
                     "- first\n- second\n").encode()
        self.assertTrue(build_conflict_slides(list_text, pptx, assets, assets, {}, {}))

        fenced_lines = (f"---\ntitle: Deck\n---\n\n## Same {{slide-id=\"{slide_id}\"}}\n\n"
                        "```text\nfirst\nsecond\n```\n").encode()
        fenced_joined = (f"---\ntitle: Deck\n---\n\n## Same {{slide-id=\"{slide_id}\"}}\n\n"
                         "```text\nfirst second\n```\n").encode()

        def parse_qmd(*_args, input, **_kwargs):
            source = input.decode("utf-8")
            blocks = []
            content = source
            if content.startswith("```text"):
                blocks.append({"t": "CodeBlock", "c": [["", [], []],
                    content.removeprefix("```text\n").removesuffix("\n```\n")
                ]})
            elif content.startswith("- "):
                blocks.append({"t": "BulletList", "c": [[{"t": "Plain", "c": [
                    {"t": "Str", "c": "first"},
                ]}], [{"t": "Plain", "c": [{"t": "Str", "c": "second"}]}]]})
            else:
                if "\n" in content.strip():
                    left, right = content.strip().split("\n", 1)
                    separator = "LineBreak" if left.endswith("  ") else "SoftBreak"
                elif " " in content.strip():
                    left, right = content.strip().split(" ", 1)
                    separator = "Space"
                else:
                    left, right, separator = content.strip(), None, "Space"
                inlines = [{"t": "Str", "c": left.rstrip()}]
                if right is not None:
                    inlines.extend([{"t": separator}, {"t": "Str", "c": right.strip()}])
                blocks.append({"t": "Para", "c": inlines})
            return SimpleNamespace(returncode=0, stderr=b"", stdout=json.dumps({
                "pandoc-api-version": [1, 23], "meta": {}, "blocks": blocks,
            }).encode())

        with patch("m3_content.shutil.which", return_value="pandoc"), \
                patch("m3_content.subprocess.run", side_effect=parse_qmd):
            self.assertEqual(build_conflict_slides(qmd, pptx, assets, assets, {}, {}), [])
            self.assertTrue(build_conflict_slides(hard_break, pptx, assets, assets, {}, {}))
            self.assertTrue(build_conflict_slides(list_text, pptx, assets, assets, {}, {}))
            self.assertTrue(build_conflict_slides(
                fenced_lines, fenced_joined, assets, assets, {}, {},
            ))

    def test_slide_diff_includes_text_and_one_sided_slides_but_ignores_images(self):
        sid_text = "slide-11111111-1111-4111-8111-111111111111"
        sid_image = "slide-22222222-2222-4222-8222-222222222222"
        sid_qmd = "slide-33333333-3333-4333-8333-333333333333"
        sid_pptx = "slide-44444444-4444-4444-8444-444444444444"
        qmd = (
            "---\ntitle: Deck\n---\n\n"
            f"## Text {{slide-id=\"{sid_text}\"}}\n\nQMD words.\n\n"
            f"## Image {{slide-id=\"{sid_image}\"}}\n\n![Same](qmd.png){{element-id=\"element-1\"}}\n\n"
            f"## Only QMD {{slide-id=\"{sid_qmd}\"}}\n\nQMD-only slide.\n"
        ).encode()
        pptx = (
            "---\ntitle: Deck\n---\n\n"
            f"## Text {{slide-id=\"{sid_text}\"}}\n\nPPTX words.\n\n"
            f"## Image {{slide-id=\"{sid_image}\"}}\n\n![Same](pptx.png){{element-id=\"element-1\"}}\n\n"
            f"## Only PPTX {{slide-id=\"{sid_pptx}\"}}\n\nPPTX-only slide.\n"
        ).encode()
        q_assets = json.dumps({"elements": [{"slideId": sid_image, "elementId": "element-1",
            "type": "image", "path": "qmd.png", "x": 0, "y": 0, "width": 10, "height": 10}]}).encode()
        p_assets = json.dumps({"elements": [{"slideId": sid_image, "elementId": "element-1",
            "type": "image", "path": "pptx.png", "x": 100, "y": 0, "width": 10, "height": 10}]}).encode()
        slides = build_conflict_slides(qmd, pptx, q_assets, p_assets,
                                       {"qmd.png": b"one"}, {"pptx.png": b"two"})
        by_id = {slide["slideId"]: slide for slide in slides}
        self.assertEqual(set(by_id), {sid_text, sid_qmd, sid_pptx})
        self.assertEqual(by_id[sid_text]["kind"], "text")
        self.assertIn("QMD words.", by_id[sid_text]["qmdText"])
        self.assertIn("PPTX words.", by_id[sid_text]["pptxText"])
        self.assertEqual(by_id[sid_qmd]["pptxText"], [])
        self.assertEqual(by_id[sid_pptx]["qmdText"], [])

    def test_three_way_merge_rules(self):
        self.assertEqual(_merge_conflict_lines(["a", "b"], ["a", "Q", "b"], ["a", "b"]),
                         ["a", "Q", "b"])
        self.assertEqual(_merge_conflict_lines(["a", "b"], ["a", "b"], ["a", "P", "b"]),
                         ["a", "P", "b"])
        self.assertEqual(_merge_conflict_lines(["a", "b"], ["a", "Q", "b"], ["a", "Q", "b"]),
                         ["a", "Q", "b"])
        self.assertEqual(_merge_conflict_lines(["a", "b", "c"], ["A", "b", "c"], ["a", "b", "C"]),
                         ["A", "b", "C"])
        self.assertEqual(_merge_conflict_lines(["a", "b"], ["Q"], ["P"]),
                         ["<<<<<<< QMD", "Q", "=======", "P", ">>>>>>> PPTX"])
        self.assertEqual(_merge_conflict_lines(["a", "b"], ["a", "Q", "b"], ["a", "P", "b"]),
                         ["a", "Q", "P", "b"])
        self.assertEqual(_merge_conflict_lines(["## Old", "body"], ["## New", "body"], ["## Old", "body"]),
                         ["## New", "body"])

    def test_conflict_merge_falls_back_to_qmd_without_baseline(self):
        sid = "slide-11111111-1111-4111-8111-111111111111"
        qmd = f'---\ntitle: Deck\n---\n\n## Heading {{slide-id="{sid}"}}\n\nQMD body.\n'.encode()
        pptx = f'---\ntitle: Deck\n---\n\n## Heading {{slide-id="{sid}"}}\n\nPPTX body.\n'.encode()
        assets = json.dumps({"elements": []}).encode()
        slide = build_conflict_slides(qmd, pptx, assets, assets, {}, {})[0]
        self.assertEqual(slide["mergedText"], "## Heading\n\nQMD body.")

    def test_conflict_merge_falls_back_to_qmd_when_baseline_lacks_slide(self):
        sid = "slide-11111111-1111-4111-8111-111111111111"
        qmd = f'---\ntitle: Deck\n---\n\n## Heading {{slide-id="{sid}"}}\n\nQMD body.\n'.encode()
        pptx = f'---\ntitle: Deck\n---\n\n## Heading {{slide-id="{sid}"}}\n\nPPTX body.\n'.encode()
        baseline = b'---\ntitle: Deck\n---\n\n## Other {slide-id="slide-22222222-2222-4222-8222-222222222222"}\n\nAncestor.\n'
        assets = json.dumps({"elements": []}).encode()
        slide = build_conflict_slides(qmd, pptx, assets, assets, {}, {}, DOCUMENT_ID, baseline)[0]
        self.assertEqual(slide["mergedText"], "\n".join(slide["qmdText"]))

    def test_resolution_composes_selected_qmd_and_pptx_sections_and_assets(self):
        qid = "slide-11111111-1111-4111-8111-111111111111"
        pid = "slide-22222222-2222-4222-8222-222222222222"
        qmd = f"---\ntitle: Deck\n---\n\n## First {{slide-id=\"{qid}\"}}\n\nQMD first.\n".encode()
        pptx = f"---\ntitle: Deck\n---\n\n## First {{slide-id=\"{qid}\"}}\n\nPPTX first.\n\n## New {{slide-id=\"{pid}\"}}\n\nPPTX new.\n".encode()
        q_assets = json.dumps({"schemaVersion": 2, "documentId": DOCUMENT_ID, "elements": []}).encode()
        p_assets = q_assets
        composed, _assets, _images = _compose_conflict_choice(
            qmd, pptx, q_assets, p_assets, {}, {}, {qid: "pptx", pid: "pptx"},
        )
        self.assertIn(b"PPTX first.", composed)
        self.assertIn(b"PPTX new.", composed)  # unchanged slides default to QMD if present; new slides are carried from PPTX.

    def test_merged_resolution_replaces_slide_body_and_rejects_invalid_payloads(self):
        sid = "slide-11111111-1111-4111-8111-111111111111"
        qmd = f'---\ntitle: Deck\n---\n\n## Old {{slide-id="{sid}"}}\n\nQMD body.\n'.encode()
        pptx = f'---\ntitle: Deck\n---\n\n## Old {{slide-id="{sid}"}}\n\nPPTX body.\n'.encode()
        qmd_assets = json.dumps({"schemaVersion": 2, "documentId": DOCUMENT_ID, "elements": [
            {"slideId": sid, "elementId": "element-qmd", "type": "image", "path": "qmd.png",
             "x": 0, "y": 0, "width": 10, "height": 10},
        ]}).encode()
        pptx_assets = json.dumps({"schemaVersion": 2, "documentId": DOCUMENT_ID, "elements": [
            {"slideId": sid, "elementId": "element-pptx", "type": "image", "path": "pptx.png",
             "x": 1, "y": 1, "width": 10, "height": 10},
        ]}).encode()
        merged = f'## Edited title\nEdited body.\n'
        composed, _assets, _images = _compose_conflict_choice(
            qmd, pptx, qmd_assets, pptx_assets, {"qmd.png": b"qmd-image"},
            {"pptx.png": b"pptx-image"}, {sid: "merged"}, DOCUMENT_ID, {sid: merged},
        )
        self.assertIn(f'## Edited title {{slide-id="{sid}"}}'.encode(), composed)
        self.assertIn(b"Edited body.", composed)
        self.assertNotIn(b"PPTX body.", composed)
        selected_assets = json.loads(_assets.decode("utf-8"))
        self.assertEqual(selected_assets["elements"], [])
        self.assertEqual(_images, {})

        conflict = {"conflictId": "episode", "slides": [{"slideId": sid}]}
        def resolution(choices, merged_texts_marker=True):
            value = {"conflictId": "episode", "resolvedAt": "2026-12-07T00:00:00Z", "choices": choices}
            if merged_texts_marker is not True:
                value["mergedTexts"] = merged_texts_marker
            return value
        with self.assertRaisesRegex(ValueError, "mergedTexts"):
            validate_conflict_resolution(conflict, resolution({sid: "merged"}))
        with self.assertRaisesRegex(ValueError, "mergedTexts"):
            validate_conflict_resolution(conflict, resolution({sid: "merged"}, {sid: merged, "extra": "x"}))
        with self.assertRaisesRegex(ValueError, "markers"):
            validate_conflict_resolution(conflict, resolution({sid: "merged"}, {sid: "## H\n<<<<<<< QMD"}))

    def test_locked_resolution_rechecks_merged_text_content(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            project = Path(temp_dir)
            qmd_path = project / "deck.qmd"
            pptx_path = project / "deck.pptx"
            assets_path = project / "deck.assets.json"
            sid = "slide-11111111-1111-4111-8111-111111111111"
            qmd_path.write_bytes(f'---\ntitle: Deck\n---\n\n## Heading {{slide-id="{sid}"}}\n\nQMD.\n'.encode())
            pptx_path.write_bytes(b"pptx-state")
            assets_bytes = json.dumps({"schemaVersion": 2, "documentId": DOCUMENT_ID,
                                       "elements": []}).encode()
            assets_path.write_bytes(assets_bytes)
            conflict = {"conflictId": "episode", "slides": [{"slideId": sid}]}
            requested = {"conflictId": "episode", "resolvedAt": "2026-12-07T00:00:00Z",
                         "choices": {sid: "merged"}, "mergedTexts": {sid: "## Heading\nRequested."}}
            persisted = {**requested, "mergedTexts": {sid: "## Heading\nChanged after parse."}}
            state = project / ".md-slide-tool"
            state.mkdir()
            (state / "conflict.json").write_text(json.dumps(conflict), encoding="utf-8")
            (state / "conflict-resolution.json").write_text(json.dumps(persisted), encoding="utf-8")
            before = tuple(path.read_bytes() for path in (qmd_path, pptx_path, assets_path))
            applied = apply_conflict_resolution(
                project, qmd_path, pptx_path, assets_path, DOCUMENT_ID, conflict, requested,
                (qmd_path.read_bytes(), assets_bytes, {}), fingerprint_paths(qmd_path, pptx_path, assets_path),
                False,
            )
            self.assertFalse(applied)
            self.assertEqual(tuple(path.read_bytes() for path in (qmd_path, pptx_path, assets_path)), before)
            self.assertTrue((state / "conflict.json").is_file())


class BufferDiffStateTests(unittest.TestCase):
    def test_stale_episode_retires_episode_applied_and_diff_together(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            project = Path(temp_dir)
            state_dir = sync_state_dir(project)
            for name in ("buffer-diff-episode.json", "buffer-diff-applied.json", "buffer-diff.json"):
                atomic_write_json(state_dir / name, {"pptxFingerprint": "old-fingerprint"}, "test")

            self.assertTrue(retire_stale_buffer_diff_state(project, "new-fingerprint"))
            self.assertFalse((state_dir / "buffer-diff-episode.json").exists())
            self.assertFalse((state_dir / "buffer-diff-applied.json").exists())
            self.assertFalse((state_dir / "buffer-diff.json").exists())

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


RENDER_INTEGRATION_AVAILABLE = (
    shutil.which("quarto") and shutil.which("bash") and shutil.which("pandoc")
)


@unittest.skipUnless(RENDER_INTEGRATION_AVAILABLE,
                     "real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)")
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
        self.status_events = self.project / ".md-slide-tool" / "status-events.jsonl"
        from PIL import Image
        Image.new("RGB", (320, 180), "navy").save(self.image)
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: reference.pptx\n---\n\n## Slide\n",
            encoding="utf-8",
        )
        self.qmd.write_text(
            self.qmd.read_text(encoding="utf-8")
            + ("\nOriginal\nbody: [literal] (text), with punctuation!\n\n"
               if self._testMethodName == "test_softbreak_roundtrip_stays_in_sync_and_real_edit_is_detected"
               else "\nOriginal\nsoftbreak lines remain\n\nQMD original\n\nPPTX original\n\n"
               if self._testMethodName in {
                   "test_watch_sync_imports_pptx_edit_preserving_qmd_softbreak",
                   "test_conflict_pptx_resolution_preserves_qmd_softbreak_and_pptx_edit",
                   "test_merged_conflict_proposal_keeps_restored_pptx_softbreaks",
                   "test_buffer_diff_candidate_preserves_qmd_softbreaks",
               }
               else "\nOriginal body: [literal] (text), with punctuation!\n\n")
            + "![Original caption: (literal), yes!](picture.png)\n",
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
        self.baseline = baseline_path(self.project, document_id)
        self.assertEqual(self.baseline.read_bytes(), self.qmd.read_bytes())
        checkpoint_record = json.loads(self.checkpoint.read_text(encoding="utf-8"))
        self.assertRegex(checkpoint_record["contentHash"], r"^[0-9a-f]{64}$")
        self.assertRegex(checkpoint_record["frontMatterHash"], r"^[0-9a-f]{64}$")
        if self._testMethodName == "test_startup_qmd_change_auto_opens_after_successful_render":
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8") + "\nChanged while watcher was stopped.\n",
                encoding="utf-8",
            )
        self.events = queue.Queue()
        self.event_history = []
        watch_env = None
        if self._testMethodName == "test_snapshot_checkpoint_hash_failure_writes_legacy_checkpoint":
            fake_bin = self.project / "fake-bin"
            fake_bin.mkdir()
            fake_pandoc = fake_bin / "pandoc"
            call_count = fake_bin / "pandoc-call-count"
            fake_pandoc.write_text(
                "#!/bin/sh\n"
                f"count_file='{call_count}'\n"
                "count=0\n"
                "if [ -f \"$count_file\" ]; then count=$(cat \"$count_file\"); fi\n"
                "count=$((count + 1))\n"
                "echo \"$count\" > \"$count_file\"\n"
                "if [ \"$count\" -ge 4 ]; then exit 1; fi\n"
                "exec /usr/bin/pandoc \"$@\"\n",
                encoding="utf-8",
            )
            fake_pandoc.chmod(0o755)
            self.fake_pandoc = fake_pandoc
            watch_env = os.environ.copy()
            watch_env["PATH"] = str(fake_bin) + os.pathsep + watch_env.get("PATH", "")
        self.process = subprocess.Popen(
            ["node", str(ROOT / "cli" / "slidegen.js"), "watch", str(self.qmd),
             "--interval-ms", "50", "--emit-initial", "--sync"],
            cwd=ROOT, text=True, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, bufsize=1,
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
            env=watch_env,
        )
        self.reader = threading.Thread(target=self._read_events, daemon=True)
        self.reader.start()
        expected_initial = (
            "qmd_changed"
            if self._testMethodName == "test_startup_qmd_change_auto_opens_after_successful_render"
            else "in_sync"
        )
        self.assertEqual(self.events.get(timeout=10)["judgment"], expected_initial)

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
            event = json.loads(line)
            self.event_history.append(event)
            self.events.put(event)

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
        try:
            event = self.events.get(timeout=timeout)
        except queue.Empty:
            self.fail(f"timed out waiting for {judgment}; recent events={self.event_history[-12:]}")
        self.assertEqual(event.get("judgment"), judgment, event)
        return event

    def _next_type(self, event_type, timeout=30):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            try:
                event = self.events.get(timeout=max(0.1, deadline - time.monotonic()))
            except queue.Empty:
                self.fail(f"timed out waiting for {event_type}; recent events={self.event_history[-12:]}")
            if event.get("type") == event_type:
                return event
            if event.get("type") in ("sync_started", "sync_succeeded", "sync_failed"):
                self.fail(f"expected {event_type}, received {event}")
        self.fail(f"timed out waiting for {event_type}; recent events={self.event_history[-12:]}")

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

    def _save_pptx_body(self, text, *, unbulleted=False):
        script = """
from pptx import Presentation
import sys
path, text, unbulleted = sys.argv[1:]
prs = Presentation(path)
body = next(shape for slide in prs.slides for shape in slide.shapes
            if shape.is_placeholder and int(shape.placeholder_format.type) == 7)
body.text = text
if unbulleted == "1":
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls
    for paragraph in body.text_frame.paragraphs:
        paragraph._p.get_or_add_pPr().append(parse_xml(f"<a:buNone {nsdecls('a')}/>"))
prs.save(path)
"""
        result = subprocess.run(
            [sys.executable, "-c", script, str(self.pptx), text, "1" if unbulleted else "0"],
            text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)

    def _replace_pptx_picture_bytes(self, color):
        from PIL import Image
        replacement = self.project / "replacement.png"
        Image.new("RGB", (320, 180), color).save(replacement)
        replacement_bytes = replacement.read_bytes()
        script = """
from pptx import Presentation
import sys
path, replacement = sys.argv[1:]
prs = Presentation(path)
picture = next(shape for slide in prs.slides for shape in slide.shapes if shape.shape_type == 13)
image_part, rid = picture.part.get_or_add_image_part(replacement)
picture._pic.blipFill.blip.rEmbed = rid
prs.save(path)
"""
        result = subprocess.run(
            [sys.executable, "-c", script, str(self.pptx), str(replacement)],
            text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        return replacement_bytes

    def _rewrite_pptx_bytes_without_content_change(self):
        rewritten = self.project / "rewritten.pptx"
        with zipfile.ZipFile(self.pptx, "r") as source, zipfile.ZipFile(
                rewritten, "w", compression=zipfile.ZIP_STORED) as target:
            for member in source.infolist():
                target.writestr(member.filename, source.read(member.filename))
        self.pptx.write_bytes(rewritten.read_bytes())

    def _issue_import_approval(self, prompt):
        (self.project / ".md-slide-tool" / "import-approved.json").write_text(json.dumps({
            "pptxFileName": "deck.pptx",
            "promptRequestId": prompt["requestId"],
            "approvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }), encoding="utf-8")

    def _assert_status(self, expected):
        result = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn(f"Status: {expected}", result.stdout)

    def _status_event_messages(self):
        if not self.status_events.exists() or not self.status_events.is_file():
            return []
        return [json.loads(line)["message"] for line in self.status_events.read_text(
            encoding="utf-8",
        ).splitlines() if line]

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
        self.assertTrue(self._next_type("sync_reopen_requested")["autoOpen"])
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

    def test_watch_sync_auto_opens_successful_qmd_render(self):
        before = self.pptx.read_bytes()
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Updated slide\n\nRendered by watch sync.\n",
                            encoding="utf-8")
        started = self._next_type("sync_started")
        self.assertEqual(started["judgment"], "qmd_changed")
        self._next_type("sync_succeeded")
        requested = self._next_type("sync_reopen_requested")
        request = json.loads(self.reopen_request.read_text(encoding="utf-8"))
        self.assertTrue(request["autoOpen"])
        self.assertTrue(requested["autoOpen"])
        self.assertEqual(request["pptxFileName"], "deck.pptx")
        self._next("in_sync")
        self.assertEqual(self._status_event_messages(), [
            "ビルド開始", "PowerPoint を開く要求", "ビルド完了",
        ])
        self.assertNotEqual(self.pptx.read_bytes(), before)
        self._assert_status("in_sync")
        self._assert_no_type("sync_started", 0.2)

    def test_startup_qmd_change_auto_opens_after_successful_render(self):
        self.assertEqual(self._next_type("sync_started")["judgment"], "qmd_changed")
        self._next_type("sync_succeeded")
        requested = self._next_type("sync_reopen_requested")
        request = json.loads(self.reopen_request.read_text(encoding="utf-8"))
        self.assertTrue(request["autoOpen"])
        self.assertTrue(requested["autoOpen"])
        self.assertEqual(requested["requestId"], request["requestId"])
        self.assertEqual(request["pptxFileName"], "deck.pptx")
        self._next("in_sync")
        self.assertEqual(self._status_event_messages(), [
            "ビルド開始", "PowerPoint を開く要求", "ビルド完了",
        ])
        self._assert_no_type("sync_reopen_requested", 0.2)

    def test_status_event_write_failure_does_not_stop_watch_sync(self):
        self.status_events.mkdir()
        self.qmd.write_text(
            self.qmd.read_text(encoding="utf-8") + "\nEvent log unavailable.\n",
            encoding="utf-8",
        )
        self.assertEqual(self._next_type("sync_started")["judgment"], "qmd_changed")
        self._next_type("sync_succeeded")
        self._next_type("sync_reopen_requested")
        self._next("in_sync")
        self._assert_status("in_sync")

    def test_softbreak_roundtrip_stays_in_sync_and_real_edit_is_detected(self):
        original_text = "Original\nbody: [literal] (text), with punctuation!"
        marker = self.project / ".md-slide-tool" / "sync-paused"
        source = self.qmd.read_text(encoding="utf-8")
        self.assertIn(original_text, source)
        # Model a no-edit PowerPoint save with new package bytes. Imported
        # paragraph text stores the QMD SoftBreak as a regular space.
        work_dir = self.project / ".md-slide-tool" / "work"
        work_dir.mkdir(parents=True, exist_ok=True)
        candidate_qmd, _candidate_assets, _candidate_images = preflight_snapshot_import(
            self.pptx, self.qmd, work_dir, allow_stale_qmd=True,
        )
        self.assertEqual(
            content_hash_for_files(self.qmd, self.assets),
            content_hash_from_bytes(candidate_qmd, _candidate_assets, _candidate_images),
        )
        self._rewrite_pptx_bytes_without_content_change()
        self._assert_no_type("pptx_changed", 0.5)
        self._assert_no_type("sync_started", 0.1)
        self._assert_no_type("sync_conflict", 0.1)
        status = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(status.returncode, 0, status.stderr)
        self.assertIn("Status: in_sync", status.stdout)
        self.assertIn(original_text, self.qmd.read_text(encoding="utf-8"))

        # A genuine QMD edit alongside a byte-only PPTX save must still use
        # the usual QMD-to-PPTX flow.
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nReal QMD change.\n",
                            encoding="utf-8")
        self._rewrite_pptx_bytes_without_content_change()
        self.assertEqual(self._next_type("sync_started")["judgment"], "qmd_changed")
        self._next_type("sync_succeeded")
        self._next_type("sync_reopen_requested")
        status = subprocess.run(
            ["node", str(ROOT / "cli" / "slidegen.js"), "status", str(self.qmd)],
            cwd=ROOT, text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(status.returncode, 0, status.stderr)
        self.assertIn("Status: in_sync", status.stdout)
        self.assertIn("Real QMD change.", self.qmd.read_text(encoding="utf-8"))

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
        self.assertEqual(prompt["reason"], "qmd_changed")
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
        self.assertNotIn("autoOpen", request)
        self.assertNotIn("autoOpen", requested)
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
        messages = self._status_event_messages()
        self.assertIn("PowerPoint を開く要求", messages)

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
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.1)
        self._assert_no_type("sync_started", 0.4)
        self.qmd.write_text("---\ntitle: [still broken\n---\n\n## New failure episode\n",
                            encoding="utf-8")
        self._next_type("sync_started")
        self._next_type("sync_failed")

    def test_conflict_recheck_renders_qmd_change_when_pptx_only_has_byte_change(self):
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nNew QMD content.\n",
                            encoding="utf-8")
        self._rewrite_pptx_bytes_without_content_change()
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["judgment"], "qmd_changed")
        self.assertEqual(resolved["resolved_judgment"], "qmd_changed")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self.assertIn("New QMD content", self.qmd.read_text(encoding="utf-8"))
        self._assert_status("in_sync")

    def test_conflict_recheck_keeps_front_matter_only_qmd_change(self):
        prior_checkpoint = self.checkpoint.read_bytes()
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        front, body = split_front_matter(self.qmd.read_bytes())
        self.qmd.write_bytes(front.replace(b"title: Deck", b"title: Updated deck") + body)
        self._rewrite_pptx_bytes_without_content_change()
        self.assertEqual(compare_checkpoint(
            json.loads(prior_checkpoint), fingerprint_paths(self.qmd, self.pptx, self.assets),
        )["status"], "conflict")
        marker.unlink()
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["judgment"], "qmd_changed")
        self.assertEqual(resolved["resolved_judgment"], "qmd_changed")
        self.assertNotEqual(resolved["judgment"], "in_sync")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        self.assertIn("title: Updated deck", self.qmd.read_text(encoding="utf-8"))

    def test_watch_sync_imports_pptx_edit_preserving_qmd_softbreak(self):
        self._save_pptx_body(
            "Original softbreak lines remain\nQMD original\nPPTX added line",
            unbulleted=True,
        )
        changed = self._next("pptx_changed")
        self.assertEqual(changed["judgment"], "pptx_changed")
        self.assertEqual(self._next_type("sync_started")["phase"], "import")
        self._next_type("sync_succeeded")
        self._next("in_sync")

        imported = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Original\nsoftbreak lines remain", imported)
        self.assertIn("PPTX added line", imported)

    def _create_softbreak_conflict(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8").replace(
                    "QMD original", "QMD side edit",
                ),
                encoding="utf-8",
            )
            self._save_pptx_body(
                "Original softbreak lines remain\nQMD original\nPPTX side edit",
                unbulleted=True,
            )
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(
            encoding="utf-8"))
        self.assertEqual(len(conflict["slides"]), 1)
        return conflict, conflict["slides"][0]

    def test_conflict_pptx_resolution_preserves_qmd_softbreak_and_pptx_edit(self):
        conflict, slide = self._create_softbreak_conflict()
        pptx_text = "\n".join(slide["pptxText"])
        self.assertIn("Original\nsoftbreak lines remain", pptx_text)
        self.assertIn("PPTX side edit", pptx_text)

        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "pptx"},
        }), encoding="utf-8")
        self._next_type("sync_conflict_resolved")
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")

        resolved = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Original\nsoftbreak lines remain", resolved)
        self.assertIn("PPTX side edit", resolved)
        self.assertNotIn("QMD side edit", resolved)

    def test_merged_conflict_proposal_keeps_restored_pptx_softbreaks(self):
        conflict, slide = self._create_softbreak_conflict()
        merged = slide["mergedText"]
        self.assertIn("Original\nsoftbreak lines remain", merged)
        self.assertIn("PPTX side edit", merged)
        self.assertIn("QMD side edit", merged)

        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "merged"},
            "mergedTexts": {slide["slideId"]: merged},
        }), encoding="utf-8")
        self._next_type("sync_conflict_resolved")
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        resolved = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Original\nsoftbreak lines remain", resolved)
        self.assertIn("PPTX side edit", resolved)
        self.assertIn("QMD side edit", resolved)

    def test_conflict_recheck_ignores_legacy_image_file_changes_during_trial_import(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nConcurrent QMD edit.\n",
                            encoding="utf-8")
        self._rewrite_pptx_bytes_without_content_change()
        record = json.loads(self.checkpoint.read_text(encoding="utf-8"))
        fingerprints = fingerprint_paths(self.qmd, self.pptx, self.assets)
        asset_record = json.loads(self.assets.read_text(encoding="utf-8"))
        image_path = next(item["path"] for item in asset_record["elements"]
                          if isinstance(item.get("path"), str))
        image = self.project / image_path
        original_image = image.read_bytes()

        def import_then_change_image(*args, **kwargs):
            candidate = preflight_snapshot_import(*args, **kwargs)
            image.write_bytes(original_image + b"changed during trial import")
            return candidate

        with patch("m3_entry.preflight_snapshot_import", side_effect=import_then_change_image):
            result = recheck_conflict_content(
                self.project, self.qmd, self.pptx, self.assets,
                record["documentId"], record, fingerprints,
            )

        self.assertEqual(result, "qmd_changed")
        self.assertNotEqual(image.read_bytes(), original_image)
        self.assertEqual(fingerprint_paths(self.qmd, self.pptx, self.assets), fingerprints)

    def test_conflict_recheck_imports_pptx_change_when_qmd_only_has_format_change(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        self._save_pptx_body("Edited in PowerPoint.")
        front, body = split_front_matter(self.qmd.read_bytes())
        normalized_body = body.replace(b"\r\n", b"\n").replace(b"\r", b"\n")
        candidate_body = normalized_body.replace(b"\n", b"\r\n")
        if candidate_body == body:
            candidate_body = normalized_body
        self.qmd.write_bytes(front + candidate_body)
        checkpoint_qmd = json.loads(self.checkpoint.read_text(encoding="utf-8"))["fingerprints"]["qmd"]
        self.assertNotEqual(hashlib.sha256(self.qmd.read_bytes()).hexdigest(), checkpoint_qmd)
        self.assertEqual(qmd_body_sha256(self.qmd.read_bytes()),
                         read_custom_properties(self.pptx)["md-slide-tool.qmd-body-sha256"])
        marker.unlink()
        self.assertEqual(compare_checkpoint(
            json.loads(self.checkpoint.read_text(encoding="utf-8")),
            fingerprint_paths(self.qmd, self.pptx, self.assets),
        )["status"], "conflict")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["judgment"], "pptx_changed")
        self.assertEqual(resolved["resolved_judgment"], "pptx_changed")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self.assertIn("Edited in PowerPoint", self.qmd.read_text(encoding="utf-8"))
        self._assert_status("in_sync")

    def test_conflict_recheck_checkpoints_equal_content_without_import_or_render(self):
        prior_checkpoint = self.checkpoint.read_bytes()
        prior_qmd = self.qmd.read_bytes()
        prior_pptx = self.pptx.read_bytes()
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        self._save_pptx_body("Shared content edit.")
        work_dir = self.project / ".md-slide-tool" / "work"
        work_dir.mkdir(parents=True, exist_ok=True)

        # Build a byte-level conflict whose current QMD has converged to the
        # same content the PPTX trial import produces.
        for _ in range(3):
            candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
                self.pptx, self.qmd, work_dir, allow_stale_qmd=True,
            )
            same_content = (
                _qmd_import_content(candidate_qmd) == _qmd_import_content(self.qmd.read_bytes())
                and normalized_assets_bytes(candidate_assets) == normalized_assets_bytes(self.assets.read_bytes())
                and all((self.project / image_path).is_file()
                        and (self.project / image_path).read_bytes() == image_data
                        for image_path, image_data in candidate_images.items())
            )
            if same_content:
                break
            self.qmd.write_bytes(candidate_qmd)
            self.assets.write_bytes(candidate_assets)
            for image_path, image_data in candidate_images.items():
                image = (self.project / image_path).resolve()
                image.parent.mkdir(parents=True, exist_ok=True)
                image.write_bytes(image_data)
        else:
            self.fail("trial import did not converge to the current QMD/assets/images")
        self.assertNotEqual(self.qmd.read_bytes(), prior_qmd)
        self.assertNotEqual(self.pptx.read_bytes(), prior_pptx)
        self.checkpoint.write_bytes(prior_checkpoint)
        marker.unlink()
        self.assertEqual(compare_checkpoint(
            json.loads(prior_checkpoint), fingerprint_paths(self.qmd, self.pptx, self.assets),
        )["status"], "conflict")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["judgment"], "in_sync")
        self.assertEqual(resolved["resolved_judgment"], "in_sync")
        self._next("in_sync")
        self._assert_no_type("sync_started", 0.3)
        self.assertEqual(json.loads(self.checkpoint.read_text(encoding="utf-8"))["fingerprints"],
                         fingerprint_paths(self.qmd, self.pptx, self.assets))
        self.assertEqual(self.baseline.read_bytes(), self.qmd.read_bytes())

    def test_conflict_recheck_preserves_legacy_checkpoint_without_content_hash(self):
        record = json.loads(self.checkpoint.read_text(encoding="utf-8"))
        record.pop("contentHash", None)
        self.checkpoint.write_text(json.dumps(record), encoding="utf-8")
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD edit.\n",
                            encoding="utf-8")
        self._rewrite_pptx_bytes_without_content_change()
        before = {path: path.read_bytes() for path in (self.qmd, self.pptx, self.assets, self.checkpoint)}
        conflict = self._next_type("sync_conflict")
        self.assertEqual(conflict["judgment"], "conflict")
        self._assert_no_type("sync_conflict_resolved", 0.25)
        self.assertEqual({path: path.read_bytes() for path in before}, before)

    def test_conflict_recheck_failure_keeps_conflict_without_writes(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        asset_record = json.loads(self.assets.read_text(encoding="utf-8"))
        image_path = next(item["path"] for item in asset_record["elements"]
                          if isinstance(item.get("path"), str))
        (self.project / image_path).unlink()
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD edit.\n",
                            encoding="utf-8")
        self._edit_pptx()
        self.assertEqual(compare_checkpoint(
            json.loads(self.checkpoint.read_text(encoding="utf-8")),
            fingerprint_paths(self.qmd, self.pptx, self.assets),
        )["status"], "conflict")
        before = {path: path.read_bytes() for path in (self.qmd, self.pptx, self.assets, self.checkpoint)}
        marker.unlink()
        conflict = self._next_type("sync_conflict")
        self.assertEqual(conflict["judgment"], "conflict")
        self._assert_no_type("sync_conflict_resolved", 0.25)
        self.assertEqual({path: path.read_bytes() for path in before}, before)

    def test_document_id_mismatch_conflict_reports_reason_and_qmd_whole_resolution_renders(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD is the whole-deck source.\n",
                                encoding="utf-8")
            write_custom_properties(self.pptx, {
                "md-slide-tool.document-id": "document-123e4567-e89b-42d3-a456-426614174001",
            })
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(), self.checkpoint.read_bytes())
        conflict_event = self._next_type("sync_conflict")
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        self.assertEqual(conflict["slides"], [])
        self.assertIn("assets documentId mismatch", conflict["reason"])
        self.assertEqual(conflict_event["reason"], conflict["reason"])
        self.assertEqual((self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(),
                          self.checkpoint.read_bytes()), before)

        resolution_path = self.project / ".md-slide-tool" / "conflict-whole-resolution.json"
        resolution = {
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "source": "qmd",
        }
        resolution_path.write_text(json.dumps(resolution), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["conflictId"], conflict["conflictId"])
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        self.assertIn("QMD is the whole-deck source.", self.qmd.read_text(encoding="utf-8"))
        self.assertFalse(conflict_path.exists())
        self.assertFalse(resolution_path.exists())
        self.assertEqual(json.loads(self.assets.read_text(encoding="utf-8"))["documentId"], document_id)

    def test_conflict_does_not_start_sync(self):
        marker = self.project / ".md-slide-tool" / "sync-paused"
        marker.write_text("", encoding="utf-8")
        self.qmd.write_text(
            "---\ntitle: Deck\nformat:\n  pptx:\n    reference-doc: deck.pptx\n---\n\n## Concurrent QMD edit\n",
            encoding="utf-8",
        )
        self._save_pptx_body("Concurrent PowerPoint edit")
        self.assertEqual(compare_checkpoint(
            json.loads(self.checkpoint.read_text(encoding="utf-8")),
            fingerprint_paths(self.qmd, self.pptx, self.assets),
        )["status"], "conflict")
        marker.unlink()
        conflict = self._next_type("sync_conflict")
        self.assertEqual(conflict["judgment"], "conflict")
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
        self.assertEqual(self._status_event_messages().count("競合を検知"), 1)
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

        # A new stable fingerprint while judgment remains conflict is a new episode.
        with _atomic_lock(lock_path):
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8") + "\nChanged during conflict.\n",
                encoding="utf-8",
            )
            self._edit_pptx()
        changed_conflict = self._next_type("sync_conflict")
        self.assertNotEqual(changed_conflict.get("conflictId"), conflict.get("conflictId"))
        deadline = time.monotonic() + 2
        while self._status_event_messages().count("競合を検知") < 2 and time.monotonic() < deadline:
            time.sleep(0.01)
        self.assertEqual(self._status_event_messages().count("競合を検知"), 2)
        self.assertEqual(self.qmd.read_text(encoding="utf-8").count("Changed during conflict."), 1)
        self._assert_no_type("sync_conflict", 0.3)

        # Revert PPTX to its checkpoint version. The remaining QMD-only change
        # should return to the normal render path and establish a new checkpoint.
        marker.unlink()
        self.pptx.write_bytes(pptx_at_start)
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self.assertTrue(self._next_type("sync_reopen_requested")["autoOpen"])
        self._next("in_sync")
        messages = self._status_event_messages()
        self.assertEqual(messages.count("競合を検知"), 2)
        self.assertEqual(messages.count("競合を解決"), 1)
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
        self.assertEqual(self._status_event_messages().count("競合を検知"), 3)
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
        self.assertEqual(self._status_event_messages(), ["取り込み開始", "取り込み完了"])
        imported_checkpoint = json.loads(self.checkpoint.read_text(encoding="utf-8"))
        self.assertEqual(imported_checkpoint["contentHash"],
                         content_hash_for_files(self.qmd, self.assets))
        self.assertEqual(imported_checkpoint["frontMatterHash"],
                         front_matter_hash_from_bytes(self.qmd.read_bytes()))
        self.assertEqual(self.baseline.read_bytes(), self.qmd.read_bytes())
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
        self._assert_status("in_sync")
        self.assertFalse((self.project / ".md-slide-tool" / "import-prompt.json").exists())
        self.assertFalse((self.project / ".md-slide-tool" / "import-approved.json").exists())
        self.assertIn(r"Edited in PowerPoint\.", self.qmd.read_text(encoding="utf-8"))

    def test_open_pptx_imports_approved_snapshot_without_rewriting_open_file(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        qmd_before = self.qmd.read_bytes()
        self._save_pptx_body("Saved while PowerPoint remains open.")
        saved_snapshot_source = self.pptx.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()

        changed = self._next("pptx_changed")
        prompt_event = self._next_type("sync_import_prompt_requested")
        self.assertEqual(prompt_event["judgment"], "pptx_changed")
        prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(prompt["requestId"], prompt_event["requestId"])
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)

        self._issue_import_approval(prompt)
        started = self._next_type("sync_started")
        self.assertEqual(started["phase"], "import")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        self._next("in_sync")

        self.assertTrue(lock.exists())
        self.assertEqual(self.pptx.read_bytes(), saved_snapshot_source)
        self.assertIn("Saved while PowerPoint remains open", self.qmd.read_text(encoding="utf-8"))
        self.assertNotEqual(self.checkpoint.read_bytes(), checkpoint_before)
        self.assertEqual(json.loads(self.checkpoint.read_text(encoding="utf-8"))["fingerprints"]["pptx"],
                         fingerprint_paths(self.qmd, self.pptx, self.assets)["pptx"])
        self.assertEqual(self.baseline.read_bytes(), self.qmd.read_bytes())
        self._assert_status("in_sync")

        # The open import defers normalization. Removing the lock allows the
        # pending normal render to run once without another PPTX save.
        lock.unlink()
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        resolved_qmd = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Saved while PowerPoint remains open", resolved_qmd)
        self.assertNotEqual(self.pptx.read_bytes(), saved_snapshot_source)
        self._assert_status("in_sync")
        self._assert_no_type("sync_started", 0.25)

    def test_open_pptx_two_consecutive_approved_snapshot_imports(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)

        self._save_pptx_body("First open snapshot import.")
        self._next("pptx_changed")
        first_prompt_event = self._next_type("sync_import_prompt_requested")
        first_prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(first_prompt["requestId"], first_prompt_event["requestId"])
        self._issue_import_approval(first_prompt)
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        self._next("in_sync")
        self.assertIn("First open snapshot import", self.qmd.read_text(encoding="utf-8"))

        # The live/open PPTX still carries its original QMD body hash. A new
        # snapshot bypasses only that guard while reconstruction uses the
        # original baseline.
        self._save_pptx_body("Second open snapshot import.")
        self._next("pptx_changed")
        second_prompt_event = self._next_type("sync_import_prompt_requested")
        second_prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(second_prompt["requestId"], second_prompt_event["requestId"])
        self._issue_import_approval(second_prompt)
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        imported = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Second open snapshot import", imported)
        self.assertNotIn("QMD_CHANGED_SINCE_RENDER", imported)

    def test_open_pptx_two_saves_before_approval_imports_latest_content_once(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        self._save_pptx_body("Intermediate save should not be imported.")
        self._save_pptx_body("Latest save imported exactly once.")

        self._next("pptx_changed")
        prompt_event = self._next_type("sync_import_prompt_requested")
        prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(prompt["requestId"], prompt_event["requestId"])
        self._issue_import_approval(prompt)
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")

        imported = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Latest save imported exactly once", imported)
        self.assertNotIn("Intermediate save should not be imported", imported)

    def test_open_pptx_byte_only_resave_advances_checkpoint_without_prompt(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        pause_marker = self.project / ".md-slide-tool" / "sync-paused"
        pause_marker.write_text("", encoding="utf-8")
        before_pptx = self.pptx.read_bytes()
        before_qmd = self.qmd.read_bytes()
        before_assets = self.assets.read_bytes()
        before_checkpoint = self.checkpoint.read_bytes()
        script = "from pptx import Presentation; import sys; Presentation(sys.argv[1]).save(sys.argv[1])"
        result = subprocess.run(
            [sys.executable, "-c", script, str(self.pptx)], text=True, capture_output=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        saved_bytes = self.pptx.read_bytes()
        self.assertNotEqual(saved_bytes, before_pptx, "fixture save must change package bytes")

        self._next("pptx_changed")
        paused = self._next_type("sync_paused")
        self.assertEqual(paused["judgment"], "pptx_changed")
        work_dir = self.project / ".md-slide-tool" / "work"
        work_dir.mkdir(parents=True, exist_ok=True)
        snapshot = self.project / "preflight-snapshot.pptx"
        shutil.copy2(self.pptx, snapshot)
        candidate_qmd, candidate_assets, candidate_images = preflight_snapshot_import(
            snapshot, self.qmd, work_dir,
        )
        image_comparison = {
            image_path: (candidate_bytes, (self.project / image_path).read_bytes()
                         if (self.project / image_path).is_file() else None)
            for image_path, candidate_bytes in candidate_images.items()
        }
        self.maxDiff = None
        self.assertEqual(_qmd_import_content(candidate_qmd), _qmd_import_content(before_qmd),
                         "no-op save changed Markdown content")
        self.assertEqual(json.loads(candidate_assets), json.loads(before_assets),
                         "no-op save changed semantic assets")
        self.assertTrue(
            all(candidate == current for candidate, current in image_comparison.values()),
            f"no-op save changed imported images: {list(image_comparison)}",
        )

        pause_marker.unlink()
        advanced = self._next_type("sync_checkpoint_advanced")
        self.assertEqual(advanced["judgment"], "pptx_changed")
        self._next("in_sync")
        self._assert_no_type("sync_import_prompt_requested", 0.35)
        self._assert_no_type("sync_started", 0.15)
        self.assertEqual(self.qmd.read_bytes(), before_qmd)
        self.assertEqual(self.assets.read_bytes(), before_assets)
        advanced_checkpoint = json.loads(self.checkpoint.read_text(encoding="utf-8"))
        self.assertEqual(self.baseline.read_bytes(), self.qmd.read_bytes())
        self.assertEqual(advanced_checkpoint["contentHash"],
                         content_hash_for_files(self.qmd, self.assets))
        self.assertEqual(advanced_checkpoint["frontMatterHash"],
                         front_matter_hash_from_bytes(self.qmd.read_bytes()))

    def test_snapshot_checkpoint_hash_failure_writes_legacy_checkpoint(self):
        self.assertTrue(hasattr(self, "fake_pandoc"))
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        before_qmd = self.qmd.read_bytes()
        before_pptx = self.pptx.read_bytes()
        before_assets = self.assets.read_bytes()
        before_checkpoint = self.checkpoint.read_bytes()
        script = "from pptx import Presentation; import sys; Presentation(sys.argv[1]).save(sys.argv[1])"
        saved = subprocess.run(
            [sys.executable, "-c", script, str(self.pptx)], text=True,
            capture_output=True, timeout=15,
        )
        self.assertEqual(saved.returncode, 0, saved.stderr)
        after_save = self.pptx.read_bytes()
        self.assertNotEqual(after_save, before_pptx)

        self._next("pptx_changed")
        advanced = self._next_type("sync_checkpoint_advanced")
        self.assertEqual(advanced["judgment"], "pptx_changed")
        self.assertTrue(self.process.poll() is None, "watch must survive content-hash failure")
        self.assertEqual(self.qmd.read_bytes(), before_qmd)
        self.assertEqual(self.assets.read_bytes(), before_assets)
        self.assertEqual(self.pptx.read_bytes(), after_save)
        self._next("in_sync")
        advanced_checkpoint = json.loads(self.checkpoint.read_text(encoding="utf-8"))
        self.assertNotIn("contentHash", advanced_checkpoint)
        self.assertNotIn("frontMatterHash", advanced_checkpoint)
        self.assertEqual(self.pptx.read_bytes(), after_save)
        self.assertNotEqual(self.checkpoint.read_bytes(), before_checkpoint)
        self.assertEqual(json.loads(self.checkpoint.read_text(encoding="utf-8"))["fingerprints"]["pptx"],
                         fingerprint_paths(self.qmd, self.pptx, self.assets)["pptx"])
        self.assertTrue(lock.exists())
        self._assert_status("in_sync")

    def test_open_pptx_picture_replacement_is_ignored_without_import_approval(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        before_assets = json.loads(self.assets.read_text(encoding="utf-8"))
        image_element = next(element for element in before_assets["elements"] if element["type"] == "image")
        element_id = image_element["elementId"]
        before_geometry = {key: image_element[key] for key in ("x", "y", "width", "height")}
        original_image = (self.project / "picture.png").read_bytes()
        before_qmd = self.qmd.read_bytes()
        before_assets_bytes = self.assets.read_bytes()
        before_checkpoint = self.checkpoint.read_bytes()
        replacement_bytes = self._replace_pptx_picture_bytes("crimson")
        self.assertNotEqual(replacement_bytes, original_image)
        saved_pptx_bytes = self.pptx.read_bytes()
        after_save = Presentation(self.pptx)
        picture = next(shape for slide in after_save.slides for shape in slide.shapes if shape.shape_type == 13)
        self.assertEqual(picture.name, element_id)
        self.assertEqual(
            {"x": picture.left, "y": picture.top, "width": picture.width, "height": picture.height},
            before_geometry,
        )

        self._next("pptx_changed")
        self._next_type("sync_checkpoint_advanced")
        self._next("in_sync")
        imported_assets = json.loads(self.assets.read_text(encoding="utf-8"))
        self.assertEqual(imported_assets, before_assets)
        self._assert_no_type("sync_import_prompt_requested", 0.2)
        self._assert_no_type("sync_started", 0.15)
        self.assertEqual(self.qmd.read_bytes(), before_qmd)
        self.assertNotEqual(self.checkpoint.read_bytes(), before_checkpoint)
        self.assertTrue((self.project / "picture.png").is_file())
        self.assertEqual(self.pptx.read_bytes(), saved_pptx_bytes)
        self.assertTrue(lock.exists())
        self._assert_status("in_sync")

    def test_open_pptx_unapproved_change_is_held_and_new_save_prompts_for_latest_content(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        qmd_before = self.qmd.read_bytes()
        assets_before = self.assets.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()

        self._save_pptx_body("First saved change remains pending.")
        self._next("pptx_changed")
        first_prompt_event = self._next_type("sync_import_prompt_requested")
        first_prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(first_prompt["requestId"], first_prompt_event["requestId"])
        self._assert_no_type("sync_started", 0.3)
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.assets.read_bytes(), assets_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)

        self._write_vscode_state(dirty=False)
        state = read_fresh_vscode_document(self.project, self.qmd)
        self.assertIsNotNone(state, "fresh clean VS Code state must be visible before second save")
        self.assertIs(state.get("isDirty"), False)
        self._save_pptx_body("Second saved change is the latest pending content.")
        try:
            second_prompt_event = self._next_type("sync_import_prompt_requested")
        except AssertionError as exc:
            self.fail(
                f"second save did not issue a prompt; fresh state={state!r}, "
                f"prompt_exists={(self.project / '.md-slide-tool' / 'import-prompt.json').exists()}, "
                f"events={self.event_history!r}, error={exc}"
            )
        second_prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertNotEqual(second_prompt["requestId"], first_prompt["requestId"])
        self.assertEqual(second_prompt["requestId"], second_prompt_event["requestId"])
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.assets.read_bytes(), assets_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)
        latest_pptx_bytes = self.pptx.read_bytes()
        self._issue_import_approval(second_prompt)
        self.assertEqual(self._next_type("sync_started")["phase"], "import")
        self._next_type("sync_succeeded")
        self._next("in_sync")

        self.assertEqual(self.pptx.read_bytes(), latest_pptx_bytes)
        qmd_text = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Second saved change is the latest pending content", qmd_text)
        self.assertNotIn("First saved change remains pending", qmd_text)
        self.assertEqual(json.loads(self.assets.read_text(encoding="utf-8")), json.loads(assets_before))
        self.assertTrue(lock.exists())
        self._assert_status("in_sync")

    def test_open_pptx_and_qmd_changes_remain_conflict_without_checkpoint_advance(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        qmd_before = self.qmd.read_bytes()
        pptx_before = self.pptx.read_bytes()
        assets_before = self.assets.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()

        self.qmd.write_text(qmd_before.decode("utf-8") + "\nQMD changed alongside PowerPoint.\n", encoding="utf-8")
        self._save_pptx_body("PPTX changed alongside QMD.")
        conflict = self._next_type("sync_conflict")
        self.assertEqual(conflict["judgment"], "conflict")
        self.assertEqual(conflict["changed_sides"], ["qmd", "pptx"])
        self._assert_no_type("sync_checkpoint_advanced", 0.25)
        self._assert_no_type("sync_import_prompt_requested", 0.2)
        self._assert_no_type("sync_started", 0.15)
        self.assertNotEqual(self.qmd.read_bytes(), qmd_before)
        self.assertNotEqual(self.pptx.read_bytes(), pptx_before)
        self.assertEqual(self.assets.read_bytes(), assets_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)
        self.assertTrue(lock.exists())

    def test_invalid_open_pptx_snapshot_is_retried_on_next_valid_save(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._write_vscode_state(dirty=False)
        valid_pptx = self.pptx.read_bytes()
        qmd_before = self.qmd.read_bytes()
        assets_before = self.assets.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()

        self.pptx.write_bytes(b"not a ZIP package")
        self._next("pptx_changed")
        self._assert_no_type("sync_import_prompt_requested", 0.35)
        self._assert_no_type("sync_started", 0.15)
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.assets.read_bytes(), assets_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)

        self.pptx.write_bytes(valid_pptx)
        self._next("in_sync")
        self._save_pptx_body("Valid save after corrupt intermediate package.")
        self._next("pptx_changed")
        prompt_event = self._next_type("sync_import_prompt_requested")
        prompt = json.loads((self.project / ".md-slide-tool" / "import-prompt.json").read_text(encoding="utf-8"))
        self.assertEqual(prompt["requestId"], prompt_event["requestId"])
        self._issue_import_approval(prompt)
        self.assertEqual(self._next_type("sync_started")["phase"], "import")
        self._next_type("sync_succeeded")
        self._next("in_sync")
        self.assertIn("Valid save after corrupt intermediate package", self.qmd.read_text(encoding="utf-8"))
        self.assertTrue(lock.exists())
        self._assert_status("in_sync")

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
        self.assertTrue(self._next_type("sync_reopen_requested")["autoOpen"])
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

    def test_qmd_dirty_state_is_stable_and_buffer_capture_requires_matching_fingerprint(self):
        state_path = self._write_vscode_state(dirty=True)
        qmd_before = self.qmd.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()
        self._edit_pptx()
        blocked = self._next_type("sync_blocked")
        self.assertEqual(blocked["reason"], "qmd_dirty")
        state_dir = sync_state_dir(self.project)
        status_path = state_dir / "sync-state.json"

        def read_status():
            return json.loads(status_path.read_text(encoding="utf-8"))

        deadline = time.time() + 3
        status = read_status()
        while status.get("blockedReason") != "qmd_dirty" and time.time() < deadline:
            time.sleep(0.02)
            status = read_status()
        self.assertEqual(status.get("blockedReason"), "qmd_dirty")
        self.assertIn("ブロック中: qmd_dirty", self._status_event_messages())
        fingerprint = status["pptxFingerprint"]
        stable_mtime = status_path.stat().st_mtime_ns
        time.sleep(0.2)
        self.assertEqual(status_path.stat().st_mtime_ns, stable_mtime)

        # A capture authorized for a previous deck state is discarded without
        # producing a diff. A fresh capture for this fingerprint is accepted.
        atomic_write_json(state_dir / "vscode-buffer.json", {
            "relativePath": "deck.qmd", "text": qmd_before.decode() + "Unsaved buffer.\n",
            "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": "old-fingerprint",
        }, "vscode-buffer")
        time.sleep(0.18)
        self.assertFalse((state_dir / "buffer-diff.json").exists())
        self.assertFalse((state_dir / "vscode-buffer.json").exists())

        atomic_write_json(state_dir / "vscode-buffer.json", {
            "relativePath": "deck.qmd", "text": qmd_before.decode() + "Unsaved buffer.\n",
            "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": fingerprint,
        }, "vscode-buffer")
        ready = self._next_type("sync_buffer_diff_ready")
        self.assertEqual(ready["pptxFingerprint"], fingerprint)
        diff = json.loads((state_dir / "buffer-diff.json").read_text(encoding="utf-8"))
        self.assertEqual(diff["pptxFingerprint"], fingerprint)
        self.assertTrue(any("Unsaved buffer." in "\n".join(slide["qmdText"])
                            for slide in diff["slides"]))
        self.assertFalse((state_dir / "vscode-buffer.json").exists())
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)
        self.assertEqual(read_fresh_vscode_document(self.project, self.qmd)["isDirty"], True)
        self.assertTrue(state_path.exists())

    def test_buffer_diff_receipt_waits_for_save_then_classifies_exact_qmd_choice(self):
        state_path = self._write_vscode_state(dirty=True)
        qmd_before = self.qmd.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()
        self._save_pptx_body("PowerPoint body chosen.")
        self._next_type("sync_blocked")
        state_dir = self.project / ".md-slide-tool"
        deadline = time.time() + 4
        while not (state_dir / "sync-state.json").exists() and time.time() < deadline:
            time.sleep(0.02)
        sync_state = json.loads((state_dir / "sync-state.json").read_text(encoding="utf-8"))
        fingerprint = sync_state["pptxFingerprint"]
        buffer_text = self.qmd.read_text(encoding="utf-8").replace(
            "Original body: [literal] (text), with punctuation!", "Buffer body chosen.",
        )
        atomic_write_json(state_dir / "vscode-buffer.json", {
            "relativePath": self.qmd.name, "text": buffer_text,
            "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": fingerprint,
        }, "vscode-buffer")
        self._next_type("sync_buffer_diff_ready")
        diff = json.loads((state_dir / "buffer-diff.json").read_text(encoding="utf-8"))
        text_slides = [slide for slide in diff["slides"] if slide["kind"] == "text"]
        self.assertTrue(text_slides, diff["slides"])
        choices = {slide["slideId"]: "qmd" for slide in text_slides}
        decided = {slide["slideId"]: {"qmdText": slide["qmdText"], "pptxText": slide["pptxText"]}
                   for slide in text_slides}
        atomic_write_json(state_dir / "buffer-diff-applied.json", {
            "diffId": diff["diffId"], "appliedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": fingerprint, "choices": choices, "decidedTexts": decided,
        }, "buffer-diff-applied")
        time.sleep(0.2)
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)

        # Saving the chosen buffer is the consumption boundary.
        self.qmd.write_text(buffer_text, encoding="utf-8")
        state_path = self._write_vscode_state(dirty=False)
        started = None
        deadline = time.time() + 12
        while time.time() < deadline:
            event = self.events.get(timeout=max(0.1, deadline - time.time()))
            if event.get("type") == "sync_started":
                started = event
                break
        self.assertIsNotNone(started, f"saved buffer was not consumed; recent events={self.event_history[-15:]}")
        self.assertEqual(started["judgment"], "qmd_changed")
        episode = json.loads((state_dir / "buffer-diff-episode.json").read_text(encoding="utf-8"))
        self.assertEqual(episode["classifiedAs"], "qmd_changed")
        self.assertEqual(episode["consumedSlideIds"], list(choices))
        self._next_type("sync_succeeded")
        self.assertTrue(self._next_type("sync_reopen_requested")["autoOpen"])
        self._next("in_sync")
        self.assertIn("Buffer body chosen.", self.qmd.read_text(encoding="utf-8"))
        self.assertNotEqual(self.checkpoint.read_bytes(), checkpoint_before)

    def test_buffer_diff_candidate_preserves_qmd_softbreaks(self):
        self._write_vscode_state(dirty=True)
        self._save_pptx_body(
            "Original softbreak lines remain\nQMD original\nPPTX buffer candidate",
            unbulleted=True,
        )
        self._next_type("sync_blocked")
        state_dir = self.project / ".md-slide-tool"
        deadline = time.time() + 4
        while not (state_dir / "sync-state.json").exists() and time.time() < deadline:
            time.sleep(0.02)
        sync_state = json.loads((state_dir / "sync-state.json").read_text(encoding="utf-8"))
        buffer_text = self.qmd.read_text(encoding="utf-8").replace(
            "QMD original", "Unsaved buffer text",
        )
        atomic_write_json(state_dir / "vscode-buffer.json", {
            "relativePath": self.qmd.name,
            "text": buffer_text,
            "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": sync_state["pptxFingerprint"],
        }, "vscode-buffer")
        self._next_type("sync_buffer_diff_ready")

        diff = json.loads((state_dir / "buffer-diff.json").read_text(encoding="utf-8"))
        self.assertEqual(len(diff["slides"]), 1)
        pptx_text = "\n".join(diff["slides"][0]["pptxText"])
        self.assertIn("Original\nsoftbreak lines remain", pptx_text)
        self.assertIn("PPTX buffer candidate", pptx_text)

    def test_buffer_diff_pptx_choice_advances_only_after_full_import_match(self):
        state_path = self._write_vscode_state(dirty=True)
        qmd_before = self.qmd.read_bytes()
        checkpoint_before = self.checkpoint.read_bytes()
        self._save_pptx_body("PowerPoint body chosen.")
        self._next_type("sync_blocked")
        state_dir = self.project / ".md-slide-tool"
        sync_state = json.loads((state_dir / "sync-state.json").read_text(encoding="utf-8"))
        fingerprint = sync_state["pptxFingerprint"]
        buffer_text = self.qmd.read_text(encoding="utf-8").replace(
            "Original body: [literal] (text), with punctuation!", "Unsaved buffer body.",
        )
        atomic_write_json(state_dir / "vscode-buffer.json", {
            "relativePath": self.qmd.name, "text": buffer_text,
            "updatedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": fingerprint,
        }, "vscode-buffer")
        self._next_type("sync_buffer_diff_ready")
        diff = json.loads((state_dir / "buffer-diff.json").read_text(encoding="utf-8"))
        self.assertTrue(diff["slides"])
        self.assertTrue(all(slide["kind"] == "text" for slide in diff["slides"]))
        choices = {slide["slideId"]: "pptx" for slide in diff["slides"]}
        decided = {slide["slideId"]: {"qmdText": slide["qmdText"], "pptxText": slide["pptxText"]}
                   for slide in diff["slides"]}
        atomic_write_json(state_dir / "buffer-diff-applied.json", {
            "diffId": diff["diffId"], "appliedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "pptxFingerprint": fingerprint, "choices": choices, "decidedTexts": decided,
        }, "buffer-diff-applied")
        time.sleep(0.2)
        self.assertEqual(self.qmd.read_bytes(), qmd_before)
        self.assertEqual(self.checkpoint.read_bytes(), checkpoint_before)

        # Simulate saving the WorkspaceEdit's PPTX-side text. The watcher must
        # still validate complete QMD/assets content before checkpoint advance.
        candidate_qmd, _candidate_assets, _candidate_images = preflight_snapshot_import(
            self.pptx, self.qmd, state_dir / "work", allow_stale_qmd=True,
        )
        self.qmd.write_bytes(candidate_qmd)
        self._write_vscode_state(dirty=False)
        self._next("in_sync", timeout=20)
        current = fingerprint_paths(self.qmd, self.pptx, self.assets)
        checkpoint = load_checkpoint(self.project, json.loads(self.assets.read_text(encoding="utf-8"))["documentId"])
        self.assertEqual(checkpoint["fingerprints"], current)
        episode = json.loads((state_dir / "buffer-diff-episode.json").read_text(encoding="utf-8"))
        self.assertEqual(episode["classifiedAs"], "in_sync")
        self.assertNotEqual(self.checkpoint.read_bytes(), checkpoint_before)
        self._assert_no_type("sync_started", 0.3)
        self.assertTrue(state_path.exists())

        # Let the watcher observe one transient PPTX fingerprint, then restore
        # the episode's original PPTX before the two-sample debounce completes.
        original_pptx = self.pptx.read_bytes()
        episode_path = state_dir / "buffer-diff-episode.json"
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = state_dir / "locks" / "document" / document_id / "owner.lock"
        episode["pptxFingerprint"] = fingerprint
        with _atomic_lock(lock_path):
            self._save_pptx_body("Alternate checkpoint body.")
            self._replace_pptx_picture_bytes("green")
            self.checkpoint.write_bytes(checkpoint_bytes(
                document_id, "render", fingerprint_paths(self.qmd, self.pptx, self.assets),
            ))
            self.pptx.write_bytes(original_pptx)
            self.qmd.write_text(
                self.qmd.read_text(encoding="utf-8").replace("title: Deck", "title: QMD conflict"),
                encoding="utf-8",
            )
            from PIL import Image
            Image.new("RGB", (320, 180), "red").save(self.image)
            self._save_pptx_body("Transient conflict body.")
            transient_pptx = self.pptx.read_bytes()
            self.pptx.write_bytes(original_pptx)
            atomic_write_json(episode_path, episode, "buffer-diff-episode")
            self.pptx.write_bytes(transient_pptx)

        transient_fingerprint = hashlib.sha256(transient_pptx).hexdigest()
        deadline = time.time() + 8
        while time.time() < deadline:
            current = json.loads((state_dir / "sync-state.json").read_text(encoding="utf-8"))
            if current.get("pptxFingerprint") == transient_fingerprint:
                break
            time.sleep(0.005)
        self.assertEqual(current.get("pptxFingerprint"), transient_fingerprint,
                         "watcher must publish the first observation of the transient fingerprint")
        self.assertFalse(episode_path.exists(), "the first mismatch observation must retire the episode")
        self.pptx.write_bytes(original_pptx)
        self._next_type("sync_conflict")
        conflict = json.loads((state_dir / "conflict.json").read_text(encoding="utf-8"))
        self.assertEqual(
            {slide["slideId"] for slide in conflict["slides"]},
            set(episode["appliedSlideIds"]),
            "the returned PPTX fingerprint must produce a fresh conflict with every selected slide",
        )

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
        self.assertTrue(self._next_type("sync_reopen_requested")["autoOpen"])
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
        self.assertTrue(self._next_type("sync_reopen_requested")["autoOpen"])
        self._next("in_sync")
        self._assert_status("in_sync")

    def test_conflict_resolution_mixes_slide_choices_and_renders_selected_content(self):
        initial = self.qmd.read_text(encoding="utf-8")
        edited_qmd = initial.replace("Original body: [literal] (text), with punctuation!",
                                     "QMD selected body.")
        edited_qmd += "\n## QMD-only slide\n\nKeep this QMD slide.\n"
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(edited_qmd, encoding="utf-8")
            self._edit_pptx()
            self._replace_pptx_picture_bytes("crimson")
        conflict_event = self._next_type("sync_conflict")
        self.assertTrue(conflict_event.get("conflictId"))
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        self.assertEqual(conflict["conflictId"], conflict_event["conflictId"])
        by_id = {slide["slideId"]: slide for slide in conflict["slides"]}
        second_id = next(slide_id for slide_id, slide in by_id.items()
                         if slide["heading"] == "QMD-only slide")
        first_slide_id = next(slide_id for slide_id in by_id if slide_id != second_id)
        self.assertEqual(by_id[first_slide_id]["kind"], "both")
        self.assertIn("QMD selected body.", by_id[first_slide_id]["qmdText"])
        self.assertIn("Edited in PowerPoint", "\n".join(by_id[first_slide_id]["pptxText"]))
        self.assertEqual(by_id[second_id]["pptxText"], [])
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(), self.checkpoint.read_bytes())
        self._assert_no_type("sync_started", 0.15)

        resolution = {"conflictId": conflict["conflictId"],
                      "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
                      "choices": {first_slide_id: "pptx", second_id: "qmd"}}
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(
            json.dumps(resolution), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["conflictId"], conflict["conflictId"])
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        resolved_qmd = self.qmd.read_text(encoding="utf-8")
        self.assertIn("Edited in PowerPoint", resolved_qmd)
        self.assertIn("Keep this QMD slide.", resolved_qmd)
        self.assertIn(f'slide-id="{second_id}"', resolved_qmd)
        self.assertNotIn("QMD selected body.", resolved_qmd)
        self.assertFalse(conflict_path.exists())
        self.assertFalse((self.project / ".md-slide-tool" / "conflict-resolution.json").exists())
        self._assert_status("in_sync")

    def test_edited_merged_text_resolves_conflict_and_checkpoints_exact_qmd(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8").replace(
                "Original body: [literal] (text), with punctuation!", "QMD conflict edit."), encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        slide = conflict["slides"][0]
        self.assertIsInstance(slide["mergedText"], str)
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(), self.checkpoint.read_bytes())
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "merged"},
            "mergedTexts": {slide["slideId"]: "## Edited merged title\nUser-edited merge body."},
        }), encoding="utf-8")
        self._next_type("sync_conflict_resolved")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        resolved = self.qmd.read_bytes()
        self.assertNotEqual(resolved, before[0])
        self.assertIn(b"## Edited merged title", resolved)
        self.assertIn(b"User-edited merge body.", resolved)
        self.assertEqual(self.baseline.read_bytes(), resolved)

    def test_missing_baseline_conflict_uses_qmd_fallback_and_resolves_edited_text(self):
        self.baseline.unlink()
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8").replace(
                "Original body: [literal] (text), with punctuation!", "Fallback QMD body."), encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        slide = conflict["slides"][0]
        self.assertEqual(slide["mergedText"], "\n".join(slide["qmdText"]))
        edited_merge = f'{slide["qmdText"][0]}\n\nUser-edited fallback merge.'
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "merged"},
            "mergedTexts": {slide["slideId"]: edited_merge},
        }), encoding="utf-8")
        self._next_type("sync_conflict_resolved")
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        resolved = self.qmd.read_bytes()
        self.assertIn(b"User-edited fallback merge.", resolved)
        self.assertEqual(self.baseline.read_bytes(), resolved)

    def test_invalid_merged_resolution_keeps_conflict_and_synchronized_files(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8").replace(
                "Original body: [literal] (text), with punctuation!", "QMD conflict edit."), encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        slide_id = conflict["slides"][0]["slideId"]
        state_files = (self.qmd, self.pptx, self.assets, self.checkpoint)
        expected_bytes = tuple(path.read_bytes() for path in state_files)
        invalid_payloads = [
            {"choices": {slide_id: "merged"}},
            {"choices": {slide_id: "merged"}, "mergedTexts": {slide_id: "## S\ntext", "extra": "x"}},
            {"choices": {slide_id: "merged"}, "mergedTexts": {slide_id: "## S\n<<<<<<< QMD"}},
        ]
        for payload in invalid_payloads:
            request = {"conflictId": conflict["conflictId"],
                       "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"), **payload}
            (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(
                json.dumps(request), encoding="utf-8")
            self._next_type("sync_failed")
            self.assertEqual(tuple(path.read_bytes() for path in state_files), expected_bytes)
            self.assertTrue(conflict_path.exists())
            (self.project / ".md-slide-tool" / "conflict-resolution.json").unlink()

    def test_open_pptx_conflict_resolution_defers_render_until_unlock(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8").replace(
                "Original body: [literal] (text), with punctuation!", "QMD while open."), encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        slide_id = conflict["slides"][0]["slideId"]
        saved_pptx = self.pptx.read_bytes()
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"], "resolvedAt": datetime.now(timezone.utc).isoformat(),
            "choices": {slide_id: "pptx"},
        }), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertTrue(resolved["render_deferred"])
        self._assert_status("in_sync")
        self.assertTrue((self.project / ".md-slide-tool" / "pending-render" /
                         json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]).is_file())
        self.assertEqual(self.pptx.read_bytes(), saved_pptx)
        self._assert_no_type("sync_started", 0.2)
        lock.unlink()
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")
        self.assertNotEqual(self.pptx.read_bytes(), saved_pptx)

    def test_open_conflict_resolution_prompts_once_and_cancels_if_lock_clears(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        slide_id = conflict["slides"][0]["slideId"]
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide_id: "pptx"},
        }), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertTrue(resolved["render_deferred"])
        prompt_event = self._next_type("sync_reopen_prompt_requested")
        prompt = json.loads(self.reopen_prompt.read_text(encoding="utf-8"))
        self.assertEqual(prompt["reason"], "conflict_resolved")
        self.assertEqual(prompt_event["reason"], "conflict_resolved")
        self.assertEqual(prompt_event["requestId"], prompt["requestId"])
        self._assert_no_type("sync_reopen_prompt_requested", 0.2)

        self._write_vscode_state(dirty=True)
        lock.unlink()
        self.assertEqual(self._next_type("sync_blocked")["reason"], "qmd_dirty")
        self.assertFalse(self.reopen_prompt.exists())
        # A helper that had already consumed the prompt may write approval late;
        # the canceled request must no longer authorize a reopen.
        (self.project / ".md-slide-tool" / "reopen-approved.json").write_text(json.dumps({
            "pptxFileName": "deck.pptx", "promptRequestId": prompt["requestId"],
            "reason": "conflict_resolved",
            "approvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }), encoding="utf-8")
        self._write_vscode_state(dirty=False)
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_no_type("sync_reopen_requested", 0.2)
        self._assert_status("in_sync")

    def test_approved_open_conflict_reopens_after_deferred_render(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        slide_id = conflict["slides"][0]["slideId"]
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide_id: "pptx"},
        }), encoding="utf-8")
        self._next_type("sync_conflict_resolved")
        prompt = self._next_type("sync_reopen_prompt_requested")
        (self.project / ".md-slide-tool" / "reopen-approved.json").write_text(json.dumps({
            "pptxFileName": "deck.pptx", "promptRequestId": prompt["requestId"],
            "reason": "conflict_resolved",
            "approvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }), encoding="utf-8")

        lock.unlink()
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        reopened = self._next_type("sync_reopen_requested")
        request = json.loads(self.reopen_request.read_text(encoding="utf-8"))
        self.assertEqual(reopened["pptxFileName"], "deck.pptx")
        self.assertEqual(reopened["requestId"], request["requestId"])
        self._assert_status("in_sync")

    def test_qmd_reopen_approval_survives_conflict_and_reopens_after_render(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self.qmd.write_text(
            self.qmd.read_text(encoding="utf-8") + "\nQMD change blocked by PowerPoint.\n",
            encoding="utf-8",
        )
        self._next_type("sync_blocked")
        prompt = self._next_type("sync_reopen_prompt_requested")
        self.assertEqual(prompt["reason"], "qmd_changed")
        approval_path = self.project / ".md-slide-tool" / "reopen-approved.json"
        approval_path.write_text(json.dumps({
            "pptxFileName": "deck.pptx",
            "promptRequestId": prompt["requestId"],
            "reason": "qmd_changed",
            "approvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
        }), encoding="utf-8")

        # Model the helper saving the open deck after approval. Its save creates
        # the second side of the conflict before the deck lock is released.
        self._edit_pptx()
        lock.unlink()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(
            encoding="utf-8"))
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "qmd" for slide in conflict["slides"]},
        }), encoding="utf-8")

        resolved = self._next_type("sync_conflict_resolved")
        self.assertFalse(resolved["render_deferred"])
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        reopened = self._next_type("sync_reopen_requested")
        request = json.loads(self.reopen_request.read_text(encoding="utf-8"))
        self.assertEqual(request["pptxFileName"], "deck.pptx")
        self.assertEqual(reopened["requestId"], request["requestId"])
        self.assertFalse(request.get("autoOpen", False))
        # The helper consumes this approval after receiving the request; deleting
        # it in the watcher would race the helper and cause a second dialog.
        self.assertTrue(approval_path.is_file())
        self.assertEqual(json.loads(approval_path.read_text(encoding="utf-8"))["promptRequestId"],
                         prompt["requestId"])
        self._assert_status("in_sync")

    def test_closed_conflict_resolution_without_reopen_approval_does_not_reopen(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n",
                                encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(
            encoding="utf-8"))
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "qmd" for slide in conflict["slides"]},
        }), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertFalse(resolved["render_deferred"])
        self._next_type("sync_started")
        self._next_type("sync_succeeded")
        self._assert_no_type("sync_reopen_requested", 0.2)
        self.assertFalse(self.reopen_request.exists())
        self.assertFalse((self.project / ".md-slide-tool" / "reopen-approved.json").exists())
        self._assert_status("in_sync")

    def test_open_conflict_extra_pptx_save_returns_to_import_approval(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        slide_id = conflict["slides"][0]["slideId"]
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide_id: "pptx"},
        }), encoding="utf-8")
        self._next_type("sync_conflict_resolved")
        self._next_type("sync_reopen_prompt_requested")
        self._next("in_sync")

        # Model a further PowerPoint edit saved when the user answers Yes.
        self._write_vscode_state(dirty=False)
        self._save_pptx_body("Additional edit saved after conflict resolution.")
        lock.unlink()
        self._next("pptx_changed")
        self._next_type("sync_import_prompt_requested")
        self._assert_no_type("sync_started", 0.3)
        self.assertFalse(self.reopen_prompt.exists())

    def test_mismatched_conflict_resolution_id_leaves_conflict_untouched(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(), self.checkpoint.read_bytes())
        choices = {slide["slideId"]: "qmd" for slide in conflict["slides"]}
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": "stale-conflict-id", "resolvedAt": datetime.now(timezone.utc).isoformat(),
            "choices": choices,
        }), encoding="utf-8")
        self._assert_no_type("sync_conflict_resolved", 0.3)
        self.assertEqual((self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(),
                          self.checkpoint.read_bytes()), before)
        self.assertTrue(conflict_path.exists())

    def test_invalid_conflict_resolution_reports_failure_without_writes(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        conflict_before = conflict_path.read_bytes()
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(), self.checkpoint.read_bytes())
        resolution_path = self.project / ".md-slide-tool" / "conflict-resolution.json"
        resolution_path.write_text("{invalid", encoding="utf-8")
        failed = self._next_type("sync_failed")
        self.assertEqual(failed["phase"], "conflict_resolution")
        self.assertEqual((self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(),
                          self.checkpoint.read_bytes()), before)
        self.assertEqual(conflict_path.read_bytes(), conflict_before)
        self.assertEqual(resolution_path.read_text(encoding="utf-8"), "{invalid")
        self._assert_no_type("sync_started", 0.15)

    def test_trial_import_fallback_still_publishes_non_resolvable_conflict_record(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx(unsupported=True)
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(), self.checkpoint.read_bytes())
        conflict_event = self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        self.assertEqual(conflict["conflictId"], conflict_event["conflictId"])
        self.assertEqual(conflict["slides"], [])
        self.assertEqual((self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(),
                          self.checkpoint.read_bytes()), before)
        self._assert_no_type("sync_started", 0.15)

    def test_whole_resolution_rechecks_stored_conflict_slides_under_lock(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n",
                                encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")

        conflict_path = self.project / ".md-slide-tool" / "conflict.json"
        stored_conflict = json.loads(conflict_path.read_text(encoding="utf-8"))
        self.assertTrue(stored_conflict["slides"])
        before = (self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(),
                  self.checkpoint.read_bytes())

        # Model a conflict episode replacement between initial validation and lock acquisition:
        # the caller has an empty-diff record, while the lock-protected state has a slide diff.
        resolution = {
            "conflictId": stored_conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "source": "qmd",
        }
        resolution_path = self.project / ".md-slide-tool" / "conflict-whole-resolution.json"
        resolution_path.write_text(json.dumps(resolution), encoding="utf-8")
        accepted = apply_qmd_conflict_resolution(
            self.project, self.qmd, self.pptx, self.assets, document_id,
            {**stored_conflict, "slides": []}, resolution,
            fingerprint_paths(self.qmd, self.pptx, self.assets), False,
        )

        self.assertFalse(accepted)
        self.assertEqual((self.qmd.read_bytes(), self.pptx.read_bytes(), self.assets.read_bytes(),
                          self.checkpoint.read_bytes()), before)
        self.assertTrue(conflict_path.exists())
        self.assertTrue(resolution_path.exists())
        self.assertTrue(json.loads(conflict_path.read_text(encoding="utf-8"))["slides"])
        self._assert_no_type("sync_started", 0.2)

    def test_conflict_resolution_retries_after_qmd_dirty_gate_clears(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        self._write_vscode_state(dirty=True)
        (self.project / ".md-slide-tool" / "conflict-resolution.json").write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "qmd" for slide in conflict["slides"]},
        }), encoding="utf-8")
        failed = self._next_type("sync_failed")
        self.assertEqual(failed["phase"], "conflict_resolution")
        self._write_vscode_state(dirty=False)
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["conflictId"], conflict["conflictId"])
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")

    def test_conflict_resolution_read_error_is_reported_and_retried(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        resolution_path = self.project / ".md-slide-tool" / "conflict-resolution.json"
        resolution_path.mkdir()
        failed = self._next_type("sync_failed")
        self.assertEqual(failed["phase"], "conflict_resolution")
        self.assertIsNone(self.process.poll(), "transient resolution read failure must not stop the watcher")
        resolution_path.rmdir()
        resolution_path.write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "qmd" for slide in conflict["slides"]},
        }), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["conflictId"], conflict["conflictId"])
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")

    def test_invalid_utf8_resolution_is_reported_without_stopping_watcher(self):
        document_id = json.loads(self.assets.read_text(encoding="utf-8"))["documentId"]
        lock_path = self.project / ".md-slide-tool" / "locks" / "document" / document_id / "owner.lock"
        with _atomic_lock(lock_path):
            self.qmd.write_text(self.qmd.read_text(encoding="utf-8") + "\nQMD conflict.\n", encoding="utf-8")
            self._edit_pptx()
        self._next_type("sync_conflict")
        conflict = json.loads((self.project / ".md-slide-tool" / "conflict.json").read_text(encoding="utf-8"))
        resolution_path = self.project / ".md-slide-tool" / "conflict-resolution.json"
        resolution_path.write_bytes(b"\xff\xfe\x80")
        failed = self._next_type("sync_failed")
        self.assertEqual(failed["phase"], "conflict_resolution")
        self.assertIsNone(self.process.poll(), "invalid UTF-8 must not stop the watcher")
        self.assertTrue((self.project / ".md-slide-tool" / "conflict.json").is_file())
        resolution_path.write_text(json.dumps({
            "conflictId": conflict["conflictId"],
            "resolvedAt": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
            "choices": {slide["slideId"]: "qmd" for slide in conflict["slides"]},
        }), encoding="utf-8")
        resolved = self._next_type("sync_conflict_resolved")
        self.assertEqual(resolved["conflictId"], conflict["conflictId"])
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self._assert_status("in_sync")


    def test_pptx_lock_allows_snapshot_import_then_runs_deferred_render_after_unlock(self):
        lock = self.project / "~$deck.pptx"
        lock.write_text("", encoding="utf-8")
        self._edit_pptx()
        saved_pptx = self.pptx.read_bytes()
        started = self._next_type("sync_started")
        self.assertEqual(started["judgment"], "pptx_changed")
        self.assertEqual(started["phase"], "import")
        self._next_type("sync_succeeded")
        self.assertTrue(lock.exists())
        self.assertEqual(self.pptx.read_bytes(), saved_pptx)
        self.assertIn(r"Edited in PowerPoint\.", self.qmd.read_text(encoding="utf-8"))
        self._assert_status("in_sync")
        self._assert_no_type("sync_reopen_prompt_requested", 0.15)
        self.assertFalse(self.reopen_prompt.exists())

        lock.unlink()
        self.assertEqual(self._next_type("sync_started")["phase"], "render")
        self._next_type("sync_succeeded")
        self.assertNotEqual(self.pptx.read_bytes(), saved_pptx)
        self.assertFalse(self.reopen_request.exists())
        self._assert_no_type("sync_reopen_requested", 0.1)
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
