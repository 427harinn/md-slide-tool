import json
import os
import base64
import io
import importlib.util
import ctypes
import hashlib
import re
import tempfile
import time
import unittest
import subprocess
import sys
import types
from zipfile import ZipFile
from xml.etree import ElementTree
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL_TYPE
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN

SERVER_PATH = Path(__file__).parents[1] / "mcp" / "server.py"
EXPORT_PATH = Path(__file__).parents[1] / "mcp" / "export_powerpoint.py"
SPEC = importlib.util.spec_from_file_location("slide_mcp_server", SERVER_PATH)
server = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(server)


class McpServerUnitTests(unittest.TestCase):
    def test_export_rejects_invalid_page_lists_before_lock_or_write(self):
        for pages, message in (([], "non-empty"), ([1, 1], "duplicates"), ([True], "integer"), ([1.5], "integer")):
            with self.subTest(pages=pages), self.assertRaisesRegex(server.DeckError, message):
                server.deck_export("a" * 32, "png", pages)
        with self.assertRaisesRegex(server.DeckError, "format"):
            server.deck_export("a" * 32, "jpg")

    def test_m7_warning_projection_keeps_unknowns_and_known_fields(self):
        with tempfile.TemporaryDirectory() as temporary:
            qmd = Path(temporary) / "deck.qmd"
            qmd.write_text(
                '---\nmd-slide-tool-format: freeform-v1\n---\n\n## Page {slide-id="slide-a"}\n',
                encoding="utf-8",
            )
            details = server._project_warning_details([
                "M7-WARNING: slide 1: element item has unknown key 'mystery'; ignored",
                "M7-WARNING: something not structured",
            ], qmd)
        self.assertEqual(details[0], {
            "code": "unknown_element_key", "message": "slide 1: element item has unknown key 'mystery'; ignored",
            "page": 1, "slide_id": "slide-a", "element_id": "item", "severity": "warning",
        })
        self.assertEqual(details[1]["code"], "legacy_warning")
        self.assertIsNone(details[1]["page"])

    def test_m7_warning_projection_uses_configured_slide_level(self):
        with tempfile.TemporaryDirectory() as temporary:
            qmd = Path(temporary) / "deck.qmd"
            qmd.write_text(
                '---\nmd-slide-tool-format: freeform-v1\nformat:\n  pptx:\n    slide-level: 1\n---\n\n'
                '# First {slide-id="first"}\n\n## Nested heading\n\n# Second {slide-id="second"}\n',
                encoding="utf-8",
            )
            details = server._project_warning_details([
                "M7-WARNING: slide 2: element item has unknown key 'mystery'; ignored",
            ], qmd)
        self.assertEqual(details[0]["page"], 2)
        self.assertEqual(details[0]["slide_id"], "second")

    def test_new_operational_tools_are_registered(self):
        self.assertEqual(len(server.mcp._tool_manager._tools), 14)
        self.assertIn("read-only", server.deck_assets.__doc__)
        self.assertIn("saved-PPTX", server.deck_export.__doc__)
        export_schema = server.mcp._tool_manager.get_tool("deck_export").parameters
        self.assertEqual(set(export_schema["properties"]), {"deck_id", "format", "pages"})

    def test_deck_assets_groups_required_refs_and_marks_unreferenced_candidates(self):
        from PIL import Image

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "b" * 32
            deck = root / f"mcp-Assets--{deck_id}"
            (deck / "images").mkdir(parents=True)
            Image.new("RGB", (3, 3), "white").save(deck / "images" / "used.png")
            Image.new("RGB", (3, 3), "blue").save(deck / "images" / "candidate.png")
            (deck / "images" / "corrupt.png").write_bytes(b"not a png")
            qmd = deck / "deck.qmd"
            qmd.write_text(
                '---\nmd-slide-tool-format: freeform-v1\n---\n\n'
                '## One {slide-id="s1"}\n```slide-elements\n- {id: img-1, type: image, x: 1, y: 1, w: 2, h: 2, src: used.png}\n```\n\n'
                '## Two {slide-id="s2"}\n```slide-elements\n- {id: img-2, type: image, x: 1, y: 1, w: 2, h: 2, src: used.png}\n- {id: absent, type: image, x: 1, y: 1, w: 2, h: 2, src: missing.png}\n- {id: corrupt, type: image, x: 1, y: 1, w: 2, h: 2, src: corrupt.png}\n- {id: unsupported, type: image, x: 1, y: 1, w: 2, h: 2, src: bad.svg}\n- {id: unsafe, type: image, x: 1, y: 1, w: 2, h: 2, src: ../outside.png}\n```\n',
                encoding="utf-8",
            )
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            slot_slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            slot_slide.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(0.5)).text = "画像スロット：hero\nDemo slot"
            presentation.save(deck / "deck.pptx")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            before = {path.name: hashlib.sha256(path.read_bytes()).hexdigest()
                      for path in (deck / "images").iterdir()}
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root):
                result = server.deck_assets(deck_id)
            after = {path.name: hashlib.sha256(path.read_bytes()).hexdigest()
                     for path in (deck / "images").iterdir()}
        self.assertEqual(before, after)
        used = next(asset for asset in result["assets"] if asset["key"] == "used.png")
        self.assertEqual(used["priority"], "required")
        self.assertEqual(used["asset_status"], "registered")
        self.assertEqual([reference["page"] for reference in used["references"]], [1, 2])
        self.assertEqual([reference["slide_id"] for reference in used["references"]], ["s1", "s2"])
        missing = next(asset for asset in result["assets"] if asset["key"] == "missing.png")
        self.assertEqual(missing["asset_status"], "missing")
        candidate = next(asset for asset in result["assets"] if asset["key"] == "candidate.png")
        self.assertEqual((candidate["reference_state"], candidate["priority"]), ("unreferenced", "unknown"))
        invalid = [asset for asset in result["assets"] if asset["asset_status"] == "invalid"]
        self.assertEqual({asset["key"] for asset in invalid}, {"corrupt.png", "bad.svg", "invalid:../outside.png"})
        self.assertEqual({asset["key"]: asset["invalid_reason"] for asset in invalid},
                         {"corrupt.png": "unreadable", "bad.svg": "unsupported_format",
                          "invalid:../outside.png": "unsafe_path"})
        slot = next(asset for asset in result["assets"] if asset["key"] == "slot:hero@page:2")
        self.assertEqual((slot["asset_status"], slot["priority"]), ("missing", "unknown"))

    def test_deck_assets_rejects_external_images_symlink_before_scanning(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "e" * 32
            deck = root / f"mcp-Assets--{deck_id}"
            deck.mkdir()
            outside = root / "outside"
            outside.mkdir()
            (outside / "secret.png").write_bytes(b"must-not-be-read")
            try:
                (deck / "images").symlink_to(outside, target_is_directory=True)
            except (OSError, NotImplementedError) as exc:
                self.skipTest(f"directory symlinks unavailable: {exc}")
            (deck / "deck.qmd").write_text("## Slide\n", encoding="utf-8")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root):
                with self.assertRaisesRegex(server.DeckError, "deck images directory must be a normal subdirectory of the deck"):
                    server.deck_assets(deck_id)
            self.assertTrue((outside / "secret.png").is_file())

    def test_deck_assets_legacy_reference_has_qmd_position_not_final_page(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "f" * 32
            deck = root / f"mcp-Assets--{deck_id}"
            deck.mkdir()
            (deck / "deck.qmd").write_text("---\ntitle: Legacy\n---\n\n## Body\n```slide-elements\n- {id: missing-image, type: image, src: missing.png, x: 1, y: 1, w: 2, h: 1}\n```\n", encoding="utf-8")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root):
                result = server.deck_assets(deck_id)
            reference = result["assets"][0]["references"][0]
            self.assertIsNone(reference["page"])
            self.assertEqual(reference["qmd_reference_position"], {"slide_ordinal": 1})

    def test_missing_image_warning_projects_known_page_and_element_once(self):
        with tempfile.TemporaryDirectory() as temporary:
            qmd = Path(temporary) / "deck.qmd"
            qmd.write_text("---\nmd-slide-tool-format: freeform-v1\n---\n\n## Slide {slide-id=\"slide-known\"}\n```slide-elements\n- {id: image-known, type: image, src: missing.png, x: 1, y: 1, w: 2, h: 1}\n```\n", encoding="utf-8")
            warning = "image file missing or unsupported (PNG/JPG required): missing.png"
            details = server._project_warning_details([warning, warning], qmd)
        self.assertEqual([(item["page"], item["slide_id"], item["element_id"], item["code"]) for item in details],
                         [(1, "slide-known", "image-known", "image_missing"),
                          (None, None, None, "legacy_warning")])

    def test_render_warning_diagnostics_require_matching_qmd_and_pptx_generation(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            projects = root / "projects"
            projects.mkdir()
            folder = projects / ("mcp-Example--" + "a" * 32)
            folder.mkdir()
            qmd, pptx = folder / "deck.qmd", folder / "deck.pptx"
            qmd.write_text("---\nmd-slide-tool-format: freeform-v1\n---\n\n## Slide {slide-id=\"slide-one\"}\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(pptx)
            (folder / "deck.json").write_text(json.dumps({"deck_id": "a" * 32}), encoding="utf-8")
            previews = folder / "previews"
            previews.mkdir()
            from PIL import Image
            image = previews / "slide-0001.png"
            Image.new("RGB", (16, 10), "white").save(image)
            metadata = json.loads((folder / "deck.json").read_text(encoding="utf-8"))
            metadata.update({"last_warnings": ["M7-WARNING: slide 1: element old extends beyond slide bounds"],
                             "last_warning_details": [], "diagnostics_qmd_sha256": "old-qmd",
                             "diagnostics_pptx_sha256": "old-pptx"})
            (folder / "deck.json").write_text(json.dumps(metadata), encoding="utf-8")
            def report():
                return json.loads(server._render_deck("a" * 32)[0].text)
            with patch.object(server, "_read_deck", return_value=(folder, metadata, qmd)), patch.object(server, "_powerpoint_export", return_value=[image]):
                stale = report()
                current_metadata = json.loads((folder / "deck.json").read_text(encoding="utf-8"))
                current_metadata.update({"diagnostics_qmd_sha256": server._sha256(qmd),
                                         "diagnostics_pptx_sha256": server._sha256(pptx)})
                (folder / "deck.json").write_text(json.dumps(current_metadata), encoding="utf-8")
                metadata.clear(); metadata.update(current_metadata)
                same_sha = report()
                same_sha_again = report()
                pptx.write_bytes(pptx.read_bytes() + b"manual-save")
                manual_save = report()
            self.assertEqual(stale["overflow_evaluation"]["state"], "stale")
            self.assertEqual(stale["warning_state"], "stale_or_unavailable")
            self.assertEqual(stale["warnings"], ["M7-WARNING: slide 1: element old extends beyond slide bounds"])
            self.assertEqual((same_sha["warning_state"], same_sha_again["warning_state"]), ("current", "current"))
            self.assertEqual(manual_save["warning_state"], "stale_or_unavailable")
            self.assertEqual(manual_save["overflow_evaluation"]["state"], "stale")

    def test_deck_export_publishes_selected_original_page_names_and_source_hash(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "c" * 32
            deck = root / f"mcp-Export--{deck_id}"
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text("## Slide\n", encoding="utf-8")
            pptx = deck / "deck.pptx"
            presentation = Presentation()
            for _ in range(3):
                presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(pptx)
            expected_hash = hashlib.sha256(pptx.read_bytes()).hexdigest()
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")

            def write_selected(_deck, _pptx, *, output_dir, export_format, pages, clear_existing):
                self.assertEqual((export_format, pages, clear_existing), ("png", [1, 3], False))
                files = []
                for page in pages:
                    path = output_dir / f"slide-{page:04d}.png"
                    path.write_bytes(b"png-data-" + str(page).encode())
                    files.append(path)
                return files

            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root), \
                 patch.object(server, "_powerpoint_export", side_effect=write_selected):
                result = server.deck_export(deck_id, "png", [3, 1])
            self.assertEqual(result["source_pptx_sha256"], expected_hash)
            self.assertEqual(result["pages"], [1, 3])
            self.assertEqual([Path(item["path"]).name for item in result["files"]],
                             ["slide-0001.png", "slide-0003.png"])

    def test_deck_export_failure_does_not_publish_partial_files(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "d" * 32
            deck = root / f"mcp-Export--{deck_id}"
            deck.mkdir()
            (deck / "deck.qmd").write_text("## Slide\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(deck / "deck.pptx")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            source_hash = hashlib.sha256((deck / "deck.pptx").read_bytes()).hexdigest()
            destination = deck / "exports" / source_hash[:12] / "png" / "all"
            destination.mkdir(parents=True)
            previous = destination / "slide-0001.png"
            previous.write_bytes(b"previous-export")
            previews = deck / "previews"
            previews.mkdir()
            old_preview = previews / "slide-0001.png"
            old_preview.write_bytes(b"previous-preview")
            previous_hash = hashlib.sha256(previous.read_bytes()).hexdigest()
            preview_hash = hashlib.sha256(old_preview.read_bytes()).hexdigest()
            qmd_hash = hashlib.sha256((deck / "deck.qmd").read_bytes()).hexdigest()

            def write_then_fail(_deck, _pptx, *, output_dir, **_kwargs):
                (output_dir / "slide-0001.png").write_bytes(b"partial-new-preview")
                raise server.StageError("powerpoint_export", "COM unavailable after first staged page")

            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root), \
                 patch.object(server, "_powerpoint_export", side_effect=write_then_fail):
                with self.assertRaisesRegex(server.StageError, "after first staged page"):
                    server.deck_export(deck_id, "png")
            self.assertEqual(hashlib.sha256(previous.read_bytes()).hexdigest(), previous_hash)
            self.assertEqual(hashlib.sha256(old_preview.read_bytes()).hexdigest(), preview_hash)
            self.assertEqual(hashlib.sha256((deck / "deck.pptx").read_bytes()).hexdigest(), source_hash)
            self.assertEqual(hashlib.sha256((deck / "deck.qmd").read_bytes()).hexdigest(), qmd_hash)
            self.assertFalse(list((deck / "exports").glob(".staging-*")))
            self.assertEqual(list(destination.iterdir()), [previous])

    def test_deck_export_render_failed_refuses_before_staging_or_helper(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "7" * 32
            deck = root / f"mcp-Export--{deck_id}"
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text("## Updated\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(deck / "deck.pptx")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id, "render_failed": True,
                "rendered_qmd_sha256": hashlib.sha256(b"old qmd").hexdigest()}), encoding="utf-8")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root), \
                 patch.object(server, "_powerpoint_export") as exporter:
                with self.assertRaisesRegex(server.DeckError, "no matching successful render"):
                    server.deck_export(deck_id, "png")
            exporter.assert_not_called()
            self.assertFalse((deck / "exports").exists())

    def test_deck_export_rejects_external_output_symlink_before_render(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "6" * 32
            deck = root / f"mcp-Export--{deck_id}"
            deck.mkdir()
            outside = root / "outside"
            outside.mkdir()
            (deck / "deck.qmd").write_text("## Slide\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(deck / "deck.pptx")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            try:
                (deck / "exports").symlink_to(outside, target_is_directory=True)
            except (OSError, NotImplementedError) as exc:
                self.skipTest(f"directory symlinks unavailable: {exc}")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root), \
                 patch.object(server, "_powerpoint_export") as exporter:
                with self.assertRaises(server.DeckError):
                    server.deck_export(deck_id, "png")
            exporter.assert_not_called()
            self.assertEqual(list(outside.iterdir()), [])

    def test_deck_export_selected_pdf_preserves_order_count_and_sources(self):
        from pypdf import PdfReader, PdfWriter
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "9" * 32
            deck = root / f"mcp-Export--{deck_id}"
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text("## Slide\n", encoding="utf-8")
            presentation = Presentation()
            for _ in range(3):
                presentation.slides.add_slide(presentation.slide_layouts[6])
            pptx = deck / "deck.pptx"
            presentation.save(pptx)
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            before_qmd, before_pptx = hashlib.sha256(qmd.read_bytes()).hexdigest(), hashlib.sha256(pptx.read_bytes()).hexdigest()

            def write_selected(_deck, _pptx, *, output_dir, export_format, pages, clear_existing):
                self.assertEqual((export_format, pages, clear_existing), ("pdf", [1, 3], False))
                path = output_dir / "selected.pdf"
                writer = PdfWriter()
                writer.add_blank_page(width=111, height=222)
                writer.add_blank_page(width=333, height=444)
                with path.open("wb") as stream:
                    writer.write(stream)
                return [path]

            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root), \
                 patch.object(server, "LEGACY_DECKS_ROOT", root), patch.object(server, "_powerpoint_export", side_effect=write_selected):
                result = server.deck_export(deck_id, "pdf", [3, 1])
            output = deck / result["files"][0]["path"]
            reader = PdfReader(str(output))
            self.assertEqual(result["pages"], [1, 3])
            self.assertEqual(len(reader.pages), 2)
            self.assertEqual([float(page.mediabox.width) for page in reader.pages], [111, 333])
            self.assertEqual(hashlib.sha256(qmd.read_bytes()).hexdigest(), before_qmd)
            self.assertEqual(hashlib.sha256(pptx.read_bytes()).hexdigest(), before_pptx)

    def test_deck_export_rejects_out_of_range_before_creating_exports(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_id = "8" * 32
            deck = root / f"mcp-Export--{deck_id}"
            deck.mkdir()
            (deck / "deck.qmd").write_text("## Slide\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(deck / "deck.pptx")
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id}), encoding="utf-8")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "PROJECTS_ROOT", root), \
                 patch.object(server, "_powerpoint_export") as export:
                with self.assertRaisesRegex(server.DeckError, "outside 1..1"):
                    server.deck_export(deck_id, "png", [2])
            export.assert_not_called()
            self.assertFalse((deck / "exports").exists())

    def test_template_info_imports_freeform_helpers_without_scripts_on_path(self):
        script = r"""
import importlib.util
import json
import sys
from pathlib import Path

server_path = Path(sys.argv[1])
scripts_path = str(server_path.parents[1] / "scripts")
spec = importlib.util.spec_from_file_location("fresh_slide_mcp_server", server_path)
server = importlib.util.module_from_spec(spec)
spec.loader.exec_module(server)
assert scripts_path not in sys.path
results = {template_id: server._template_info(template_id)["template_id"]
           for template_id in ("company_blue", "waves_blue", "garden_green")}
print(json.dumps(results))
"""
        result = subprocess.run(
            [sys.executable, "-c", script, str(SERVER_PATH)],
            cwd=SERVER_PATH.parents[1],
            text=True,
            capture_output=True,
            check=True,
        )
        self.assertEqual(
            json.loads(result.stdout),
            {
                "company_blue": "company_blue",
                "waves_blue": "waves_blue",
                "garden_green": "garden_green",
            },
        )

    def test_complete_qmd_input_keeps_metadata_and_removes_front_matter(self):
        title, subtitle, body = server._normalize_qmd_input(
            '---\ntitle: "Imported title"\nsubtitle: Preserved\nformat:\n  pptx:\n    slide-level: 2\n---\n\n## Page\nText\n', "", ""
        )
        self.assertEqual((title, subtitle, body), ("Imported title", "Preserved", "\n## Page\nText\n"))

    def test_design_check_blocks_body_next_to_elements_but_allows_elements_only(self):
        with tempfile.TemporaryDirectory() as temporary:
            qmd = Path(temporary) / "deck.qmd"
            fence = "```slide-elements\n- id: t\n  type: text\n  text: Title\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n"
            qmd.write_text("---\nmd-slide-tool-format: freeform-v1\n---\n\n## Cover\n\nNarrative line\n\n" + fence, encoding="utf-8")
            check = server._design_check(qmd, "freeform", 1)
            self.assertEqual(check["state"], "blocked")
            self.assertEqual(check["issues"][0]["code"], "body_with_slide_elements")
            qmd.write_text("---\nmd-slide-tool-format: freeform-v1\n---\n\n## Cover\n\n" + fence, encoding="utf-8")
            self.assertEqual(server._design_check(qmd, "freeform", 1)["state"], "passed")
            self.assertEqual(server._design_check(qmd, "legacy", 1)["state"], "accepted_simple")

    def test_normalize_qmd_input_precedence_crlf_and_doubled_front_matter(self):
        # Explicit arguments win over front matter; unspecified (None)
        # arguments take the front-matter values so a title edited inside
        # complete QMD is not silently dropped on deck_update.
        complete = '---\r\ntitle: "From front matter"\r\nsubtitle: Sub\r\n---\r\n\r\n## Page\r\n'
        self.assertEqual(
            server._normalize_qmd_input(complete, None, None),
            ("From front matter", "Sub", "\r\n## Page\r\n"),
        )
        self.assertEqual(server._normalize_qmd_input(complete, "Explicit", None)[0], "Explicit")
        # Body-only input is untouched and unspecified metadata stays None.
        self.assertEqual(server._normalize_qmd_input("## Page\nText\n", None, None), (None, None, "## Page\nText\n"))
        # An already-doubled file is stripped back to a single body.
        doubled = '---\ntitle: "T"\n---\n\n---\ntitle: "T"\n---\n\n## Page\n'
        self.assertEqual(server._normalize_qmd_input(doubled, None, None), ("T", None, "\n## Page\n"))

    def test_body_with_elements_incomplete_then_same_deck_update_success(self):
        fence = "```slide-elements\n- {id: t, type: text, text: Title, x: 1, y: 1, w: 5, h: 1}\n```\n"
        body_with_text = "## Cover\n\nNarrative line\n\n" + fence
        fixed_body = "## Cover\n\n" + fence

        def render_summary(deck_id):
            deck_dir, _metadata, qmd = server._read_deck(deck_id)
            template = Path(__file__).parents[1] / "mcp" / "templates" / "company_blue" / "template.pptx"
            import shutil
            shutil.copy2(template, qmd.with_suffix(".pptx"))
            body = server._parse_qmd(qmd.read_text(encoding="utf-8"))[2]
            wanted = max(1, len(re.findall(r"(?m)^##\s+", body)))
            presentation = Presentation(str(qmd.with_suffix(".pptx")))
            while len(presentation.slides) > wanted:
                slide_id = presentation.slides[-1].slide_id
                for index, slide in enumerate(presentation.slides):
                    if slide.slide_id == slide_id:
                        r_id = presentation.slides._sldIdLst[index].rId
                        presentation.part.drop_rel(r_id)
                        del presentation.slides._sldIdLst[index]
                        break
            presentation.save(str(qmd.with_suffix(".pptx")))
            preview = deck_dir / "slide-0001.png"
            preview.write_bytes(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8Xw8AAwMCAO+ip1sAAAAASUVORK5CYII="))
            with patch.object(server, "_powerpoint_export", return_value=[preview]):
                return server._render_deck(deck_id)

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_run_render", side_effect=render_summary):
                # Complete QMD (front matter included) is accepted on
                # deck_render without doubling the front matter, and the
                # narrative line beside the elements blocks as incomplete.
                complete = '---\ntitle: "Overlap"\nsubtitle: "S"\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n' + body_with_text
                created = server.deck_render("company_blue", "Overlap", "Overlap", "S", complete)
                summary = json.loads(created[0].text)
                self.assertEqual(summary["status"], "incomplete")
                self.assertEqual(summary["design_check"]["issues"][0]["code"], "body_with_slide_elements")
                self.assertIsNotNone(summary["design_warning"])
                deck_dir = next(root.glob("mcp-Overlap--*"))
                qmd = deck_dir / "deck.qmd"
                saved = qmd.read_text(encoding="utf-8")
                self.assertEqual(saved.count("md-slide-tool-format:"), 1)
                # The body is preserved in the saved draft for correction.
                self.assertIn("Narrative line", saved)

                # Fixing the same deck_id with complete QMD whose front
                # matter renames the deck succeeds and keeps one front
                # matter block with the new title.
                fixed_complete = '---\ntitle: "Renamed"\nsubtitle: "S2"\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n' + fixed_body
                fixed = server.deck_update(summary["deck_id"], fixed_complete)
                fixed_summary = json.loads(fixed[0].text)
                self.assertEqual(fixed_summary["deck_id"], summary["deck_id"])
                self.assertEqual(fixed_summary["status"], "success")
                self.assertEqual(fixed_summary["design_check"]["state"], "passed")
                self.assertIsNone(fixed_summary["design_warning"])
                saved = qmd.read_text(encoding="utf-8")
                self.assertEqual(saved.count("md-slide-tool-format:"), 1)
                self.assertEqual(server._parse_qmd(saved)[:2], ("Renamed", "S2"))

    def test_run_capture_decodes_utf8_stderr(self):
        result = server._run_capture([
            sys.executable, "-c", "import sys; sys.stderr.buffer.write('日本語エラー'.encode('utf-8'))"
        ], timeout=5)
        self.assertEqual(result.stderr, "日本語エラー")

    def test_render_in_container_handles_missing_output(self):
        result = types.SimpleNamespace(returncode=2, stdout=None, stderr=None)
        with patch.object(server, "_ensure_container", return_value=["docker"]), \
             patch.object(server, "_container_qmd_path", return_value="/work/deck.qmd"), \
             patch.object(server, "_run_capture", return_value=result):
            with self.assertRaises(server.StageError) as caught:
                server._render_in_container(Path("deck.qmd"))
        self.assertEqual(caught.exception.stage, "render")
        self.assertEqual(caught.exception.stderr_tail, "")

    def test_render_in_container_routes_separated_mode_through_composer(self):
        with tempfile.TemporaryDirectory() as directory:
            qmd = Path(directory) / "deck.qmd"
            qmd.write_text("---\nmd-slide-tool-format: separated-v1\n---\n", encoding="utf-8")
            result = types.SimpleNamespace(returncode=0, stdout='{"status":"success"}', stderr="")
            with (
                patch.object(server, "_ensure_container", return_value=["docker", "exec"]),
                patch.object(server, "_container_qmd_path", side_effect=lambda path: f"/work/{path.name}"),
                patch.object(server, "_run_capture", return_value=result) as run,
            ):
                server._render_in_container(qmd)
            command = run.call_args.args[0]
            self.assertEqual(command[3], "/work/scripts/separated_content_design.py")
            self.assertEqual(command[command.index("--design") + 1], "/work/deck.design.yaml")
            self.assertEqual(command[command.index("--output") + 1], "/work/deck.pptx")

    def test_template_info_documents_double_quoted_yaml_newlines(self):
        contract = server._template_info("company_blue")["element_contract"]
        text = contract["text_newlines"]
        self.assertIn(r"Heading\nBody", text)
        self.assertIn(r"\\ (backslash)", text)
        self.assertIn(r'\" (quote)', text)
        self.assertIn(r"\t (tab)", text)
        self.assertIn("undefined escape sequences are invalid YAML", text)
        self.assertNotIn("a backslash followed by other characters is invalid", text)

    def test_powerpoint_export_passes_utf8_environment_and_decoder(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            image_dir = deck_dir / "previews"
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            pptx_path = deck_dir / "deck.pptx"
            presentation.save(pptx_path)
            def communicate(timeout):
                image_dir.mkdir(exist_ok=True)
                (image_dir / "slide-0001.png").write_bytes(b"png")
                return "", ""
            process = types.SimpleNamespace(communicate=communicate, returncode=0)
            with patch.dict(os.environ, {"MCP_TEST_KEEP": "present"}), \
                 patch.object(server.subprocess, "Popen", return_value=process) as popen, \
                 patch.object(server, "_attach_windows_job"):
                result = server._powerpoint_export(deck_dir, pptx_path)
        self.assertEqual(len(result), 1)
        kwargs = popen.call_args.kwargs
        self.assertEqual(kwargs["encoding"], "utf-8")
        self.assertEqual(kwargs["errors"], "replace")
        self.assertEqual(kwargs["env"]["PYTHONIOENCODING"], "utf-8")
        self.assertEqual(kwargs["env"]["MCP_TEST_KEEP"], "present")

    def test_powerpoint_export_keeps_materials_and_writes_only_to_previews(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            pptx_path = deck_dir / "deck.pptx"
            presentation.save(pptx_path)
            material_dir = deck_dir / "images"
            material_dir.mkdir()
            material_bytes = {
                "slide-0001.png": b"user material with preview-like name",
                "photo.jpg": b"jpg material",
                "unused.png": b"unreferenced material",
            }
            for name, content in material_bytes.items():
                (material_dir / name).write_bytes(content)
            preview_dir = deck_dir / "previews"

            def communicate(timeout):
                preview_dir.mkdir(exist_ok=True)
                (preview_dir / "slide-0001.png").write_bytes(b"generated preview")
                return "", ""

            process = types.SimpleNamespace(communicate=communicate, returncode=0)
            with patch.object(server.subprocess, "Popen", return_value=process) as popen, \
                 patch.object(server, "_attach_windows_job"):
                result = server._powerpoint_export(deck_dir, pptx_path)

            self.assertEqual([path.parent for path in result], [preview_dir])
            self.assertEqual([path.name for path in result], ["slide-0001.png"])
            self.assertEqual({path.name: path.read_bytes() for path in material_dir.iterdir()}, material_bytes)
            self.assertEqual(Path(popen.call_args.args[0][3]), preview_dir)

    def test_powerpoint_export_rejects_successful_partial_output(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.slides.add_slide(presentation.slide_layouts[6])
            pptx_path = deck_dir / "deck.pptx"
            presentation.save(pptx_path)
            preview_dir = deck_dir / "previews"

            def communicate(timeout=None):
                preview_dir.mkdir(exist_ok=True)
                (preview_dir / "slide-0001.png").write_bytes(b"only first slide")
                return "", ""

            process = types.SimpleNamespace(communicate=communicate, returncode=0)
            with patch.object(server.subprocess, "Popen", return_value=process), \
                 patch.object(server, "_attach_windows_job"):
                with self.assertRaises(RuntimeError):
                    server._powerpoint_export(deck_dir, pptx_path)

    def test_powerpoint_export_rejects_symlink_preview_directory_without_touching_materials(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            image_dir = deck_dir / "images"
            image_dir.mkdir()
            material = image_dir / "slide-0001.png"
            material.write_bytes(b"registered material")
            before = hashlib.sha256(material.read_bytes()).hexdigest()
            real_is_symlink = Path.is_symlink

            def is_symlink(path):
                return path.name == "previews" or real_is_symlink(path)

            with patch.object(Path, "is_symlink", autospec=True, side_effect=is_symlink), \
                 patch.object(server.subprocess, "Popen") as popen:
                with self.assertRaisesRegex(server.DeckError, "previews directory must be a normal subdirectory"):
                    server._powerpoint_export(deck_dir, deck_dir / "deck.pptx")

            self.assertEqual(hashlib.sha256(material.read_bytes()).hexdigest(), before)
            self.assertEqual([path.name for path in image_dir.iterdir()], ["slide-0001.png"])
            popen.assert_not_called()

    def test_powerpoint_export_rejects_real_windows_junction_without_touching_materials(self):
        if os.name != "nt":
            self.skipTest("Windows junction creation requires Windows")
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            image_dir = deck_dir / "images"
            image_dir.mkdir()
            material = image_dir / "slide-0001.png"
            material.write_bytes(b"registered material")
            before = hashlib.sha256(material.read_bytes()).hexdigest()
            preview_dir = deck_dir / "previews"
            command = (
                f"New-Item -ItemType Junction -Path '{str(preview_dir).replace(chr(39), chr(39) * 2)}' "
                f"-Target '{str(image_dir).replace(chr(39), chr(39) * 2)}' | Out-Null"
            )
            try:
                result = subprocess.run(
                    ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", command],
                    capture_output=True, text=True, timeout=10,
                )
            except (OSError, subprocess.TimeoutExpired) as exc:
                self.skipTest(f"could not create a Windows junction with New-Item: {exc}")
            if result.returncode != 0 or not preview_dir.exists():
                self.skipTest(f"New-Item could not create the junction: {result.stderr or result.stdout}")
            if preview_dir.resolve() != image_dir.resolve():
                self.fail("mklink /J did not create a junction to images/")
            with patch.object(server.subprocess, "Popen") as popen:
                with self.assertRaisesRegex(server.DeckError, "previews directory must be a normal subdirectory"):
                    server._powerpoint_export(deck_dir, deck_dir / "deck.pptx")
            self.assertEqual(hashlib.sha256(material.read_bytes()).hexdigest(), before)
            popen.assert_not_called()

    def test_powerpoint_export_rejects_zero_slide_pptx(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            pptx_path = deck_dir / "deck.pptx"
            Presentation().save(pptx_path)
            with patch.object(server.subprocess, "Popen") as popen:
                with self.assertRaisesRegex(RuntimeError, "at least one slide"):
                    server._powerpoint_export(deck_dir, pptx_path)
            popen.assert_not_called()

    def test_powerpoint_export_clears_stale_previews_and_preserves_legacy_materials(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            pptx_path = deck_dir / "deck.pptx"
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(pptx_path)
            qmd_path = deck_dir / "deck.qmd"
            qmd_path.write_text("## Current slide\n", encoding="utf-8")
            image_dir = deck_dir / "images"
            image_dir.mkdir()
            material_bytes = {
                "slide-0001.png": b"old slide one material",
                "slide-0002.png": b"old slide two material",
                "photo.jpg": b"legacy photo",
            }
            for name, content in material_bytes.items():
                (image_dir / name).write_bytes(content)
            material_hashes = {name: hashlib.sha256(content).hexdigest() for name, content in material_bytes.items()}
            preview_dir = deck_dir / "previews"
            preview_dir.mkdir()
            (preview_dir / "slide-0001.png").write_bytes(b"stale first")
            (preview_dir / "slide-0002.png").write_bytes(b"stale second")

            def communicate(timeout):
                (preview_dir / "slide-0001.png").write_bytes(b"current first")
                return "", ""

            process = types.SimpleNamespace(communicate=communicate, returncode=0)
            with patch.object(server, "_read_deck", return_value=(deck_dir, {}, qmd_path)), \
                 patch.object(server.subprocess, "Popen", return_value=process), \
                 patch.object(server, "_attach_windows_job"):
                result = server.deck_preview("a" * 32)
            summary = json.loads(result[0].text)
            image_blocks = [item for item in result[1:] if getattr(item, "mimeType", None) == "image/png"]
            self.assertEqual(summary["images"], ["slide-0001.png"])
            self.assertEqual(summary["slide_count"], 1)
            self.assertEqual(len(image_blocks), 1)
            self.assertEqual(base64.b64decode(image_blocks[0].data), b"current first")
            self.assertEqual([path.name for path in preview_dir.glob("slide-*.png")], ["slide-0001.png"])
            self.assertEqual(
                {path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in image_dir.iterdir()},
                material_hashes,
            )

    def test_deck_preview_timeout_returns_normal_response_keys(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            qmd = deck_dir / "deck.qmd"
            qmd.write_text("## Slide\n", encoding="utf-8")
            pptx = deck_dir / "deck.pptx"
            Presentation().save(pptx)
            with patch.object(server, "_read_deck", return_value=(deck_dir, {}, qmd)), \
                 patch.object(server, "_render_lock", types.SimpleNamespace(acquire=lambda **kwargs: False)):
                payload = json.loads(server.deck_preview("a" * 32)[0].text)
        expected_keys = {
            "deck_id", "qmd_path", "pptx_path", "slide_count", "presenter_notes", "warnings",
            "missing_images", "images", "design_check", "status", "design_warning", "timed_out", "error",
        }
        self.assertTrue(expected_keys.issubset(payload))
        self.assertEqual(payload["status"], "failed")
        self.assertTrue(payload["timed_out"])
        self.assertEqual(payload["design_check"]["state"], "not_checked")

    def test_powerpoint_export_failure_and_timeout_preserve_material_names_and_hashes(self):
        for timeout in (False, True):
            with self.subTest(timeout=timeout), tempfile.TemporaryDirectory() as directory:
                should_timeout = timeout
                deck_dir = Path(directory)
                presentation = Presentation()
                presentation.slides.add_slide(presentation.slide_layouts[6])
                presentation.save(deck_dir / "deck.pptx")
                image_dir = deck_dir / "images"
                image_dir.mkdir()
                materials = {
                    "slide-0001.png": b"material png",
                    "keep.jpeg": b"material jpeg",
                }
                for name, data in materials.items():
                    (image_dir / name).write_bytes(data)
                before = {path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in image_dir.iterdir()}

                def communicate(timeout=None):
                    if should_timeout:
                        raise subprocess.TimeoutExpired("export", timeout)
                    return "", "COM failed"

                process = types.SimpleNamespace(communicate=communicate, returncode=1)
                with patch.object(server.subprocess, "Popen", return_value=process), \
                     patch.object(server, "_attach_windows_job"), \
                     patch.object(server, "_terminate_process_tree"):
                    if timeout:
                        with self.assertRaises(TimeoutError):
                            server._powerpoint_export(deck_dir, deck_dir / "deck.pptx")
                    else:
                        with self.assertRaises(server.StageError):
                            server._powerpoint_export(deck_dir, deck_dir / "deck.pptx")

                self.assertEqual({path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in image_dir.iterdir()}, before)

    def test_run_render_lock_timeout_returns_design_check_unavailable(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            qmd = deck_dir / "deck.qmd"
            qmd.write_text("## Slide\n", encoding="utf-8")
            metadata = {}
            with patch.object(server, "_read_deck", return_value=(deck_dir, metadata, qmd)), \
                 patch.object(server, "_render_lock", types.SimpleNamespace(acquire=lambda **kwargs: False)):
                payload = json.loads(server._run_render("a" * 32)[0].text)
        self.assertEqual(payload["warnings"], [])
        self.assertEqual(payload["design_warning"], "Design check could not be completed.")
        self.assertEqual(payload["design_check"]["state"], "not_checked")
        self.assertEqual(payload["design_check"]["issues"][0]["code"], "design_check_unavailable")
        self.assertEqual(payload["design_check"]["next_action"], "retry")
        self.assertTrue(metadata["render_failed"])

    def test_deck_update_lock_timeout_uses_existing_freeform_mode(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            qmd = deck_dir / "deck.qmd"
            qmd.write_text("---\nmd-slide-tool-format: freeform-v1\n---\n", encoding="utf-8")
            with patch.object(server, "_read_deck", return_value=(deck_dir, {}, qmd)), \
                 patch.object(server, "_render_lock", types.SimpleNamespace(acquire=lambda **kwargs: False)):
                payload = json.loads(server.deck_update("a" * 32, "", generation_mode="legacy")[0].text)
        self.assertEqual(payload["warnings"], [])
        self.assertEqual(payload["design_warning"], "Design check could not be completed.")
        self.assertEqual(payload["design_check"]["generation_mode"], "freeform")
        self.assertEqual(payload["design_check"]["state"], "not_checked")
        self.assertEqual(payload["design_check"]["issues"][0]["code"], "design_check_unavailable")
        self.assertEqual(payload["design_check"]["next_action"], "retry")

    def test_deck_update_lock_timeout_handles_unreadable_deck(self):
        with patch.object(server, "_read_deck", side_effect=server.DeckError("missing")), \
             patch.object(server, "_render_lock", types.SimpleNamespace(acquire=lambda **kwargs: False)):
            payload = json.loads(server.deck_update("a" * 32, "", generation_mode="freeform")[0].text)
        self.assertEqual(payload["warnings"], [])
        self.assertEqual(payload["design_warning"], "Design check could not be completed.")
        self.assertEqual(payload["design_check"]["generation_mode"], "freeform")
        self.assertEqual(payload["design_check"]["state"], "not_checked")
        self.assertEqual(payload["design_check"]["issues"][0]["code"], "design_check_unavailable")
        self.assertEqual(payload["design_check"]["next_action"], "retry")

    def test_run_render_stage_error_returns_design_check_unavailable(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            qmd = deck_dir / "deck.qmd"
            qmd.write_text("## Slide\n", encoding="utf-8")
            generation_mode = server._qmd_generation_mode(qmd)
            metadata = {"deck_id": "a" * 32}
            with patch.object(server, "_read_deck", return_value=(deck_dir, metadata, qmd)), \
                 patch.object(server, "_render_in_container", side_effect=server.StageError("render", "failed")), \
                 patch.object(server, "_mark_render_failed"):
                response = server._run_render("a" * 32)
        payload = json.loads(response[0].text)
        self.assertEqual(payload["warnings"], [])
        self.assertEqual(payload["design_warning"], "Design check could not be completed.")
        self.assertEqual(payload["design_check"]["state"], "not_checked")
        self.assertEqual(payload["design_check"]["generation_mode"], generation_mode)
        self.assertEqual(payload["design_check"]["issues"][0]["code"], "design_check_unavailable")
        self.assertEqual(payload["design_check"]["next_action"], "retry")

    def test_creation_guide_optional_composition_examples(self):
        default = server.get_creation_guide()
        self.assertNotIn("examples", default)
        self.assertNotIn("examples_path", default)
        for key in ("content", "workflow"):
            self.assertIn("SLIDE_COMPOSITION_EXAMPLES.md", default[key])
            self.assertIn("get_creation_guide(include_examples=True)", default[key])
        extended = server.get_creation_guide(include_examples=True)
        self.assertEqual(extended["examples_path"], "docs/SLIDE_COMPOSITION_EXAMPLES.md")
        self.assertEqual(extended["examples"], (server.ROOT / extended["examples_path"]).read_text(encoding="utf-8"))
        self.assertEqual(extended["examples"].count("```slide-elements\n"), 9)
        for key, value in default.items():
            self.assertEqual(extended[key], value)

    def test_get_creation_guide_returns_canonical_document(self):
        result = server.get_creation_guide()
        for path_key, content_key in (("path", "content"), ("workflow_path", "workflow")):
            self.assertEqual(result[content_key], (server.ROOT / result[path_key]).read_text(encoding="utf-8"))
        for phrase in ("Priority of instructions", "Decision sequence", "Each page's role, main point, relevant source facts", "Select information for the audience and purpose", "Repetition is valid for orientation", "Prefer a concise noun phrase or direct action phrase", "a short question or a single factual statement", "review titles in sequence", "write speakable sentences", "Content and wording", "Titles and notes", "Preserve the template's color choices", "Do not delegate an available material choice to renderer defaults", "A palette entry or style token provides an available value", "visual variety alone is not a reason to add or change colors", "the reviewer must independently retrieve"):
            self.assertIn(phrase, result["content"])
        for phrase in ("get_creation_guide → templates_list → template_info", "各ページで何を伝えるか", "不要な文は言い換えず削除", "タイトル・本文・ノートを資料全体の順序で読み直し", "deck_get_qmd", "deck_preview", "presenter_notes.complete", "missing_images", "deck_id"):
            self.assertIn(phrase, result["workflow"])
        for phrase in ("主点", "必要画像の目的・素材状況", "image_proposals", "asset_status", "文字で成立する構図"):
            self.assertIn(phrase, result["workflow"])
        for phrase in ("element the audience should look at first", "Identify what the audience must distinguish, associate, compare, follow, or notice first", "The audience's ability to interpret the relationship determines the treatment, independently of frame count", "Use arrows or numbering for an actual sequence or direction", "make it the primary element", "Do not add decorative accent lines or bars", "would look polished", "Decorative accent lines", "does not remove decoration already in the template master or sample", "functional lines that communicate separation"):
            self.assertIn(phrase, result["content"])

    def test_deck_tool_descriptions_require_qmd_completion_and_verification(self):
        self.assertIn("Design each page's information relationships before positions and formatting", server.MCP_INSTRUCTIONS)
        self.assertIn("choose frames or other visual cues according to the design guide so grouping, reading order and hierarchy remain clear", server.MCP_INSTRUCTIONS)
        self.assertNotIn("blocks do not need frames", server.MCP_INSTRUCTIONS)
        self.assertIn("Report needed images as proposals", server.MCP_INSTRUCTIONS)
        self.assertIn("Preserve template colors and material roles by default; consult the guide before introducing or changing a color role.", server.MCP_INSTRUCTIONS)
        self.assertEqual(len(server.mcp._tool_manager._tools), 14)
        self.assertIn("unlock_preserved", server.deck_update.__doc__)
        self.assertIn("discard_manual_edits", server.deck_update.__doc__)
        self.assertIn("preserve unsupported manual designs", server.deck_import_freeform_edits.__doc__.lower())
        self.assertEqual(server.deck_render.__defaults__[0], "freeform")
        for tool in (server.deck_render, server.deck_update):
            self.assertIn("Complete the content and wording review in the guide before submitting QMD.", tool.__doc__)
            self.assertIn("A success means rendering and the design-path check passed, not that the deck is complete", tool.__doc__)
            for required in ("get_creation_guide", "filename, content_base64", "missing_images", "qmd_path", "pptx_path", "confirmation record", "warnings and design_warning separately"):
                self.assertIn(required, tool.__doc__)
        self.assertIn("same deck_id", server.deck_update.__doc__)
        self.assertIn("presenter notes", server.deck_preview.__doc__)
        self.assertIn("Preview does not independently certify completion or clear an incomplete design check.", server.deck_preview.__doc__)
        self.assertIn("returned `src`", server.deck_upload_image.__doc__)
        for tool_name in ("deck_render", "deck_update"):
            schema = server.mcp._tool_manager.get_tool(tool_name).parameters
            image_schema = schema["$defs"]["ImagePayload"]
            self.assertEqual(set(image_schema["properties"]), {"filename", "content_base64"})
            self.assertEqual(set(image_schema["required"]), {"filename", "content_base64"})
        upload_schema = server.mcp._tool_manager.get_tool("deck_upload_image").fn_metadata.output_schema
        self.assertEqual(set(upload_schema["properties"]), {"src"})

    def test_new_deck_response_requires_content_update_and_qmd_check(self):
        template = Path(__file__).parents[1] / "mcp" / "templates" / "company_blue"
        summary = server.TextContent(
            type="text",
            text=json.dumps({"deck_id": "a" * 32, "slide_count": 1, "presenter_notes": {"complete": True}}),
        )
        with tempfile.TemporaryDirectory() as temporary, \
             patch.object(server, "DECKS_ROOT", Path(temporary)), \
             patch.object(server, "_template_dir", return_value=template), \
             patch.object(server, "_run_render", return_value=[summary]):
            response = server.deck_render("company_blue", "Starter", "Title", "Subtitle", "## Placeholder")

        self.assertEqual(json.loads(response[0].text)["slide_count"], 1)
        guidance = response[-1].text
        self.assertIn("get_creation_guide", guidance)
        self.assertIn("same deck_id", guidance)
        self.assertIn("Saved files: QMD", guidance)
        self.assertIn("Read deck.pptx directly from the deck folder", guidance)
        self.assertNotIn("generation_mode='freeform'", guidance)

    def test_render_and_update_preserve_structured_paths_for_legacy_and_freeform(self):
        template = Path(__file__).parents[1] / "mcp" / "templates" / "waves_blue"
        freeform_body = "## Page\n\n```slide-elements\n[]\n```\n"

        def render_with_paths(deck_id):
            deck_dir, _metadata, qmd = server._read_deck(deck_id)
            pptx_path = qmd.with_suffix(".pptx")
            pptx_path.touch()
            return [server.TextContent(type="text", text=json.dumps({
                "deck_id": deck_id,
                "qmd_path": str(qmd.resolve()),
                "pptx_path": str(pptx_path.resolve()),
            }))]

        with tempfile.TemporaryDirectory() as temporary, \
             patch.object(server, "DECKS_ROOT", Path(temporary)), \
             patch.object(server, "_template_dir", return_value=template), \
             patch.object(server, "_run_render", side_effect=render_with_paths):
            for mode in ("legacy", "freeform"):
                with self.subTest(mode=mode):
                    body = freeform_body if mode == "freeform" else "## Page\n\nText\n"
                    created = server.deck_render("waves_blue", f"Paths {mode}", "Title", "Subtitle", body, mode)
                    created_summary = json.loads(created[0].text)
                    self.assertTrue(Path(created_summary["qmd_path"]).is_absolute())
                    self.assertTrue(Path(created_summary["pptx_path"]).is_absolute())
                    updated = server.deck_update(created_summary["deck_id"], body)
                    updated_summary = json.loads(updated[0].text)
                    self.assertTrue(Path(updated_summary["qmd_path"]).is_absolute())
                    self.assertTrue(Path(updated_summary["pptx_path"]).is_absolute())

    def test_render_summary_reports_notes_coverage_for_every_slide(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            deck_dir = root / "deck"
            deck_dir.mkdir()
            qmd = deck_dir / "deck.qmd"
            qmd.write_text(
                "---\ntitle: Test\n---\n\n## Visual\n```slide-elements\n"
                "- id: missing-hero\n  type: image\n  src: images/absent.jpg\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n",
                encoding="utf-8",
            )
            pptx_path = qmd.with_suffix(".pptx")
            presentation = Presentation()
            with_notes = presentation.slides.add_slide(presentation.slide_layouts[6])
            with_notes.notes_slide.notes_text_frame.text = "Presenter notes"
            without_notes = presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(pptx_path)
            preview = root / "slide-0001.png"
            preview.write_bytes(b"preview")
            metadata = {"deck_id": "a" * 32}

            with patch.object(server, "_read_deck", return_value=(deck_dir, metadata, qmd)), \
                 patch.object(server, "_powerpoint_export", return_value=[preview]):
                result = server._render_deck("a" * 32)
                without_notes.notes_slide.notes_text_frame.text = "Second slide notes"
                presentation.save(pptx_path)
                complete_result = server._render_deck("a" * 32)

        summary = json.loads(result[0].text)
        self.assertEqual(summary["qmd_path"], str(qmd.resolve()))
        self.assertEqual(summary["pptx_path"], str(pptx_path.resolve()))
        self.assertEqual(summary["missing_images"], [{
            "slide": 1, "element_id": "missing-hero", "src": "images/absent.jpg", "reason": "not_found",
        }])
        self.assertEqual(summary["presenter_notes"], {
            "slides_with_notes": 1,
            "slide_count": 2,
            "complete": False,
            "slides": [
                {"slide_number": 1, "has_notes": True},
                {"slide_number": 2, "has_notes": False},
            ],
        })
        complete_summary = json.loads(complete_result[0].text)
        self.assertEqual(complete_summary["missing_images"], summary["missing_images"])
        self.assertTrue(complete_summary["presenter_notes"]["complete"])
        self.assertEqual(complete_summary["presenter_notes"]["slides_with_notes"], 2)

    def _load_exporter(self):
        pythoncom = types.ModuleType("pythoncom")
        pythoncom.CoInitialize = lambda: None
        pythoncom.CoUninitialize = lambda: None
        win32com = types.ModuleType("win32com")
        client = types.ModuleType("win32com.client")
        win32com.client = client
        with patch.dict(sys.modules, {"pythoncom": pythoncom, "win32com": win32com, "win32com.client": client}):
            spec = importlib.util.spec_from_file_location("test_export_powerpoint", EXPORT_PATH)
            exporter = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(exporter)
        return exporter

    def test_powerpoint_pid_uses_hwnd_property(self):
        exporter = self._load_exporter()
        handle = 1234

        class User32:
            @staticmethod
            def GetWindowThreadProcessId(hwnd, pid_pointer):
                self.assertEqual(hwnd, handle)
                ctypes.cast(pid_pointer, ctypes.POINTER(ctypes.c_ulong)).contents.value = 9876

        with patch.object(exporter.ctypes, "windll", types.SimpleNamespace(user32=User32), create=True):
            pid = exporter._powerpoint_pid(types.SimpleNamespace(Hwnd=handle, HWND=lambda: -1))

        self.assertEqual(pid, 9876)

    def test_powerpoint_pid_is_optional_when_hwnd_unavailable(self):
        exporter = self._load_exporter()
        app = types.SimpleNamespace(HWND=lambda: 1234)
        self.assertIsNone(exporter._powerpoint_pid(app))

    def test_export_continues_when_hwnd_is_unavailable(self):
        exporter = self._load_exporter()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = root / "deck.pptx"
            output = root / "images"
            output.mkdir()
            stale_japanese_image = output / "スライド1.PNG"
            stale_japanese_image.write_bytes(b"stale")
            (output / "slide-0001.png").write_bytes(b"stale")
            pid_path = root / ".powerpoint-pid"
            exported = []

            class Slide:
                def __init__(self, index):
                    self.index = index

                def Export(self, destination, image_type, width, height):
                    exported.append((destination, image_type, width, height))
                    Path(destination).write_bytes(f"slide-{self.index}".encode())

            class Slides:
                Count = 3

                @staticmethod
                def Item(index):
                    return Slide(index)

            class Presentation:
                def __init__(self):
                    self.Slides = Slides()

                def Open(self, *_args, **_kwargs):
                    return self

                def Close(self):
                    pass

            class Application:
                def __init__(self):
                    self.Visible = False
                    self.Presentations = Presentation()

                @property
                def Hwnd(self):
                    raise RuntimeError("PowerPoint window handle is unavailable")

                def Quit(self):
                    pass

            exporter.win32com.client.DispatchEx = lambda *_args: Application()
            with patch.object(sys, "argv", [str(EXPORT_PATH), str(pptx), str(output), str(pid_path)]):
                self.assertEqual(exporter.main(), 0)

            self.assertEqual(
                [Path(item[0]).name for item in exported],
                ["slide-0001.png", "slide-0002.png", "slide-0003.png"],
            )
            self.assertTrue(all(item[1:] == ("PNG", 1280, 720) for item in exported))
            self.assertEqual((output / "slide-0001.png").read_bytes(), b"slide-1")
            # Export cleanup belongs to the server. The COM helper only writes
            # requested slide paths and leaves unrelated PNGs alone.
            self.assertTrue(stale_japanese_image.exists())
            self.assertFalse(pid_path.exists())

    def test_template_catalog_includes_palette_outline_and_materials(self):
        info = server._template_info("company_blue")
        self.assertTrue(info["palette"])
        self.assertEqual(info["standard_card_outline"]["width_pt"], 4.5)
        self.assertEqual(info["standard_card_outline"]["color_hex"], "#0066FF")
        self.assertIn("flowv", info["materials"]["blocks"])
        self.assertIn("auto", info["materials"]["sizes"])

    def test_garden_green_is_listed_and_info_exposes_green_materials(self):
        listed = {item["id"]: item["name"] for item in server.templates_list()["templates"]}
        self.assertEqual(listed["garden_green"], "Garden Green")

        info = server._template_info("garden_green")
        self.assertEqual(info["standard_card_outline"]["color_hex"], "#27864A")
        self.assertEqual(info["standard_card_outline"]["width_pt"], 4.5)
        self.assertEqual(info["semantic_styles"]["accent"], "#27864A")
        self.assertEqual(info["semantic_styles"]["outline"], "#27864A")
        self.assertEqual(info["theme_palette"]["accent1"], "#27864A")
        self.assertEqual(info["sample_deck_path"], "mcp/templates/garden_green/sample_template.pptx")
        self.assertEqual(info["materials"]["sample_deck_path"], info["sample_deck_path"])
        samples = info["materials"]["shape_and_color_samples"]
        self.assertEqual(samples["card"], {
            "shape": "rounded_rectangle", "fill_color_hex": "#FFFFFF",
            "line_color_hex": "#27864A", "line_width_pt": 4.5,
            "corner_radius": 0.167, "role": "basic_card_form",
        })
        self.assertEqual(samples["arrow"], {"shape": "block_arrow", "fill_color_hex": "#27864A"})
        self.assertEqual(samples["divider"]["shape"], "rectangle")
        self.assertEqual(samples["divider"]["color"], "#27864A")
        self.assertEqual(samples["main_color_hex"], "#27864A")
        self.assertEqual(samples["text_box"]["font"], "Noto Sans JP")
        self.assertTrue(samples["supplementary_elements"]["examples_not_requirements"])
        self.assertEqual(
            samples["supplementary_elements"]["priority"],
            "Preserve selected template material roles by default. A palette or style token supplies an available value, not a required treatment. Add or change a color role only for a concrete purpose, following the design guide.",
        )
        self.assertEqual(
            samples["supplementary_elements"]["contrasting_accent_shape"]["usage"],
            "Example only; use for a needed distinction or other justified purpose when the existing treatment is insufficient, not merely for variety.",
        )
        self.assertIn("no logos or copyright notices", samples["supplementary_elements"]["master_branding"])

    def test_garden_green_sample_deck_and_template_are_green_and_unbranded(self):
        folder = server.TEMPLATE_ROOT / "garden_green"
        sample_path = folder / "sample_template.pptx"
        self.assertTrue((folder / "template.pptx").is_file())
        self.assertTrue(sample_path.is_file())
        template = Presentation(str(folder / "template.pptx"))
        sample = Presentation(str(sample_path))
        self.assertEqual(len(sample.slides), 4)

        for slide_number, slide in enumerate(sample.slides, start=1):
            for shape in slide.shapes:
                if shape.has_text_frame and (
                    shape.is_placeholder or shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX
                ):
                    self.assertEqual(
                        shape.line.fill.type,
                        MSO_FILL_TYPE.BACKGROUND,
                        f"slide {slide_number}, {shape.name} should not have a text-box outline",
                    )

        card = next(shape for shape in sample.slides[2].shapes if shape.name.startswith("Card "))
        self.assertEqual(card.fill.fore_color.rgb, RGBColor(0xFF, 0xFF, 0xFF))
        self.assertEqual(card.line.color.rgb, RGBColor(0x27, 0x86, 0x4A))
        self.assertAlmostEqual(card.line.width.pt, 4.5)
        self.assertAlmostEqual(card.adjustments[0], 0.167, places=3)
        accent = next(shape for shape in sample.slides[2].shapes if shape.name == "Accent Angular Example")
        self.assertEqual(accent.fill.fore_color.rgb, RGBColor(0xF4, 0xB7, 0x40))
        self.assertEqual(accent.shape_type, MSO_SHAPE_TYPE.AUTO_SHAPE)
        vertical_divider = next(shape for shape in sample.slides[2].shapes if shape.name == "Green Divider")
        horizontal_divider = next(shape for shape in sample.slides[2].shapes if shape.name == "Horizontal Divider Example")
        self.assertEqual(vertical_divider.fill.fore_color.rgb, RGBColor(0x27, 0x86, 0x4A))
        self.assertEqual(horizontal_divider.fill.fore_color.rgb, RGBColor(0x27, 0x86, 0x4A))
        accent_caption = next(shape for shape in sample.slides[2].shapes if shape.name == "Accent Example Caption")
        divider_caption = next(shape for shape in sample.slides[2].shapes if shape.name == "Divider Example Caption")
        self.assertEqual(accent_caption.text, "\u5fc5\u8981\u306a\u533a\u5225\u306e\u305f\u3081\u306e\u8ffd\u52a0\u4f8b")
        self.assertEqual(divider_caption.text, "仕切り棒")
        self.assertGreaterEqual(accent_caption.top, accent.top + accent.height)
        self.assertGreaterEqual(divider_caption.top, horizontal_divider.top + horizontal_divider.height)
        self.assertLess(accent_caption.left + accent_caption.width, card.left)
        self.assertLess(divider_caption.left + divider_caption.width, card.left)
        self.assertLess(accent_caption.top + accent_caption.height, divider_caption.top)
        white_fill_caption = next(shape for shape in sample.slides[2].shapes if shape.name == "TextBox 6")
        self.assertLess(accent_caption.left + accent_caption.width, white_fill_caption.left)
        self.assertEqual(accent_caption.line.fill.type, MSO_FILL_TYPE.BACKGROUND)
        self.assertEqual(divider_caption.line.fill.type, MSO_FILL_TYPE.BACKGROUND)
        arrow = next(shape for shape in sample.slides[2].shapes if shape.name == "Green Block Arrow")
        self.assertEqual(arrow.fill.fore_color.rgb, RGBColor(0x27, 0x86, 0x4A))
        self.assertEqual(arrow.line.fill.type, MSO_FILL_TYPE.BACKGROUND)
        self.assertFalse(any(shape.shape_type == 13 for shape in template.slide_masters[0].shapes))
        self.assertFalse(any(shape.shape_type == 13 for shape in sample.slide_masters[0].shapes))
        self.assertEqual(template.core_properties.author, "")
        self.assertEqual(sample.core_properties.author, "")

        with ZipFile(folder / "template.pptx") as template_zip, ZipFile(sample_path) as sample_zip:
            for archive in (template_zip, sample_zip):
                for name in archive.namelist():
                    if name.endswith((".xml", ".rels")):
                        payload = archive.read(name).lower()
                        self.assertNotIn(b"0066ff", payload)
                        self.assertNotIn(b"bond", payload)
                        self.assertNotIn(b"copyright", payload)
                        self.assertNotIn("有限会社".encode(), payload)
                        self.assertNotIn("受賞歴".encode(), payload)
                        self.assertNotIn("唐川".encode(), payload)

    def test_garden_green_semantic_colors_resolve_in_freeform_generator(self):
        generator_path = Path(__file__).parents[1] / "scripts" / "freeform_pptx.py"
        spec = importlib.util.spec_from_file_location("freeform_pptx_for_garden_green_test", generator_path)
        generator = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(generator)
        generator_info = generator.template_info("garden_green", server.TEMPLATE_ROOT / "garden_green" / "template.pptx")
        for token in ("accent", "outline"):
            resolved = generator._resolve_color(
                token, generator_info["semantic_styles"], generator_info["theme_palette"], "green-sample",
            )
            self.assertEqual(resolved, RGBColor(0x27, 0x86, 0x4A))

    def test_template_info_exposes_freeform_contract_for_both_templates(self):
        for template_id in ("waves_blue", "company_blue", "garden_green"):
            with self.subTest(template_id=template_id):
                info = server._template_info(template_id)
                self.assertTrue(info["layouts"])
                self.assertIn("shapes", info["master"])
                self.assertIn("major_latin", info["fonts"])
                self.assertEqual(info["text_box_defaults"]["bullet_char"], "•")
                self.assertGreater(info["text_box_defaults"]["font_size_pt"], 0)
                self.assertTrue(info["text_box_defaults"]["bullet_font"])
                self.assertIn("left_indent_cm", info["text_box_defaults"])
                expected_accent = {"company_blue": "#0066FF", "garden_green": "#27864A"}.get(template_id, "#2563EB")
                self.assertEqual(info["semantic_styles"]["accent"], expected_accent)
                self.assertEqual(info["element_contract"]["unit"], "cm")
                self.assertIn("line_endpoints", info["element_contract"])
                self.assertIn("slide-elements", info["element_contract"]["fence"])

    def test_company_blue_template_info_exposes_shape_materials_and_sample_deck(self):
        info = server._template_info("company_blue")
        sample_path = server.TEMPLATE_ROOT / "company_blue" / "sample_template.pptx"
        self.assertEqual(info["sample_deck_path"], "mcp/templates/company_blue/sample_template.pptx")
        self.assertEqual(info["materials"]["sample_deck_path"], info["sample_deck_path"])
        self.assertTrue(sample_path.is_file())
        self.assertEqual(
            info["materials"]["shape_and_color_samples"],
            {
                "card": {
                    "shape": "rounded_rectangle", "fill_color_hex": "#FFFFFF",
                    "line_color_hex": "#0066FF", "line_width_pt": 4.5,
                    "qmd": {"fill": "white", "line_color": "#0066FF", "line_width": 4.5, "shape": "round_rect"},
                    "corner_radius": 0.167,
                    "role": "basic_card_form",
                },
                "point_rectangle": {
                    "shape": "rectangle", "fill_color_hex": "#E7E6E6", "line": "none",
                    "role": "point_callout",
                    "qmd": {"shape": "rectangle", "fill": "#E7E6E6", "line_color": "none"},
                    "usage": "Use this material to display a point or key takeaway; it has a separate role from the card material.",
                },
                "supplementary_elements": {
                    "priority": "Preserve selected template material roles by default. A palette or style token supplies an available value, not a required treatment. Add or change a color role only for a concrete purpose, following the design guide.",
                    "examples_not_requirements": True,
                    "divider_bars": {
                        "orientation": ["vertical", "horizontal"],
                        "shape": "rectangle", "color": "No fixed material value; add only if a needed divider role is absent, then match the master, theme, sample deck, and nearest material.", "width_cm": 0.19,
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
                "arrow": {"shape": "block_arrow", "fill_color_hex": "#0066FF"},
                "divider": {"shape": "rectangle", "color": "No fixed material value; add only if a needed divider role is absent, then match the master, theme, sample deck, and nearest material.", "width_cm": 0.19},
                "main_color_hex": "#0066FF",
                "text_box": {
                    "font": "Noto Sans JP", "auto_fit": "shape_to_fit_text", "word_wrap": True,
                    "margins_cm": {"left": 0.25, "right": 0.25, "top": 0.13, "bottom": 0.13},
                    "align": "left", "fill": "none",
                },
            },
        )

    def test_company_blue_text_box_defaults_read_theme_txdef(self):
        defaults = server._template_info("company_blue")["text_box_defaults"]["text_box"]
        self.assertEqual(defaults["font_name"], "Noto Sans JP")
        self.assertEqual(defaults["font_name_ea"], "Noto Sans JP")
        self.assertEqual(defaults["auto_fit"], "shape_to_fit_text")
        self.assertTrue(defaults["word_wrap"])
        self.assertEqual(defaults["align"], "left")
        self.assertEqual(defaults["fill"], "none")

    def test_template_text_box_defaults_remain_compatible_without_txdef(self):
        template_path = server.TEMPLATE_ROOT / "waves_blue" / "template.pptx"
        with ZipFile(template_path) as archive:
            theme = ElementTree.fromstring(archive.read("ppt/theme/theme1.xml"))
        drawing = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        self.assertIsNone(theme.find(f"{drawing}objectDefaults/{drawing}txDef"))
        defaults = server._template_body_text_style(template_path)
        self.assertNotIn("text_box", defaults)
        self.assertGreater(defaults["font_size_pt"], 0)
        self.assertIn("bullet_char", defaults)

    def test_company_blue_semantic_styles_keep_direct_blue_and_theme_tokens(self):
        info = server._template_info("company_blue")
        self.assertEqual(info["semantic_styles"], {
            "accent": "#0066FF", "surface": "lt2", "outline": "#0066FF",
            "text": "dk1", "muted": "dk2", "white": "lt1",
        })
        self.assertEqual(info["theme_palette"]["lt2"], "#E7E6E6")
        self.assertEqual(info["theme_palette"]["dk2"], "#44546A")
        self.assertNotIn("point_rectangle", server._template_info("garden_green")["materials"]["shape_and_color_samples"])
        self.assertNotIn("point_rectangle", server._template_info("waves_blue")["materials"]["shape_and_color_samples"])

        generator_path = Path(__file__).parents[1] / "scripts" / "freeform_pptx.py"
        spec = importlib.util.spec_from_file_location("freeform_pptx_for_template_test", generator_path)
        generator = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(generator)
        generator_info = generator.template_info("company_blue", server.TEMPLATE_ROOT / "company_blue" / "template.pptx")
        resolved_accent = generator._resolve_color(
            generator_info["semantic_styles"]["accent"], generator_info["semantic_styles"],
            generator_info["theme_palette"], "sample",
        )
        resolved_surface = generator._resolve_color(
            generator_info["semantic_styles"]["surface"], generator_info["semantic_styles"],
            generator_info["theme_palette"], "sample",
        )
        self.assertEqual(resolved_accent, RGBColor(0x00, 0x66, 0xFF))
        self.assertEqual(resolved_surface, RGBColor(0xE7, 0xE6, 0xE6))

    def test_company_blue_sample_deck_has_four_editable_material_pages(self):
        folder = server.TEMPLATE_ROOT / "company_blue"
        source = Presentation(str(folder / "template.pptx"))
        sample = Presentation(str(folder / "sample_template.pptx"))
        self.assertEqual(len(sample.slides), 4)
        self.assertEqual(len(sample.slide_layouts), len(source.slide_layouts))
        self.assertEqual(len(sample.slide_masters[0].shapes), len(source.slide_masters[0].shapes))

        cover_text = " ".join(shape.text for shape in sample.slides[0].shapes if shape.has_text_frame)
        body_text = " ".join(shape.text for shape in sample.slides[1].shapes if shape.has_text_frame)
        self.assertIn("テンプレート見本", cover_text)
        self.assertIn("表紙タイトルとサブタイトル", cover_text)
        self.assertIn("28 pt", body_text)
        self.assertIn("90%", body_text)

        page = sample.slides[2]
        cards = [shape for shape in page.shapes if shape.name.startswith("Card ")]
        self.assertEqual(len(cards), 1)
        card = cards[0]
        self.assertEqual(card.name, "Card White Fill 4.5pt")
        self.assertEqual(card.auto_shape_type, MSO_SHAPE.ROUNDED_RECTANGLE)
        self.assertEqual(card.line.color.rgb, RGBColor(0x00, 0x66, 0xFF))
        self.assertAlmostEqual(card.line.width.pt, 4.5)
        self.assertAlmostEqual(card.adjustments[0], 0.1667, places=3)
        self.assertEqual(tuple(round(value / 360000, 2) for value in (card.left, card.top, card.width, card.height)), (12.93, 2.5, 8.0, 3.25))
        self.assertEqual(card.fill.fore_color.rgb, RGBColor(0xFF, 0xFF, 0xFF))
        heading = next(shape for shape in page.shapes if shape.name == "TextBox 2")
        self.assertEqual(heading.text, "\u89d2\u4e38\u30ab\u30fc\u30c9")
        self.assertLess(heading.top + heading.height, card.top)
        card_caption = next(shape for shape in page.shapes if shape.name == "TextBox 6")
        card_center = card.left + card.width / 2
        self.assertAlmostEqual(heading.left + heading.width / 2, card_center, delta=3600)
        self.assertAlmostEqual(card_caption.left + card_caption.width / 2, card_center, delta=3600)
        self.assertEqual(heading.text_frame.paragraphs[0].alignment, PP_ALIGN.CENTER)
        self.assertEqual(card_caption.text_frame.paragraphs[0].alignment, PP_ALIGN.CENTER)
        self.assertFalse(any(shape.name in {"Card No Fill 4.5pt", "TextBox 4", "Card No Fill 3pt", "TextBox 8"} for shape in page.shapes))
        self.assertEqual(card_caption.text, "\u767d\u5857\u308a\uff08bg1\uff09 / 4.5 pt")
        accent = next(shape for shape in page.shapes if shape.name == "Accent Angular Example")
        self.assertEqual(accent.auto_shape_type, MSO_SHAPE.PARALLELOGRAM)
        self.assertEqual(accent.fill.type, MSO_FILL_TYPE.SOLID)
        self.assertEqual(accent.line.fill.type, MSO_FILL_TYPE.BACKGROUND)
        self.assertEqual(accent.fill.fore_color.rgb, RGBColor(0xF4, 0xB7, 0x40))
        self.assertEqual(
            tuple(round(value / 360000, 2) for value in (accent.left, accent.top, accent.width, accent.height)),
            (2.16, 2.41, 2.2, 1.45),
        )
        accent_label = next(shape for shape in page.shapes if shape.name == "Accent Example Caption")
        self.assertEqual(accent_label.text, "アクセント図形の追加例\n必要な区別がある場合のみ（色は一例）")
        self.assertEqual(len(accent_label.text_frame.paragraphs), 2)
        self.assertEqual(accent_label.width, Inches(3.00))
        self.assertEqual(accent_label.height, Inches(0.60))
        self.assertEqual(accent_label.left, Inches(1.90))
        self.assertEqual(accent_label.top, Inches(0.92))
        for paragraph in accent_label.text_frame.paragraphs:
            for run in paragraph.runs:
                self.assertEqual(run.font.name, "Noto Sans JP")
                self.assertEqual(run.font.size.pt, 11)
        horizontal_divider = next(shape for shape in page.shapes if shape.name == "Horizontal Divider Example")
        self.assertFalse(horizontal_divider.text.strip())
        self.assertEqual(horizontal_divider.fill.fore_color.rgb, RGBColor(0x00, 0x66, 0xFF))
        self.assertEqual(
            tuple(round(value / 360000, 2) for value in (horizontal_divider.left, horizontal_divider.top, horizontal_divider.width, horizontal_divider.height)),
            (2.16, 4.95, 2.2, 0.19),
        )
        divider_caption = next(shape for shape in page.shapes if shape.name == "Divider Example Caption")
        self.assertEqual(divider_caption.text, "仕切り棒の追加例（色は一例）")
        self.assertEqual(divider_caption.width, Inches(3.00))
        self.assertEqual(divider_caption.height, Inches(0.32))
        self.assertEqual(divider_caption.left, Inches(1.90))
        self.assertEqual(divider_caption.top, Inches(1.84))
        for paragraph in divider_caption.text_frame.paragraphs:
            for run in paragraph.runs:
                self.assertEqual(run.font.name, "Noto Sans JP")
                self.assertEqual(run.font.size.pt, 11)

        def overlaps(first, second):
            return (
                first.left < second.left + second.width
                and first.left + first.width > second.left
                and first.top < second.top + second.height
                and first.top + first.height > second.top
            )

        for first, second in (
            (accent, accent_label),
            (horizontal_divider, divider_caption),
            (accent_label, divider_caption),
            (accent, divider_caption),
            (horizontal_divider, accent_label),
        ):
            self.assertFalse(overlaps(first, second), f"{first.name} overlaps {second.name}")
        adjusted_names = {accent.name, accent_label.name, horizontal_divider.name, divider_caption.name}
        for existing in page.shapes:
            if existing.name in adjusted_names:
                continue
            for adjusted in (accent, accent_label, horizontal_divider, divider_caption):
                self.assertFalse(overlaps(adjusted, existing), f"{adjusted.name} overlaps {existing.name}")

        point_rectangle = next(shape for shape in page.shapes if shape.name == "Point Rectangle Gray")
        self.assertEqual(point_rectangle.shape_type, MSO_SHAPE_TYPE.AUTO_SHAPE)
        self.assertEqual(point_rectangle.auto_shape_type, MSO_SHAPE.RECTANGLE)
        self.assertEqual(point_rectangle.fill.fore_color.rgb, RGBColor(0xE7, 0xE6, 0xE6))
        self.assertEqual(point_rectangle.line.fill.type, MSO_FILL_TYPE.BACKGROUND)
        self.assertIn("ポイント", point_rectangle.text)
        point_caption = next(shape for shape in page.shapes if shape.name == "Point Rectangle Caption")
        for required_text in ("#E7E6E6", "枠なし", "矩形", "ポイント", "カードとは別役割"):
            self.assertIn(required_text, point_caption.text)
        for existing in page.shapes:
            if existing.name in {point_rectangle.name, point_caption.name}:
                continue
            overlaps_rectangle = (
                point_rectangle.left < existing.left + existing.width
                and point_rectangle.left + point_rectangle.width > existing.left
                and point_rectangle.top < existing.top + existing.height
                and point_rectangle.top + point_rectangle.height > existing.top
            )
            overlaps_caption = (
                point_caption.left < existing.left + existing.width
                and point_caption.left + point_caption.width > existing.left
                and point_caption.top < existing.top + existing.height
                and point_caption.top + point_caption.height > existing.top
            )
            self.assertFalse(overlaps_rectangle, f"Point rectangle overlaps {existing.name}")
            self.assertFalse(overlaps_caption, f"Point caption overlaps {existing.name}")
        self.assertLess(point_rectangle.top + point_rectangle.height, 6.25 * 914400)
        self.assertFalse(
            accent.left < card.left + card.width and accent.left + accent.width > card.left
            and accent.top < card.top + card.height and accent.top + accent.height > card.top
        )
        arrow = next(shape for shape in page.shapes if shape.name == "Blue Block Arrow")
        self.assertEqual(arrow.auto_shape_type, MSO_SHAPE.DOWN_ARROW)
        self.assertEqual(arrow.fill.fore_color.rgb, RGBColor(0x00, 0x66, 0xFF))
        self.assertEqual((round(arrow.left / 360000, 1), round(arrow.top / 360000, 1), round(arrow.width / 360000, 1), round(arrow.height / 360000, 1)), (2.0, 7.1, 1.7, 2.2))
        divider = next(shape for shape in page.shapes if shape.name == "Blue Divider")
        self.assertEqual(tuple(round(value / 360000, 2) for value in (divider.left, divider.top, divider.width, divider.height)), (8.3, 6.8, 0.19, 2.7))
        textbox = next(shape for shape in page.shapes if shape.name == "Text Box Defaults Sample")
        self.assertTrue(textbox.text_frame.word_wrap)
        self.assertEqual(textbox.text_frame.auto_size, 1)  # SHAPE_TO_FIT_TEXT
        self.assertAlmostEqual(textbox.text_frame.margin_left / 360000, 0.25, places=2)
        self.assertAlmostEqual(textbox.text_frame.margin_right / 360000, 0.25, places=2)
        self.assertAlmostEqual(textbox.text_frame.margin_top / 360000, 0.13, places=2)
        self.assertAlmostEqual(textbox.text_frame.margin_bottom / 360000, 0.13, places=2)
        self.assertEqual((round(textbox.left / 360000, 2), round(textbox.top / 360000, 2), round(textbox.width / 360000, 2), round(textbox.height / 360000, 2)), (12.2, 7.35, 11.8, 2.4))
        textbox_run = textbox.text_frame.paragraphs[0].runs[0]
        self.assertEqual(textbox_run.font.name, "Noto Sans JP")
        self.assertEqual(textbox.text_frame.paragraphs[0].alignment, PP_ALIGN.LEFT)
        self.assertEqual(textbox.fill.type, MSO_FILL_TYPE.BACKGROUND)

        rules_text = " ".join(shape.text for shape in sample.slides[3].shapes if shape.has_text_frame)
        self.assertIn("#0066FF", rules_text)
        self.assertIn("Noto Sans JP", rules_text)

    def test_templates_list_includes_all_registered_templates(self):
        listed = server.templates_list()["templates"]
        self.assertEqual(
            {template["id"]: template["name"] for template in listed},
            server._template_registry(),
        )

    def test_templates_list_discovers_complete_user_template_folders(self):
        with tempfile.TemporaryDirectory() as temporary:
            template_root = Path(temporary)
            for template_id in ("company_blue", "garden_green", "waves_blue", "product_green", "_sample"):
                folder = template_root / template_id
                folder.mkdir()
                (folder / "template.pptx").write_bytes(b"fixture")
                (folder / "style.css").write_text("/* fixture */", encoding="utf-8")
            incomplete = template_root / "incomplete_template"
            incomplete.mkdir()
            (incomplete / "style.css").write_text("/* fixture */", encoding="utf-8")
            invalid = template_root / "Bad ID"
            invalid.mkdir()
            (invalid / "template.pptx").write_bytes(b"fixture")
            (invalid / "style.css").write_text("/* fixture */", encoding="utf-8")

            with patch.object(server, "TEMPLATE_ROOT", template_root):
                self.assertEqual(
                    server.templates_list(),
                    {"templates": [
                        {"id": "company_blue", "name": "Company Blue"},
                        {"id": "garden_green", "name": "Garden Green"},
                        {"id": "waves_blue", "name": "Waves Blue"},
                        {"id": "product_green", "name": "Product Green"},
                    ]},
                )
                self.assertEqual(server._template_dir("product_green"), template_root / "product_green")
                with self.assertRaises(server.DeckError):
                    server._template_dir("incomplete_template")

    def test_unknown_template_id_is_rejected(self):
        with self.assertRaises(server.DeckError):
            server._template_dir("unknown")

    def test_waves_blue_template_info_uses_design_palette_and_outline(self):
        info = server._template_info("waves_blue")
        self.assertEqual(info["name"], "Waves Blue")
        self.assertEqual(info["slide_size_cm"], {"width": 33.87, "height": 19.05})
        self.assertEqual(
            {item["hex"] for item in info["palette"]},
            {"#2563EB", "#0E2954", "#0F2A4D", "#64748B", "#E2E8F0", "#FFFFFF"},
        )
        self.assertEqual(info["standard_card_outline"]["color_hex"], "#2563EB")
        self.assertEqual(info["standard_card_outline"]["width_pt"], 4.5)
        self.assertIn("flowv", info["materials"]["blocks"])
        self.assertIn("auto", info["materials"]["sizes"])

    def test_waves_blue_template_info_exposes_sample_materials_and_deck(self):
        info = server._template_info("waves_blue")
        self.assertEqual(info["sample_deck_path"], "mcp/templates/waves_blue/sample_template.pptx")
        self.assertEqual(info["materials"]["sample_deck_path"], info["sample_deck_path"])
        self.assertEqual(
            info["materials"]["shape_and_color_samples"],
            {
                "card": {
                    "shape": "rounded_rectangle",
                    "fill_color_hex": "#FFFFFF",
                    "line_color_hex": "#2563EB",
                    "line_width_pt": 4.5,
                },
                "arrow": {"shape": "block_arrow", "fill_color_hex": "#2563EB"},
                "main_color_hex": "#2563EB",
                "accent_color_hex": "#0E2954",
            },
        )

    def test_waves_blue_sample_deck_contains_editable_materials_and_typography(self):
        sample_path = server.TEMPLATE_ROOT / "waves_blue" / "sample_template.pptx"
        source = server.Presentation(str(server.TEMPLATE_ROOT / "waves_blue" / "template.pptx"))
        presentation = server.Presentation(str(sample_path))
        self.assertEqual(len(presentation.slides), 4)
        self.assertEqual(len(presentation.slide_layouts), len(source.slide_layouts))

        def structure(shapes):
            return [
                (shape.name, shape.shape_type, shape.left, shape.top, shape.width, shape.height)
                for shape in shapes
            ]

        master = presentation.slide_masters[0]
        source_master = source.slide_masters[0]
        self.assertEqual(structure(master.shapes), structure(source_master.shapes))
        waves = [shape for shape in master.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        source_waves = [shape for shape in source_master.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        self.assertEqual(len(waves), 1)
        self.assertEqual(waves[0].image.blob, source_waves[0].image.blob)
        self.assertEqual(round(waves[0].top / 360000, 2), 14.82)
        self.assertTrue(any(rel.reltype.endswith("/image") for rel in master.part.rels.values()))
        for sample_layout, source_layout in zip(presentation.slide_layouts, source.slide_layouts):
            self.assertEqual(sample_layout.name, source_layout.name)
            self.assertEqual(structure(sample_layout.shapes), structure(source_layout.shapes))

        def named(slide, name):
            return next(shape for shape in slide.shapes if shape.name == name)

        cover_title = named(presentation.slides[0], "Sample Cover Title")
        cover_subtitle = named(presentation.slides[0], "Sample Cover Subtitle")
        self.assertEqual(cover_title.text_frame.paragraphs[0].runs[0].font.size.pt, 48)
        self.assertEqual(cover_subtitle.text_frame.paragraphs[0].runs[0].font.size.pt, 28)
        self.assertEqual((round(cover_title.left / 360000, 2), round(cover_title.top / 360000, 2)), (4.23, 3.12))
        self.assertEqual((round(cover_subtitle.left / 360000, 2), round(cover_subtitle.top / 360000, 2)), (4.23, 5.18))
        body_title = named(presentation.slides[1], "Body Sample Title")
        self.assertEqual(body_title.text_frame.paragraphs[0].runs[0].font.size.pt, 32)
        self.assertEqual((round(body_title.left / 360000, 2), round(body_title.top / 360000, 2)), (1.17, 1.1))
        body = named(presentation.slides[1], "Body Typography Sample")
        self.assertEqual(body.text_frame.paragraphs[0].runs[0].font.size.pt, 24)
        self.assertEqual(body.text_frame.paragraphs[0].line_spacing, 1.25)

        card = named(presentation.slides[2], "Material Card")
        self.assertEqual(card.shape_type, MSO_SHAPE_TYPE.AUTO_SHAPE)
        self.assertEqual(card.auto_shape_type, MSO_SHAPE.ROUNDED_RECTANGLE)
        self.assertEqual(card.fill.fore_color.rgb, RGBColor(0xFF, 0xFF, 0xFF))
        self.assertEqual(card.line.color.rgb, RGBColor(0x25, 0x63, 0xEB))
        self.assertAlmostEqual(card.line.width.pt, 4.5)
        arrow = named(presentation.slides[2], "Material Block Arrow")
        self.assertEqual(arrow.auto_shape_type, MSO_SHAPE.RIGHT_ARROW)
        self.assertEqual(arrow.fill.fore_color.rgb, RGBColor(0x25, 0x63, 0xEB))
        self.assertEqual(named(presentation.slides[2], "Main Color #2563EB").fill.fore_color.rgb, RGBColor(0x25, 0x63, 0xEB))
        self.assertEqual(named(presentation.slides[2], "Accent Color #0E2954").fill.fore_color.rgb, RGBColor(0x0E, 0x29, 0x54))
        rules = " ".join(shape.text for shape in presentation.slides[3].shapes if shape.has_text_frame)
        self.assertIn("名詞句", rules)
        self.assertIn("表は原則", rules)
        self.assertIn("出典", rules)

    def test_waves_blue_wave_is_on_master_and_all_layouts_inherit_it(self):
        presentation = server.Presentation(str(server.TEMPLATE_ROOT / "waves_blue" / "template.pptx"))
        self.assertEqual(len(presentation.slides), 8)
        self.assertEqual(len(presentation.slide_layouts), 11)
        master = presentation.slide_masters[0]
        pictures = [shape for shape in master.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        self.assertEqual(len(pictures), 1)
        wave = pictures[0]
        self.assertEqual(round(wave.left / 360000, 2), 0)
        self.assertEqual(round(wave.top / 360000, 2), 14.82)
        self.assertEqual(round(wave.width / 360000, 2), 33.87)
        self.assertEqual(round(wave.height / 360000, 2), 4.23)
        self.assertTrue(any(rel.reltype.endswith("/image") for rel in master.part.rels.values()))
        for layout in presentation.slide_layouts:
            self.assertTrue(any(rel.target_part is master.part for rel in layout.part.rels.values()))
        self.assertFalse(
            any(shape.shape_type == MSO_SHAPE_TYPE.PICTURE for slide in presentation.slides for shape in slide.shapes)
        )

    def test_waves_blue_cols3v_body_stays_inside_card_and_above_wave(self):
        css = (server.TEMPLATE_ROOT / "waves_blue" / "style.css").read_text(encoding="utf-8")

        def vertical_bounds(selector):
            match = re.search(rf"(?m)^{re.escape(selector)}\s*\{{([^}}]+)\}}", css)
            self.assertIsNotNone(match, f"missing CSS selector {selector}")
            properties = dict(re.findall(r"(?m)^\s*(y|h):\s*([0-9.]+)cm;", match.group(1)))
            self.assertEqual(set(properties), {"y", "h"})
            return float(properties["y"]), float(properties["h"])

        card_y, card_h = vertical_bounds("cols3v.card")
        body_y, body_h = vertical_bounds("cols3v.body")
        self.assertGreaterEqual(body_y, card_y)
        self.assertLessEqual(body_y + body_h, card_y + card_h)
        self.assertLessEqual(body_y + body_h, 14.8)

    def test_parse_qmd_preserves_document_id_metadata_and_body(self):
        title, subtitle, body = server._parse_qmd('---\ntitle: "Example"\nsubtitle: "Sub"\nreference-doc: template.pptx\n---\n\nbody\n')
        self.assertEqual((title, subtitle, body), ("Example", "Sub", "body\n"))

    def test_missing_or_invalid_deck_ids_are_rejected(self):
        for deck_id in ("../outside", "0" * 32):
            with self.subTest(deck_id=deck_id), self.assertRaises(server.DeckError):
                server._deck_dir(deck_id)

    def test_missing_deck_is_rejected_by_read_update_and_preview(self):
        with patch.object(server, "DECKS_ROOT", Path(tempfile.gettempdir()) / "mcp-server-test-no-deck"):
            with self.assertRaises(server.DeckError):
                server.deck_get_qmd("0" * 32)
            with self.assertRaises(server.DeckError):
                server.deck_update("0" * 32, "body")
            with self.assertRaises(server.DeckError):
                server.deck_preview("0" * 32)

    def test_render_warnings_are_extracted_as_full_warning_lines(self):
        output = "slide 1\nM7-WARNING: overflow on slide 2\nM7-WARNING: missing image"
        self.assertEqual(server.WARNING_RE.findall(output), ["M7-WARNING: overflow on slide 2", "M7-WARNING: missing image"])

    def test_render_command_uses_m3_entry_render_cli(self):
        with patch.object(server, "_ensure_container", return_value=["docker", "exec", "container-id"]), patch.object(server, "_run_capture", return_value=type("Result", (), {"returncode": 0, "stdout": "", "stderr": ""})()) as run:
            qmd = server.ROOT / "deck-under-test.qmd"
            try:
                qmd.write_text("---\ntitle: test\n---\n", encoding="utf-8")
                server._render_in_container(qmd)
            finally:
                qmd.unlink(missing_ok=True)
            args = run.call_args.args[0]
        self.assertIn("/work/scripts/m3_entry.py", args)
        self.assertEqual(args[args.index("render") + 1], "/work/deck-under-test.qmd")

    def test_freeform_mode_uses_managed_cli_pipeline_for_transaction_safety(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            deck_id = "f" * 32
            qmd = deck_dir / "deck.qmd"
            qmd.write_text("---\nmd-slide-tool-format: freeform-v1\n---\n", encoding="utf-8")
            metadata = {"deck_id": deck_id}
            with patch.object(server, "_read_deck", return_value=(deck_dir, metadata, qmd)), \
                 patch.object(server, "_render_in_container", return_value=("M7-WARNING: test", 0)) as render, \
                 patch.object(server, "_render_deck", return_value=["rendered"]):
                result = server._run_render(deck_id)
            self.assertEqual(result, ["rendered"])
            render.assert_called_once_with(qmd)
            self.assertEqual(server._qmd_generation_mode(qmd), "freeform")
            self.assertEqual(metadata["last_warnings"], ["M7-WARNING: test"])
            qmd.write_text("---\ntitle: legacy\n---\n\n```text\nmd-slide-tool-format: freeform-v1\n```\n", encoding="utf-8")
            self.assertEqual(server._qmd_generation_mode(qmd), "legacy")

    def test_existing_deck_metadata_is_not_reissued_on_update(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            deck = root / ("a" * 32)
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text('---\ntitle: "Old"\nsubtitle: "S"\nreference-doc: template.pptx\n---\n\nold\n', encoding="utf-8")
            metadata = {"deck_id": "a" * 32, "name": "Deck", "title": "Old", "subtitle": "S", "template_id": "company_blue", "created_at": "created", "updated_at": "old"}
            (deck / "deck.json").write_text(json.dumps(metadata), encoding="utf-8")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_run_render", return_value=[]):
                server.deck_update("a" * 32, "new body", "New")
            updated = json.loads((deck / "deck.json").read_text(encoding="utf-8"))
            self.assertEqual(updated["deck_id"], metadata["deck_id"])
            self.assertEqual(updated["created_at"], metadata["created_at"])
            self.assertEqual(server._parse_qmd(qmd.read_text(encoding="utf-8")), ("New", "S", "new body\n"))

    def test_deck_render_and_update_preserve_explicit_freeform_mode(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_run_render", return_value=[]):
                server.deck_render("company_blue", "Freeform", "Title", "Subtitle", "## Slide\n", generation_mode="freeform")
                deck_dir = next(root.glob("mcp-Freeform--*"))
                deck_id = deck_dir.name.rsplit("--", 1)[1]
                qmd = deck_dir / "deck.qmd"
                self.assertEqual(server._qmd_generation_mode(qmd), "freeform")
                server.deck_update(deck_id, "## Updated\n")
                self.assertEqual(server._qmd_generation_mode(qmd), "freeform")
                self.assertIn("## Updated", qmd.read_text(encoding="utf-8"))

    def test_separated_deck_render_update_reuses_design_and_reports_contract_errors(self):
        from scripts.separated_content_design import compose

        qmd_body = '## Checklist {slide-id="slide-one"}\n\n::: {#card}\n### 出発前\n- **財布** を入れる\n- 予約情報を確認\n:::\n'
        design = "slides:\n- slide_id: slide-one\n  blocks:\n    card: {x: 2, y: 2, width: 9, height: 5, shape: round_rect}\n"
        replacement = "slides:\n- slide_id: slide-one\n  blocks:\n    card: {x: 3, y: 2, width: 8, height: 5, shape: round_rect}\n"
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            preview = root / "slide-0001.png"
            preview.write_bytes(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8Xw8AAwMCAO+ip1sAAAAASUVORK5CYII="))

            def render(qmd):
                deck_dir = qmd.parent
                try:
                    result = compose(qmd, deck_dir / "deck.design.yaml", qmd.with_suffix(".pptx"))
                except Exception as exc:
                    raise server.StageError("separation", "separated contract failed", 1,
                                            json.dumps({"status": "incomplete", "error": str(exc)})) from exc
                preview_path = deck_dir / "slide-0001.png"
                preview_path.write_bytes(preview.read_bytes())
                return json.dumps({"status": "success", "warnings": result.warnings}), 0

            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_render_in_container", side_effect=render), patch.object(server, "_powerpoint_export", side_effect=lambda deck, pptx: [deck / "slide-0001.png"]):
                created = server.deck_render("company_blue", "Separated", "Checklist", "", qmd_body,
                                             generation_mode="separated", design_yaml=design)
                summary = json.loads(created[0].text)
                deck_id = summary["deck_id"]
                deck_dir = Path(summary["qmd_path"]).parent
                self.assertEqual(summary["status"], "success")
                self.assertEqual(summary["design_check"]["generation_mode"], "separated")
                self.assertEqual(server._qmd_generation_mode(deck_dir / "deck.qmd"), "separated")
                self.assertEqual((deck_dir / "deck.design.yaml").read_text(encoding="utf-8"), design)

                server.deck_update(deck_id, qmd_body.replace("予約情報", "予定表"))
                self.assertIn("予定表", (deck_dir / "deck.qmd").read_text(encoding="utf-8"))
                self.assertEqual((deck_dir / "deck.design.yaml").read_text(encoding="utf-8"), design)
                server.deck_update(deck_id, qmd_body, design_yaml=replacement)
                self.assertEqual((deck_dir / "deck.design.yaml").read_text(encoding="utf-8"), replacement)

                invalid = server.deck_update(deck_id, qmd_body.replace("#card", "#missing"))
                invalid_summary = json.loads(invalid[0].text)
                self.assertEqual(invalid_summary["status"], "incomplete")
                self.assertEqual(invalid_summary["design_check"]["state"], "blocked")
                self.assertEqual(invalid_summary["design_check"]["issues"][0]["code"], "separated_contract_violation")
                self.assertTrue(invalid_summary["warnings"])
                self.assertIsNotNone(invalid_summary["design_warning"])
                self.assertTrue((deck_dir / "deck.pptx").is_file())
                metadata = json.loads((deck_dir / "deck.json").read_text(encoding="utf-8"))
                self.assertTrue(metadata["render_failed"])

                preview = server.deck_preview(deck_id)
                preview_summary = json.loads(preview[0].text)
                self.assertEqual(preview_summary["slide_count"], 1)
                self.assertTrue(any(block.type == "image" for block in preview[1:]))
                self.assertEqual(preview_summary["status"], "incomplete")
                self.assertEqual(preview_summary["design_check"]["state"], "not_checked")
                self.assertTrue(preview_summary["warnings"])
                self.assertIn("Separated content/design contract failed", preview_summary["warnings"][0])
                self.assertIsNotNone(preview_summary["design_warning"])

                mismatched_design = server.deck_update(deck_id, qmd_body, design_yaml=design.replace("slide-one", "slide-other"))
                mismatch_summary = json.loads(mismatched_design[0].text)
                self.assertEqual(mismatch_summary["status"], "incomplete")
                self.assertIn("slide_id mismatch", mismatch_summary["warnings"][0])
                self.assertEqual(json.loads(server.deck_preview(deck_id)[0].text)["status"], "incomplete")

                missing_design = server.deck_render("company_blue", "Separated missing", "Checklist", "", qmd_body,
                                                     generation_mode="separated")
                missing_summary = json.loads(missing_design[0].text)
                self.assertEqual(missing_summary["status"], "incomplete")
                self.assertIn("could not be read", missing_summary["warnings"][0])

    def test_default_mode_and_design_warning_contract(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            def render_summary(deck_id):
                deck_dir, _metadata, qmd = server._read_deck(deck_id)
                template = Path(__file__).parents[1] / "mcp" / "templates" / "company_blue" / "template.pptx"
                import shutil
                shutil.copy2(template, qmd.with_suffix(".pptx"))
                # Trim the copied template to the QMD slide count so the
                # design check can reconcile parsed and rendered slides.
                body = server._parse_qmd(qmd.read_text(encoding="utf-8"))[2]
                wanted = max(1, len(re.findall(r"(?m)^##\s+", body)))
                presentation = Presentation(str(qmd.with_suffix(".pptx")))
                while len(presentation.slides) > wanted:
                    slide_id = presentation.slides[-1].slide_id
                    for index, slide in enumerate(presentation.slides):
                        if slide.slide_id == slide_id:
                            r_id = presentation.slides._sldIdLst[index].rId
                            presentation.part.drop_rel(r_id)
                            del presentation.slides._sldIdLst[index]
                            break
                presentation.save(str(qmd.with_suffix(".pptx")))
                preview = deck_dir / "slide-0001.png"
                preview.write_bytes(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8Xw8AAwMCAO+ip1sAAAAASUVORK5CYII="))
                with patch.object(server, "_powerpoint_export", return_value=[preview]):
                    return server._render_deck(deck_id)
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_run_render", side_effect=render_summary):
                response = server.deck_render("company_blue", "Default", "Title", "Subtitle", "## Slide\n\n- one\n- two\n")
                summary = json.loads(response[0].text)
                self.assertNotIn("template_warning", summary)
                self.assertNotIn("design_warnings", summary)
                deck_dir = next(root.glob("mcp-Default--*"))
                qmd = deck_dir / "deck.qmd"
                self.assertEqual(server._qmd_generation_mode(qmd), "freeform")
                self.assertIn("design_warning", summary)
                self.assertEqual(summary["status"], "incomplete")
                self.assertEqual(summary["design_check"]["state"], "blocked")
                self.assertEqual(summary["design_check"]["issues"][0]["code"], "missing_slide_elements")
                self.assertIsNotNone(summary["design_warning"])
                self.assertIsInstance(summary["warnings"], list)

                # Same deck_id update: a valid fence beside a sub-heading
                # remains incomplete, and design_warning follows the check.
                fixed_body = "## Slide\n\n### 補足\n\n```slide-elements\n- {id: a, type: arrow, x: 2, y: 5, width: 4, height: 0}\n```\n"
                fixed = server.deck_update(summary["deck_id"], fixed_body)
                fixed_summary = json.loads(fixed[0].text)
                self.assertEqual(fixed_summary["deck_id"], summary["deck_id"])
                self.assertEqual(fixed_summary["status"], "incomplete")
                self.assertEqual(fixed_summary["design_check"]["state"], "blocked")
                self.assertEqual(fixed_summary["design_check"]["issues"][0]["code"], "body_with_slide_elements")
                self.assertIsNotNone(fixed_summary["design_warning"])

                explicit_legacy = server.deck_render("company_blue", "Legacy", "Title", "Subtitle", "## Slide\n\nText", "legacy")
                legacy_summary = json.loads(explicit_legacy[0].text)
                self.assertIn("design_warning", legacy_summary)
                self.assertIsNotNone(legacy_summary["design_warning"])
                self.assertEqual(legacy_summary["status"], "success")
                self.assertEqual(legacy_summary["design_check"]["state"], "accepted_simple")

                clean_body = "## Slide\n\n```slide-elements\n[]\n```\n"
                clean = server.deck_render("company_blue", "Clean", "Title", "Subtitle", clean_body)
                clean_summary = json.loads(clean[0].text)
                self.assertEqual(clean_summary["warnings"], [])
                self.assertEqual(clean_summary["status"], "incomplete")
                self.assertEqual(clean_summary["design_check"]["issues"][0]["code"], "empty_slide_elements")

    def test_design_check_contract(self):
        front = "---\ntitle: \"T\"\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n"
        def check(body, rendered=1, mode="freeform"):
            with tempfile.TemporaryDirectory() as directory:
                qmd = Path(directory) / "deck.qmd"
                qmd.write_text(front + body, encoding="utf-8")
                return server._design_check(qmd, mode, rendered)
        # All pages missing elements: every page reported in order.
        result = check("## One {slide-id=\"slide-a\"}\n\nText\n\n## Two {slide-id=\"slide-b\"}\n\nText\n", rendered=2)
        self.assertEqual(result["state"], "blocked")
        self.assertEqual([i["slide_number"] for i in result["issues"]], [1, 2])
        self.assertEqual([i["slide_id"] for i in result["issues"]], ["slide-a", "slide-b"])
        self.assertTrue(all(i["code"] == "missing_slide_elements" and i["blocking"] for i in result["issues"]))
        self.assertEqual(result["next_action"], "revise_with_deck_update")
        # Empty fence and non-effective elements do not pass.
        self.assertEqual(check("## S\n\n```slide-elements\n[]\n```\n")["issues"][0]["code"], "empty_slide_elements")
        blank = "## S\n\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, w: 5, h: 1, text: \"  \"}\n```\n"
        self.assertEqual(check(blank)["issues"][0]["code"], "no_effective_elements")
        # A single effective element passes; an empty shape still draws.
        single = "## S\n\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, w: 5, h: 1, text: \"Hello\"}\n```\n"
        self.assertEqual(check(single)["state"], "passed")
        shape = "## S\n\n```slide-elements\n- {id: c, type: shape, shape: round_rect, x: 1, y: 1, w: 5, h: 3}\n```\n"
        self.assertEqual(check(shape)["state"], "passed")
        # Code examples inside notes and sub-headings are not slides/elements.
        noted = "## S\n\n### Sub\n\nText\n\n::: {.notes}\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, w: 5, h: 1, text: \"x\"}\n```\n:::\n"
        self.assertEqual(check(noted)["issues"][0]["code"], "missing_slide_elements")
        # width/height aliases follow renderer normalization (w/h win).
        arrow_alias = "## S\n\n```slide-elements\n- {id: a, type: arrow, x: 2, y: 5, width: 4, height: 0}\n```\n"
        self.assertEqual(check(arrow_alias)["state"], "passed")
        line_alias = "## S\n\n```slide-elements\n- {id: l, type: line, x: 2, y: 5, width: 0, height: 3}\n```\n"
        self.assertEqual(check(line_alias)["state"], "passed")
        shape_alias = "## S\n\n```slide-elements\n- {id: c, type: shape, shape: round_rect, x: 1, y: 1, width: 5, height: 3}\n```\n"
        self.assertEqual(check(shape_alias)["state"], "passed")
        text_alias = "## S\n\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, width: 5, height: 1, text: \"Hello\"}\n```\n"
        self.assertEqual(check(text_alias)["state"], "passed")
        image_alias = "## S\n\n```slide-elements\n- {id: i, type: image, x: 1, y: 1, width: 5, height: 3, src: \"hero.png\"}\n```\n"
        self.assertEqual(check(image_alias)["state"], "passed")
        zero_alias = "## S\n\n```slide-elements\n- {id: c, type: shape, shape: round_rect, x: 1, y: 1, width: 0, height: 3}\n```\n"
        self.assertEqual(check(zero_alias)["issues"][0]["code"], "no_effective_elements")
        w_wins = "## S\n\n```slide-elements\n- {id: c, type: shape, shape: round_rect, x: 1, y: 1, w: 0, width: 5, h: 3}\n```\n"
        self.assertEqual(check(w_wins)["issues"][0]["code"], "no_effective_elements")
        # Every non-empty line left beside a valid fence is rendered as body.
        subheaded = "## S\n\n### 補足\n\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, w: 5, h: 1, text: \"Hello\"}\n```\n"
        self.assertEqual(check(subheaded)["state"], "blocked")
        self.assertEqual(check(subheaded)["issues"][0]["code"], "body_with_slide_elements")
        directive = "## S\n\n:::\n\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, w: 5, h: 1, text: \"Hello\"}\n```\n"
        self.assertEqual(check(directive)["issues"][0]["code"], "body_with_slide_elements")
        fenced = "## S\n\n```\n\n```slide-elements\n- {id: t, type: text, x: 1, y: 1, w: 5, h: 1, text: \"Hello\"}\n```\n"
        self.assertEqual(check(fenced)["issues"][0]["code"], "body_with_slide_elements")
        notes_only = "## S\n\n::: {.notes}\nPresenter note\n:::\n\n" + single.split("\n", 2)[2]
        self.assertEqual(check(notes_only)["state"], "passed")
        # Explicit legacy is accepted_simple; count mismatch is not_checked.
        legacy = check("## S\n\nText\n", mode="legacy")
        self.assertEqual(legacy["state"], "accepted_simple")
        mismatch = check(single, rendered=2)
        self.assertEqual(mismatch["state"], "not_checked")
        self.assertEqual(mismatch["issues"][0]["code"], "design_check_unavailable")

    def test_run_render_failure_status_failed(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            deck_dir = root / "deck"
            deck_dir.mkdir()
            (deck_dir / "deck.qmd").write_text("---\ntitle: \"T\"\n---\n\n## S\n", encoding="utf-8")
            metadata = {"deck_id": "a" * 32}
            (deck_dir / "deck.json").write_text(json.dumps(metadata), encoding="utf-8")
            with patch.object(server, "_read_deck", return_value=(deck_dir, dict(metadata), deck_dir / "deck.qmd")), patch.object(server, "_render_in_container", side_effect=RuntimeError("boom")):
                result = server._run_render("a" * 32)
            summary = json.loads(result[0].text)
            self.assertEqual(summary["status"], "failed")
            self.assertIn("error", summary)
            saved = json.loads((deck_dir / "deck.json").read_text(encoding="utf-8"))
            self.assertTrue(saved["render_failed"])

    def test_template_info_design_default_is_first_key(self):
        info = server.template_info("company_blue")
        self.assertEqual(next(iter(info)), "design_default")
        self.assertEqual(info["design_default"], "freeform slide-elements for new decks; see the creation guide")
        self.assertEqual(info["materials"]["shape_and_color_samples"]["card"]["line_width_pt"], 4.5)
        self.assertEqual(info["materials"]["shape_and_color_samples"]["arrow"]["shape"], "block_arrow")

    def test_template_info_exposes_design_guidance_and_existing_material_samples(self):
        info = server.template_info("company_blue")
        self.assertEqual(next(iter(info)), "design_default")
        self.assertIn("how_to_design_with_this_template", info)
        guidance = " ".join(info["how_to_design_with_this_template"])
        for phrase in ("sample deck", "get_creation_guide", "supported QMD properties", "line_width", "arrow_style"):
            self.assertIn(phrase, guidance)
        materials = info["materials"]["shape_and_color_samples"]
        self.assertEqual(materials["card"]["fill_color_hex"], "#FFFFFF")
        self.assertEqual(materials["card"]["line_color_hex"], "#0066FF")
        self.assertEqual(materials["card"]["line_width_pt"], 4.5)
        self.assertEqual(materials["arrow"], {"shape": "block_arrow", "fill_color_hex": "#0066FF"})
        self.assertEqual(info["sample_deck_path"], "mcp/templates/company_blue/sample_template.pptx")
        self.assertEqual(info["materials"]["sample_deck_path"], info["sample_deck_path"])

    def test_freeform_explicit_styles_survive_saved_pptx_reopen_without_material_injection(self):
        import sys
        scripts = str(Path(__file__).parents[1] / "scripts")
        if scripts not in sys.path:
            sys.path.insert(0, scripts)
        import freeform_pptx

        template = server.TEMPLATE_ROOT / "company_blue" / "template.pptx"
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            qmd = root / "deck.qmd"
            qmd.write_text(
                "---\nmd-slide-tool-format: freeform-v1\nreference-doc: " + str(template).replace("\\", "/") +
                "\ntemplate-id: company_blue\n---\n\n## Slide\n\n```slide-elements\n" +
                "- id: card-explicit\n  type: shape\n  shape: round_rect\n  x: 2\n  y: 3\n  w: 8\n  h: 4\n  fill: '#FF0000'\n  line_color: '#00FF00'\n  line_width: 2\n" +
                "- id: card-omitted\n  type: shape\n  shape: round_rect\n  x: 12\n  y: 3\n  w: 8\n  h: 4\n" +
                "- id: arrow-explicit\n  type: arrow\n  x: 2\n  y: 9\n  w: 4\n  h: 0\n  arrow_style: line\n  color: '#0000FF'\n```\n",
                encoding="utf-8",
            )
            output = root / "deck.pptx"
            freeform_pptx.generate(output, qmd)
            prs = Presentation(str(output))
            shapes = {shape.name: shape for shape in prs.slides[0].shapes if shape.name.startswith("mdst-freeform-")}
            explicit = shapes["mdst-freeform-card-explicit"]
            omitted = shapes["mdst-freeform-card-omitted"]
            arrow = shapes["mdst-freeform-arrow-explicit"]
            self.assertEqual(explicit.fill.fore_color.rgb, RGBColor(255, 0, 0))
            self.assertEqual(explicit.line.color.rgb, RGBColor(0, 255, 0))
            self.assertAlmostEqual(explicit.line.width.pt, 2)
            self.assertNotEqual(omitted.fill.fore_color.rgb, RGBColor(255, 255, 255))
            self.assertNotEqual(omitted.line.width.pt, 4.5)
            self.assertAlmostEqual(omitted.line.width.pt, 1.5)
            self.assertEqual(arrow.shape_type, 9)
            self.assertEqual(arrow.line.color.rgb, RGBColor(0, 0, 255))

    def test_freeform_font_family_is_applied_only_when_qmd_specifies_it(self):
        import sys
        scripts = str(Path(__file__).parents[1] / "scripts")
        if scripts not in sys.path:
            sys.path.insert(0, scripts)
        import freeform_pptx

        template = server.TEMPLATE_ROOT / "company_blue" / "template.pptx"
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for requested_font, expected_font in ((None, None), ("Yu Gothic", "Yu Gothic")):
                qmd = root / ("font-specified.qmd" if requested_font else "font-default.qmd")
                metadata = "font_family: Yu Gothic\n" if requested_font else ""
                qmd.write_text(
                    "---\nmd-slide-tool-format: freeform-v1\nreference-doc: " + str(template).replace("\\", "/") +
                    "\ntemplate-id: company_blue\n" + metadata + "---\n\n## Slide\n\n```slide-elements\n" +
                    "- id: label\n  type: text\n  text: Sample\n  x: 2\n  y: 3\n  w: 8\n  h: 2\n```\n",
                    encoding="utf-8",
                )
                output = qmd.with_suffix(".pptx")
                freeform_pptx.generate(output, qmd)
                prs = Presentation(str(output))
                text_shape = next(shape for shape in prs.slides[0].shapes if shape.name == "mdst-freeform-label")
                self.assertEqual(text_shape.text_frame.paragraphs[0].runs[0].font.name, expected_font)

    def test_mcp_authoring_surfaces_have_design_first_material_guidance_without_warning_contract(self):
        self.assertIn("get_creation_guide", server.MCP_INSTRUCTIONS)
        descriptions = " ".join((server.templates_list.__doc__, server.template_info.__doc__, server.get_creation_guide.__doc__, server.deck_render.__doc__, server.deck_update.__doc__))
        self.assertNotIn("template_warning", descriptions)
        self.assertNotIn("design_warnings", descriptions)
        self.assertNotIn("_freeform_design_warnings", server.__dict__)

    def test_freeform_import_tool_updates_paired_qmd_and_rejects_legacy_deck(self):
        import sys
        scripts = str(Path(__file__).parents[1] / "scripts")
        if scripts not in sys.path:
            sys.path.insert(0, scripts)
        import freeform_pptx

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            deck_id = "b" * 32
            deck = root / f"mcp-Test--{deck_id}"
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text(
                "---\ntitle: Test\nmd-slide-tool-format: freeform-v1\ntemplate-id: waves_blue\n"
                "reference-doc: template.pptx\n---\n\n## Slide {slide-id=\"slide-123e4567-e89b-42d3-a456-426614174000\"}\n\n"
                "Keep this body.\n\n```slide-elements\n- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1\n```\n",
                encoding="utf-8",
            )
            import shutil
            template = Path(__file__).parents[1] / "mcp" / "templates" / "waves_blue" / "template.pptx"
            shutil.copy2(template, deck / "template.pptx")
            freeform_pptx.generate(qmd.with_suffix(".pptx"), qmd)
            presentation = Presentation(str(qmd.with_suffix(".pptx")))
            shape = next(item for item in presentation.slides[0].shapes if item.name == "mdst-freeform-label")
            shape.left += 360000
            shape.text_frame.paragraphs[0].runs[0].text = "Edited"
            presentation.save(str(qmd.with_suffix(".pptx")))
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id,
                "last_warnings": ["M7-WARNING: obsolete"], "last_warning_details": [{"message": "obsolete"}],
                "diagnostics_qmd_sha256": "old", "diagnostics_pptx_sha256": "old"}), encoding="utf-8")

            with patch.object(server, "DECKS_ROOT", root):
                result = server.deck_import_freeform_edits(deck_id)
                self.assertEqual(result["updated_elements"], 1)
                self.assertTrue(result["qmd_updated"])
                self.assertIn("text: Edited", qmd.read_text(encoding="utf-8"))
                metadata = json.loads((deck / "deck.json").read_text(encoding="utf-8"))
                self.assertEqual(metadata["pptx_sha256"], hashlib.sha256(qmd.with_suffix(".pptx").read_bytes()).hexdigest())
                self.assertEqual(metadata["rendered_qmd_sha256"], hashlib.sha256(qmd.read_bytes()).hexdigest())
                self.assertEqual(metadata["last_warnings"], [])
                self.assertEqual(metadata["last_warning_details"], [])
                self.assertIsNone(metadata["diagnostics_qmd_sha256"])
                self.assertIsNone(metadata["diagnostics_pptx_sha256"])
                qmd.write_text("---\ntitle: legacy\n---\n", encoding="utf-8")
                with self.assertRaisesRegex(server.DeckError, "not supported.*will not be preserved"):
                    server.deck_import_freeform_edits(deck_id)

    def test_deck_get_qmd_returns_preserved_manifest_entries(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            qmd.write_text("## Slide\n", encoding="utf-8")
            (deck / "deck.preserved.yaml").write_text(
                "schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, reasons: [effect]}\nmappings: []\n",
                encoding="utf-8",
            )
            with patch.object(server, "_read_deck", return_value=(deck, {}, qmd)):
                result = server.deck_get_qmd("d" * 32)
            self.assertEqual(result["preserved_elements"][0]["element_id"], "item")

    def test_deck_update_manual_pptx_hash_guard_runs_before_qmd_write(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            original_qmd = "---\ntitle: Original\nmd-slide-tool-format: freeform-v1\n---\n\n## Slide\n"
            qmd.write_text(original_qmd, encoding="utf-8")
            pptx = deck / "deck.pptx"
            pptx.write_bytes(b"synthetic manual PPTX bytes")
            metadata = {"pptx_sha256": hashlib.sha256(b"previous PPTX bytes").hexdigest()}
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)):
                with self.assertRaisesRegex(server.DeckError, "deck_import_freeform_edits"):
                    server.deck_update("c" * 32, "## Replaced")
            self.assertEqual(qmd.read_text(encoding="utf-8"), original_qmd)

    def test_deck_update_explicit_discard_allows_manual_pptx_hash_mismatch(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            qmd.write_text("---\ntitle: Original\nmd-slide-tool-format: freeform-v1\n---\n\n## Old\n", encoding="utf-8")
            (deck / "deck.pptx").write_bytes(b"synthetic manual PPTX bytes")
            metadata = {"pptx_sha256": hashlib.sha256(b"previous PPTX bytes").hexdigest()}
            summary = server.TextContent(type="text", text=json.dumps({"status": "success"}))
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[summary]):
                result = server.deck_update("c" * 32, "## Replaced", discard_manual_edits=True)
            self.assertEqual(json.loads(result[0].text)["status"], "success")
            self.assertIn("## Replaced", qmd.read_text(encoding="utf-8"))

    def test_deck_update_without_saved_hash_backs_up_previous_pptx_and_warns(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            qmd.write_text("---\ntitle: Original\nmd-slide-tool-format: freeform-v1\n---\n\n## Old\n", encoding="utf-8")
            pptx = deck / "deck.pptx"
            pptx.write_bytes(b"synthetic PPTX without recorded hash")
            expected_hash = hashlib.sha256(pptx.read_bytes()).hexdigest()
            metadata = {}
            summary = server.TextContent(type="text", text=json.dumps({"status": "success"}))
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[summary]):
                result = server.deck_update("c" * 32, "## Replaced")
            backup = deck / "preserved" / f"pre-update-{expected_hash[:8]}.pptx"
            self.assertTrue(backup.is_file())
            self.assertEqual(backup.read_bytes(), b"synthetic PPTX without recorded hash")
            self.assertTrue(any("pre-update-" in warning for warning in json.loads(result[0].text)["warnings"]))

    def test_structural_import_backs_up_manual_pptx_before_hash_acceptance(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            deck_id = "e" * 32
            deck = root / deck_id
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text(
                "---\ntitle: Structure\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\n---\n\n"
                '## First {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\n'
                "```slide-elements\n- {id: label, type: text, text: First, x: 1, y: 1, w: 4, h: 1}\n```\n\n"
                '## Second {slide-id="slide-223e4567-e89b-42d3-a456-426614174000"}\n\n'
                "```slide-elements\n- {id: second, type: text, text: Second, x: 1, y: 1, w: 4, h: 1}\n```\n",
                encoding="utf-8",
            )
            import shutil
            shutil.copy2(Path(__file__).parents[1] / "mcp" / "templates" / "waves_blue" / "template.pptx", deck / "template.pptx")
            pptx = deck / "deck.pptx"
            sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
            import freeform_pptx
            freeform_pptx.generate(pptx, qmd)
            presentation = Presentation(str(pptx))
            presentation.slides[0].name, presentation.slides[1].name = presentation.slides[1].name, presentation.slides[0].name
            extra = presentation.slides.add_slide(presentation.slide_layouts[6])
            extra.name = "slide-223e4567-e89b-42d3-a456-426614174000"
            presentation.save(str(pptx))
            manual_bytes = pptx.read_bytes()
            manual_hash = hashlib.sha256(manual_bytes).hexdigest()
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id, "generation_mode": "freeform"}), encoding="utf-8")

            with patch.object(server, "DECKS_ROOT", root):
                result = server.deck_import_freeform_edits(deck_id)
                backup = deck / "preserved" / f"pre-update-{manual_hash[:8]}.pptx"
                self.assertTrue(backup.is_file())
                self.assertEqual(backup.read_bytes(), manual_bytes)
                self.assertEqual(result["recovery_snapshot"], backup.relative_to(deck).as_posix())
                self.assertTrue(any(result["recovery_snapshot"] in warning for warning in result["warnings"]))
                self.assertTrue(any("reordered" in warning for warning in result["warnings"]))
                (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id, "generation_mode": "freeform",
                    "pptx_sha256": manual_hash}), encoding="utf-8")
                second = server.deck_import_freeform_edits(deck_id)
                self.assertEqual(second["recovery_snapshot"], backup.relative_to(deck).as_posix())
                self.assertEqual(len(list((deck / "preserved").glob("pre-update-*.pptx"))), 1)
                success = server.TextContent(type="text", text=json.dumps({"status": "success", "warnings": []}))
                def render_updated_deck(_deck_id):
                    freeform_pptx.generate(pptx, qmd)
                    current = json.loads((deck / "deck.json").read_text(encoding="utf-8"))
                    current["pptx_sha256"] = hashlib.sha256(pptx.read_bytes()).hexdigest()
                    (deck / "deck.json").write_text(json.dumps(current), encoding="utf-8")
                    return [success]
                with patch.object(server, "_run_render", side_effect=render_updated_deck):
                    server.deck_update(deck_id, qmd.read_text(encoding="utf-8"))
                self.assertEqual(len(list((deck / "preserved").glob("pre-update-*.pptx"))), 1)
                restored = Presentation(str(backup))
                self.assertEqual(len(restored.slides), 3)
                self.assertEqual(len(Presentation(str(pptx)).slides), 2)

    def test_structural_import_snapshot_also_covers_deleted_slides(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            deck_id = "9" * 32
            qmd = deck / "deck.qmd"
            qmd.write_text(
                "---\ntitle: Delete\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\n---\n\n"
                '## First {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\n'
                '## Second {slide-id="slide-223e4567-e89b-42d3-a456-426614174000"}\n',
                encoding="utf-8",
            )
            import shutil
            shutil.copy2(Path(__file__).parents[1] / "mcp" / "templates" / "waves_blue" / "template.pptx", deck / "template.pptx")
            sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
            import freeform_pptx
            pptx = deck / "deck.pptx"
            freeform_pptx.generate(pptx, qmd)
            presentation = Presentation(str(pptx))
            presentation.slides._sldIdLst.remove(presentation.slides._sldIdLst[1])
            presentation.save(str(pptx))
            manual_hash = hashlib.sha256(pptx.read_bytes()).hexdigest()
            (deck / "deck.json").write_text(json.dumps({"deck_id": deck_id, "generation_mode": "freeform"}), encoding="utf-8")
            with patch.object(server, "_read_deck", return_value=(deck, {}, qmd)):
                result = server.deck_import_freeform_edits(deck_id)
            backup = deck / "preserved" / f"pre-update-{manual_hash[:8]}.pptx"
            self.assertTrue(backup.is_file())
            self.assertEqual(backup.read_bytes(), pptx.read_bytes())
            self.assertTrue(any("slide count changed" in warning for warning in result["warnings"]))

    def test_deck_write_path_rejects_escape_and_symlink_targets(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "deck"
            root.mkdir()
            with self.assertRaisesRegex(server.DeckError, "escapes deck directory"):
                server._safe_deck_write_path(root, "../outside/file.pptx")
            outside = Path(directory) / "outside"
            outside.mkdir()
            link = root / "preserved"
            try:
                link.symlink_to(outside, target_is_directory=True)
            except (OSError, NotImplementedError) as exc:
                self.skipTest(f"directory symlink/junction creation unavailable: {exc}")
            with self.assertRaisesRegex(server.DeckError, "escapes deck directory"):
                server._safe_deck_write_path(root, "preserved/pre-update.pptx")
            pptx = root / "deck.pptx"
            pptx.write_bytes(b"manual edit")
            with self.assertRaisesRegex(server.DeckError, "escapes deck directory"):
                server._guard_pptx_before_write(root, {}, pptx)
            self.assertEqual(list(outside.iterdir()), [])

    def test_deck_update_reports_locked_element_text_change_as_ignored(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            original = ('---\nmd-slide-tool-format: freeform-v1\n---\n\n'
                        '## Slide {slide-id="slide-a"}\n\n'
                        '```slide-elements\n- {id: item, type: text, text: Original, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n')
            qmd.write_text(original, encoding="utf-8")
            (deck / "deck.preserved.yaml").write_text(
                'schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, text: Original, snapshot: preserved/source.pptx}\nmappings: []\n',
                encoding="utf-8")
            summary = server.TextContent(type="text", text=json.dumps({"status": "success", "warnings": []}))
            body = ('## Slide {slide-id="slide-a"}\n\n'
                    '```slide-elements\n- {id: item, type: text, text: Changed, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n')
            with patch.object(server, "_read_deck", return_value=(deck, {}, qmd)), \
                 patch.object(server, "_run_render", return_value=[summary]):
                result = server.deck_update("c" * 32, body)
            payload = json.loads(result[0].text)
            self.assertEqual(payload["locked_changes_ignored"], [{"slide_id": "slide-a", "element_id": "item", "field": "text"}])
            self.assertTrue(any("保全中のため変更は反映されていない" in warning for warning in payload["warnings"]))
            self.assertIn("text: Changed", qmd.read_text(encoding="utf-8"))

    def test_deck_update_reports_preserved_title_change_as_ignored(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            qmd.write_text('---\nmd-slide-tool-format: freeform-v1\n---\n\n## Old title {slide-id="slide-a"}\n', encoding="utf-8")
            (deck / "deck.preserved.yaml").write_text(
                'schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: __title__, kind: title, text: Old title, snapshot: preserved/source.pptx}\nmappings: []\n',
                encoding="utf-8")
            summary = server.TextContent(type="text", text=json.dumps({"status": "success", "warnings": []}))
            with patch.object(server, "_read_deck", return_value=(deck, {}, qmd)), \
                 patch.object(server, "_run_render", return_value=[summary]):
                result = server.deck_update("c" * 32, '## New title {slide-id="slide-a"}\n')
            payload = json.loads(result[0].text)
            self.assertEqual(payload["locked_changes_ignored"], [{"slide_id": "slide-a", "element_id": "__title__", "field": "text"}])
            self.assertTrue(any("unlock_preserved" in warning for warning in payload["warnings"]))
            self.assertIn("New title", qmd.read_text(encoding="utf-8"))

    def test_preserved_list_helper_and_update_unlock_selector_are_explicit(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            qmd.write_text(
                "---\nmd-slide-tool-format: freeform-v1\n---\n\n## Slide {slide-id=\"slide-a\"}\n\n"
                "```slide-elements\n- {id: item, type: text, text: Kept, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n",
                encoding="utf-8",
            )
            manifest = deck / "deck.preserved.yaml"
            manifest.write_text(
                "schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, reasons: [effect]}\nmappings: []\n",
                encoding="utf-8",
            )
            summary = server.TextContent(type="text", text=json.dumps({"status": "success", "preserved_elements": []}))
            metadata = {}
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[summary]):
                response = server.deck_update("c" * 32, qmd.read_text(encoding="utf-8"), unlock_preserved=["slide-a:item"])
            self.assertNotIn("locked: true", qmd.read_text(encoding="utf-8"))
            self.assertNotIn("element_id: item", manifest.read_text(encoding="utf-8"))
            self.assertEqual(json.loads(response[0].text)["status"], "success")
            self.assertEqual(len(server.mcp._tool_manager._tools), 14)
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[summary]):
                missing = server.deck_update("c" * 32, qmd.read_text(encoding="utf-8"), unlock_preserved=["slide-a:missing"])
            self.assertTrue(any("slide-a:missing" in warning for warning in json.loads(missing[0].text)["warnings"]))

    def test_failed_unlock_update_restores_preservation_and_allows_retry_or_cancel(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            original_qmd = (
                '---\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\n---\n\n'
                '## Slide {slide-id="slide-a"}\n\n'
                '```slide-elements\n- {id: item, type: shape, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n'
            )
            qmd.write_text(original_qmd, encoding="utf-8")
            sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
            import freeform_pptx
            import shutil
            shutil.copy2(Path(__file__).parents[1] / "mcp" / "templates" / "waves_blue" / "template.pptx", deck / "template.pptx")
            pptx = deck / "deck.pptx"
            freeform_pptx.generate(pptx, qmd)
            manifest = deck / "deck.preserved.yaml"
            original_manifest = (
                "schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, "
                "reasons: [effect], snapshot: preserved/source.pptx}\nmappings: []\n"
            )
            manifest.write_text(original_manifest, encoding="utf-8")
            design = deck / "deck.design.yaml"
            original_design = b"slides: old design\n"
            design.write_bytes(original_design)
            images = deck / "images"
            images.mkdir()
            overwritten_image = images / "overwrite.png"
            deleted_image = images / "deleted.png"
            added_image = images / "added.png"
            overwritten_image.write_bytes(b"original overwrite bytes")
            deleted_image.write_bytes(b"original delete bytes")
            snapshot = deck / "preserved" / "source.pptx"
            snapshot.parent.mkdir()
            snapshot.write_bytes(b"preserved snapshot bytes")
            original_pptx = pptx.read_bytes()
            metadata = {"deck_id": "f" * 32, "generation_mode": "freeform", "title": "Before"}
            (deck / "deck.json").write_text(json.dumps(metadata), encoding="utf-8")
            original_metadata = (deck / "deck.json").read_bytes()
            original_touched_files = {
                design: original_design,
                overwritten_image: overwritten_image.read_bytes(),
                deleted_image: deleted_image.read_bytes(),
                snapshot: snapshot.read_bytes(),
            }
            body = ('## Slide {slide-id="slide-a"}\n\n```slide-elements\n'
                    '- {id: item, type: shape, x: 1, y: 1, w: 2, h: 1}\n```\n')
            bad_body = ('## Slide {slide-id="slide-a"}\n\n```slide-elements\n'
                        '- {id: item, type: shape, x: 1, y: 1, w: null, h: 1}\n```\n')
            def render_bad_qmd(_deck_id):
                # Model a renderer that has already removed an output before
                # failing while rendering the invalid QMD.
                deleted_image.unlink()
                try:
                    freeform_pptx.generate(pptx, qmd)
                except Exception as exc:
                    return [server.TextContent(type="text", text=json.dumps({"status": "failed", "error": str(exc)}))]
                raise AssertionError("invalid drawing QMD unexpectedly rendered")
            succeeded = server.TextContent(type="text", text=json.dumps({"status": "success"}))
            def render_valid_qmd(_deck_id):
                freeform_pptx.generate(pptx, qmd)
                current = json.loads((deck / "deck.json").read_text(encoding="utf-8"))
                current["pptx_sha256"] = hashlib.sha256(pptx.read_bytes()).hexdigest()
                (deck / "deck.json").write_text(json.dumps(current), encoding="utf-8")
                return [succeeded]
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", side_effect=render_bad_qmd):
                response = server.deck_update(
                    "f" * 32,
                    bad_body,
                    design_yaml="slides: replacement design\n",
                    images=[
                        {"filename": "overwrite.png", "content_base64": "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgUbIAAACkAGeY0OCYAAAAAElFTkSuQmCC"},
                        {"filename": "added.png", "content_base64": "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgUbIAAACkAGeY0OCYAAAAAElFTkSuQmCC"},
                    ],
                    unlock_preserved=["slide-a:item"],
                )
            self.assertEqual(json.loads(response[0].text)["status"], "failed")
            self.assertEqual(qmd.read_text(encoding="utf-8"), original_qmd)
            self.assertEqual(manifest.read_text(encoding="utf-8"), original_manifest)
            self.assertEqual(pptx.read_bytes(), original_pptx)
            self.assertEqual((deck / "deck.json").read_bytes(), original_metadata)
            for path, expected in original_touched_files.items():
                self.assertEqual(path.read_bytes(), expected, str(path))
            self.assertFalse(added_image.exists())

            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", side_effect=render_valid_qmd):
                server.deck_update("f" * 32, body, unlock_preserved=["slide-a:item"])
            self.assertNotIn("locked: true", qmd.read_text(encoding="utf-8"))
            self.assertNotIn("element_id: item", manifest.read_text(encoding="utf-8"))

            qmd.write_text(original_qmd, encoding="utf-8")
            manifest.write_text(original_manifest, encoding="utf-8")
            cancel_body = ('## Slide {slide-id="slide-a"}\n\n```slide-elements\n'
                           '- {id: item, type: shape, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n')
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[succeeded]):
                server.deck_update("f" * 32, cancel_body)
            self.assertIn("locked: true", qmd.read_text(encoding="utf-8"))
            self.assertIn("element_id: item", manifest.read_text(encoding="utf-8"))

            normal_update_read_paths = []
            original_read_bytes = Path.read_bytes

            def track_normal_update_reads(path):
                normal_update_read_paths.append(path)
                return original_read_bytes(path)

            with patch.object(Path, "read_bytes", new=track_normal_update_reads), \
                 patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[succeeded]):
                server.deck_update("f" * 32, cancel_body)
            self.assertNotIn(pptx, normal_update_read_paths)
            self.assertTrue(set(normal_update_read_paths).isdisjoint({overwritten_image, deleted_image}))

            before_write_failure = {
                qmd: qmd.read_bytes(),
                manifest: manifest.read_bytes(),
                pptx: pptx.read_bytes(),
                deck / "deck.json": (deck / "deck.json").read_bytes(),
                design: design.read_bytes(),
                overwritten_image: overwritten_image.read_bytes(),
                deleted_image: deleted_image.read_bytes(),
                snapshot: snapshot.read_bytes(),
            }
            injected_error = OSError("forced QMD write failure")
            failure_seen = False
            original_write_text = Path.write_text
            original_write_bytes = Path.write_bytes

            def fail_design_text(path, data, *args, **kwargs):
                nonlocal failure_seen
                if path == qmd and not failure_seen:
                    failure_seen = True
                    raise injected_error
                return original_write_text(path, data, *args, **kwargs)

            def fail_design_bytes(path, data, *args, **kwargs):
                nonlocal failure_seen
                if path == qmd and not failure_seen:
                    failure_seen = True
                    raise injected_error
                return original_write_bytes(path, data, *args, **kwargs)

            with patch.object(Path, "write_text", new=fail_design_text), \
                 patch.object(Path, "write_bytes", new=fail_design_bytes), \
                 patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render") as render:
                with self.assertRaises(OSError) as caught:
                    server.deck_update(
                        "f" * 32,
                        body,
                        design_yaml="slides: write failure design\n",
                        images=[{"filename": "overwrite.png", "content_base64": "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgUbIAAACkAGeY0OCYAAAAAElFTkSuQmCC"}],
                        unlock_preserved=["slide-a:item"],
                    )
            self.assertIs(caught.exception, injected_error)
            self.assertTrue(failure_seen)
            render.assert_not_called()
            for path, expected in before_write_failure.items():
                self.assertEqual(path.read_bytes(), expected, str(path))

            injected_error = OSError("original QMD write failure")
            rollback_error = RuntimeError("supplemental rollback failure")
            failure_seen = False
            with patch.object(Path, "write_text", new=fail_design_text), \
                 patch.object(Path, "write_bytes", new=fail_design_bytes), \
                 patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render") as render, \
                 patch.object(server, "_restore_update_files", side_effect=rollback_error):
                with self.assertRaises(OSError) as caught:
                    server.deck_update(
                        "f" * 32,
                        body,
                        design_yaml="slides: rollback failure design\n",
                        images=[{"filename": "overwrite.png", "content_base64": "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgUbIAAACkAGeY0OCYAAAAAElFTkSuQmCC"}],
                        unlock_preserved=["slide-a:item"],
                    )
            self.assertIs(caught.exception, injected_error)
            self.assertTrue(failure_seen)
            render.assert_not_called()
            self.assertTrue(any("supplemental rollback failure" in note
                                for note in getattr(caught.exception, "__notes__", [])))

    def test_preview_failure_after_m3_render_commit_restores_all_update_files(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            original_qmd = (
                '---\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\n---\n\n'
                '## Slide {slide-id="slide-a"}\n\n'
                '```slide-elements\n- {id: item, type: shape, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n'
            )
            qmd.write_text(original_qmd, encoding="utf-8")
            pptx = deck / "deck.pptx"
            original_pptx = b"previous committed pptx"
            pptx.write_bytes(original_pptx)
            manifest = deck / "deck.preserved.yaml"
            original_manifest = (
                "schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, "
                "reasons: [effect]}\nmappings: []\n"
            )
            manifest.write_text(original_manifest, encoding="utf-8")
            design = deck / "deck.design.yaml"
            original_design = b"slides: old design\n"
            design.write_bytes(original_design)
            image_dir = deck / "images"
            image_dir.mkdir()
            original_image = image_dir / "existing.png"
            original_image_bytes = b"previous image bytes"
            original_image.write_bytes(original_image_bytes)

            metadata = {
                "deck_id": "f" * 32, "generation_mode": "freeform", "title": "Before",
                "pptx_sha256": hashlib.sha256(original_pptx).hexdigest(),
            }
            metadata_path = deck / "deck.json"
            metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
            original_metadata = metadata_path.read_bytes()

            document_id = "document-00000000-0000-4000-8000-000000000001"
            assets_path = deck / "deck.assets.json"
            original_assets = json.dumps({
                "schemaVersion": 2, "documentId": document_id,
                "slideSize": {"width": 1, "height": 1}, "elements": [],
            }).encode("utf-8")
            assets_path.write_bytes(original_assets)
            sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
            from m3_checkpoint import baseline_path, checkpoint_path
            checkpoint = checkpoint_path(deck, document_id)
            baseline = baseline_path(deck, document_id)
            baseline.parent.mkdir(parents=True)
            original_baseline = b"previous QMD baseline\n"
            baseline.write_bytes(original_baseline)
            # The render commit updates this existing checkpoint. A failed preview
            # must restore its previous bytes along with assets and the baseline.
            original_checkpoint = b'{"operation":"render","prior":true}\n'
            checkpoint.write_bytes(original_checkpoint)

            snapshot = {
                qmd: qmd.read_bytes(), pptx: original_pptx,
                manifest: manifest.read_bytes(), metadata_path: original_metadata,
                design: original_design, original_image: original_image_bytes,
                assets_path: original_assets, checkpoint: original_checkpoint,
                baseline: original_baseline,
            }
            body = ('## Slide {slide-id="slide-a"}\n\n```slide-elements\n'
                    '- {id: item, type: shape, x: 1, y: 1, w: 3, h: 1}\n```\n')
            commit_script = Path(__file__).parents[1] / "scripts" / "m3_render_commit.py"

            def commit_render(_qmd):
                candidate_pptx = deck / "candidate.pptx"
                candidate_assets = deck / "candidate.assets.json"
                candidate_pptx.write_bytes(b"new committed pptx")
                candidate_assets.write_text(json.dumps({
                    "schemaVersion": 2, "documentId": document_id,
                    "slideSize": {"width": 1, "height": 1}, "elements": [],
                }), encoding="utf-8")
                completed = subprocess.run([
                    sys.executable, str(commit_script), "--qmd", str(qmd),
                    "--pptx", str(candidate_pptx), "--assets", str(candidate_assets),
                    "--qmd-sha256", hashlib.sha256(qmd.read_bytes()).hexdigest(),
                ], capture_output=True, text=True, check=False)
                self.assertEqual(completed.returncode, 0, completed.stderr)
                return "M3 render committed", None

            def fail_preview(_deck_dir, _pptx_path):
                # Confirm the M3 transaction has already replaced every managed
                # render artifact before preview export fails.
                self.assertEqual(pptx.read_bytes(), b"new committed pptx")
                self.assertNotEqual(assets_path.read_bytes(), original_assets)
                self.assertTrue(checkpoint.is_file())
                self.assertNotEqual(baseline.read_bytes(), original_baseline)
                raise RuntimeError("forced preview export failure")

            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_render_in_container", side_effect=commit_render), \
                 patch.object(server, "_powerpoint_export", side_effect=fail_preview):
                response = server.deck_update(
                    "f" * 32, body, design_yaml="slides: replacement design\n",
                    images=[{"filename": "new.png", "content_base64": "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgUbIAAACkAGeY0OCYAAAAAElFTkSuQmCC"}],
                    unlock_preserved=["slide-a:item"],
                )

            self.assertEqual(json.loads(response[0].text)["status"], "failed")
            for path, expected in snapshot.items():
                self.assertEqual(path.read_bytes(), expected, str(path))
            self.assertFalse((image_dir / "new.png").exists())
            self.assertIn("locked: true", qmd.read_text(encoding="utf-8"))
            self.assertIn("element_id: item", manifest.read_text(encoding="utf-8"))

            # Retry with an explicit unlock succeeds, while an ordinary update
            # still keeps the preservation entry and locked QMD marker intact.
            success = server.TextContent(type="text", text=json.dumps({"status": "success"}))
            metadata = json.loads(original_metadata)
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[success]):
                retry = server.deck_update("f" * 32, body, unlock_preserved=["slide-a:item"])
            self.assertEqual(json.loads(retry[0].text)["status"], "success")
            self.assertNotIn("locked: true", qmd.read_text(encoding="utf-8"))
            self.assertNotIn("element_id: item", manifest.read_text(encoding="utf-8"))

            for path, expected in snapshot.items():
                path.write_bytes(expected)
            metadata = json.loads(original_metadata)
            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_run_render", return_value=[success]):
                server.deck_update("f" * 32, qmd.read_text(encoding="utf-8"))
            self.assertIn("locked: true", qmd.read_text(encoding="utf-8"))
            self.assertIn("element_id: item", manifest.read_text(encoding="utf-8"))

    def test_first_m3_preview_failure_removes_new_management_files(self):
        with tempfile.TemporaryDirectory() as directory:
            deck = Path(directory)
            qmd = deck / "deck.qmd"
            qmd.write_text(
                '---\nmd-slide-tool-format: freeform-v1\nreference-doc: template.pptx\n---\n\n'
                '## Slide {slide-id="slide-a"}\n\n'
                '```slide-elements\n- {id: item, type: shape, x: 1, y: 1, w: 2, h: 1, locked: true}\n```\n',
                encoding="utf-8",
            )
            pptx = deck / "deck.pptx"
            original_pptx = b"previous unmanaged pptx"
            pptx.write_bytes(original_pptx)
            manifest = deck / "deck.preserved.yaml"
            original_manifest = (
                "schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, "
                "reasons: [effect]}\nmappings: []\n"
            )
            manifest.write_text(original_manifest, encoding="utf-8")
            assets = deck / "deck.assets.json"
            document_id = "document-00000000-0000-4000-8000-000000000002"
            sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
            from m3_checkpoint import baseline_path, checkpoint_path
            checkpoint = checkpoint_path(deck, document_id)
            baseline = baseline_path(deck, document_id)
            self.assertFalse(assets.exists())
            self.assertFalse(checkpoint.exists())
            self.assertFalse(baseline.exists())

            metadata = {
                "deck_id": "e" * 32, "generation_mode": "freeform", "title": "Before",
                "pptx_sha256": hashlib.sha256(original_pptx).hexdigest(),
            }
            metadata_path = deck / "deck.json"
            metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
            original_metadata = metadata_path.read_bytes()
            body = ('## Slide {slide-id="slide-a"}\n\n```slide-elements\n'
                    '- {id: item, type: shape, x: 1, y: 1, w: 3, h: 1}\n```\n')
            commit_script = Path(__file__).parents[1] / "scripts" / "m3_render_commit.py"

            def commit_first_render(_qmd):
                candidate_pptx = deck / "candidate.pptx"
                candidate_assets = deck / "candidate.assets.json"
                candidate_pptx.write_bytes(b"first committed pptx")
                candidate_assets.write_text(json.dumps({
                    "schemaVersion": 2, "documentId": document_id,
                    "slideSize": {"width": 1, "height": 1}, "elements": [],
                }), encoding="utf-8")
                completed = subprocess.run([
                    sys.executable, str(commit_script), "--qmd", str(qmd),
                    "--pptx", str(candidate_pptx), "--assets", str(candidate_assets),
                    "--qmd-sha256", hashlib.sha256(qmd.read_bytes()).hexdigest(),
                ], capture_output=True, text=True, check=False)
                self.assertEqual(completed.returncode, 0, completed.stderr)
                return "M3 render committed", None

            def fail_preview(_deck_dir, _pptx_path):
                self.assertTrue(assets.is_file())
                self.assertTrue(checkpoint.is_file())
                self.assertTrue(baseline.is_file())
                raise RuntimeError("forced first-render preview failure")

            with patch.object(server, "_read_deck", return_value=(deck, metadata, qmd)), \
                 patch.object(server, "_render_in_container", side_effect=commit_first_render), \
                 patch.object(server, "_powerpoint_export", side_effect=fail_preview):
                response = server.deck_update(
                    "e" * 32, body, unlock_preserved=["slide-a:item"],
                )

            self.assertEqual(json.loads(response[0].text)["status"], "failed")
            self.assertEqual(pptx.read_bytes(), original_pptx)
            self.assertEqual(manifest.read_text(encoding="utf-8"), original_manifest)
            self.assertEqual(metadata_path.read_bytes(), original_metadata)
            self.assertFalse(assets.exists())
            self.assertFalse(checkpoint.exists())
            self.assertFalse(baseline.exists())

    def test_deck_render_creates_first_m3_assets_with_document_uuid(self):
        m3_entry = Path("/work/scripts/m3_entry.py")
        if not m3_entry.is_file():
            self.skipTest("MCP deck render integration requires the Dev Container /work mount")
        with tempfile.TemporaryDirectory(prefix=".mcp-test-decks-", dir=server.ROOT) as directory:
            fake_png = Path(directory) / "mock.png"
            fake_png.write_bytes(b"png")

            def run_m3(qmd):
                result = subprocess.run(
                    [sys.executable, str(m3_entry), "render", str(qmd)],
                    capture_output=True, text=True, timeout=180,
                )
                if result.returncode:
                    raise RuntimeError(result.stderr[-4000:])
                return (result.stdout or "") + "\n" + (result.stderr or ""), result.returncode

            with patch.object(server, "DECKS_ROOT", Path(directory) / "decks"), \
                 patch.object(server, "_render_in_container", side_effect=run_m3), \
                 patch.object(server, "_powerpoint_export", return_value=[fake_png]):
                response = server.deck_render("company_blue", "Test", "Test title", "Test subtitle", "## One\n\n::: {.flowv}\n- A | B\n:::")

            summary = json.loads(response[0].text)
            deck_dir = Path(directory) / "decks" / f"mcp-Test--{summary['deck_id']}"
            assets_files = list(deck_dir.glob("*.assets.json"))
            self.assertEqual(len(assets_files), 1)
            assets = json.loads(assets_files[0].read_text(encoding="utf-8"))
            document_id = assets.get("documentId") or assets.get("document-id")
            self.assertRegex(document_id, r"^document-[0-9a-f-]{36}$")
            self.assertEqual(summary["warnings"], [])
            self.assertEqual(summary["warning_details"], [])
            with patch.object(server, "DECKS_ROOT", Path(directory) / "decks"), \
                 patch.object(server, "_render_in_container", side_effect=run_m3), \
                 patch.object(server, "_powerpoint_export", return_value=[fake_png]):
                update = server.deck_update(summary["deck_id"], "## Updated\n\n::: {.flowv}\n- A | B\n:::", title="Updated title")
            updated_assets = json.loads(assets_files[0].read_text(encoding="utf-8"))
            self.assertEqual(updated_assets.get("documentId") or updated_assets.get("document-id"), document_id)
            self.assertEqual(json.loads(update[0].text)["deck_id"], summary["deck_id"])


class McpServerProjectsAndImageTests(unittest.TestCase):
    def _deck(self, root: Path, deck_id: str = "a" * 32, slots: bool = True):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Cm, Inches, Pt

        folder = root / f"mcp-Example--{deck_id}"
        folder.mkdir(parents=True)
        (folder / "deck.json").write_text(json.dumps({
            "deck_id": deck_id, "name": "Example", "title": "Title", "updated_at": "now",
        }), encoding="utf-8")
        qmd = folder / "deck.qmd"
        qmd.write_text("---\ntitle: Title\n---\n\n## Slide\n", encoding="utf-8")
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        if slots:
            coordinate_bg = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1),
            )
            coordinate_bg.fill.background()
            coordinate_bg.line.width = Pt(2.25)
            coordinate_label = slide.shapes.add_textbox(
                coordinate_bg.left + Cm(.15), coordinate_bg.top + Cm(.12),
                coordinate_bg.width - Cm(.30), coordinate_bg.height - Cm(.24),
            )
            coordinate_label.text = "画像スロット：hero\nメイン画像"

            card_bg = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4), Inches(1), Inches(1.5), Inches(1),
            )
            card_bg.fill.background()
            card_bg.line.width = Pt(1.5)
            card_label = slide.shapes.add_textbox(Inches(4.1), Inches(1.1), Inches(1.3), Inches(.8))
            card_label.text = "portrait.png\n人物写真"
        pptx = folder / "deck.pptx"
        presentation.save(pptx)
        metadata_path = folder / "deck.json"
        metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
        metadata["pptx_sha256"] = hashlib.sha256(pptx.read_bytes()).hexdigest()
        metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
        return folder, qmd, pptx

    def _overlapping_slots_deck(self, root: Path, coordinate: bool, card_image: bool):
        from pptx import Presentation
        from pptx.enum.text import MSO_ANCHOR
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Cm, Pt

        deck_id = "e" * 32
        folder = root / f"mcp-Example--{deck_id}"
        folder.mkdir(parents=True)
        (folder / "deck.json").write_text(json.dumps({
            "deck_id": deck_id, "name": "Example", "title": "Title", "updated_at": "now",
        }), encoding="utf-8")
        qmd = folder / "deck.qmd"
        qmd.write_text("---\ntitle: Title\n---\n\n## Slide\n", encoding="utf-8")
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])

        if coordinate:
            # This card overlaps the coordinate slot and contains the center of
            # its label, reproducing the old smallest-containing-shape mistake.
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(22.53), Cm(6.1), Cm(9.07), Cm(7.2))
            card.fill.background()
            card.line.width = Pt(2.25)
            card_text = slide.shapes.add_textbox(Cm(23), Cm(7), Cm(3), Cm(1))
            card_text.text = "確認"

            background = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(20), Cm(10), Cm(12), Cm(6))
            background.fill.background()
            background.line.width = Pt(2.25)
            label = slide.shapes.add_textbox(Cm(20.15), Cm(10.12), Cm(11.7), Cm(5.76))
            label.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            label.text = "画像スロット：main.png"

        if card_image:
            background = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(2.15), Cm(8.46), Cm(8.77), Cm(4.72))
            background.fill.background()
            background.line.width = Pt(1.5)
            label = slide.shapes.add_textbox(Cm(2.27), Cm(8.52), Cm(8.53), Cm(4.6))
            label.text = "prep.png"

        pptx = folder / "deck.pptx"
        presentation.save(pptx)
        metadata_path = folder / "deck.json"
        metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
        metadata["pptx_sha256"] = hashlib.sha256(pptx.read_bytes()).hexdigest()
        metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
        return deck_id, folder, pptx

    def _fill_overlap_fixture(self, coordinate: bool, card_image: bool):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.enum.shapes import MSO_SHAPE_TYPE

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            deck_id, folder, pptx_path = self._overlapping_slots_deck(projects, coordinate, card_image)
            main_image = self._png(root, "main.png") if coordinate else None
            prep_image = self._png(root, "prep.png") if card_image else None
            requested = []
            if coordinate:
                requested.append({"slot": "main.png", "path": str(main_image)})
            if card_image:
                requested.append({"slot": "prep.png", "path": str(prep_image)})
            exported = folder / "previews" / "slide-0001.png"
            exported.parent.mkdir()
            exported.write_bytes(b"updated slide image")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3], patch.object(server, "_powerpoint_export", return_value=[exported]):
                report = self._report(server.deck_fill_images(deck_id, requested))
                after = Presentation(str(pptx_path))
                remaining_slots = server.deck_slots(deck_id)["slots"]

            slide = after.slides[0]
            pictures = [shape for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
            rounded = [shape for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
            return report, pictures, rounded, [shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text.strip()], remaining_slots

    def test_deck_fill_coordinate_slot_overlapping_card_keeps_card_and_clears_slot(self):
        report, pictures, rounded, texts, remaining_slots = self._fill_overlap_fixture(True, False)
        self.assertEqual(report["status"], "partial_success")
        self.assertTrue(any("PPTX-only" in item["warning"] for item in report["warnings"]))
        self.assertEqual(remaining_slots, [])
        self.assertEqual(len(pictures), 1)
        self.assertEqual(tuple(round(getattr(pictures[0], edge) / 360000, 2) for edge in ("left", "top", "width", "height")), (20.0, 10.0, 12.0, 6.0))
        self.assertEqual(len(rounded), 1)
        self.assertIn("確認", texts)
        self.assertNotIn("画像スロット：main.png", texts)

    def test_deck_fill_card_image_slot_alone_clears_slot_and_preserves_geometry(self):
        report, pictures, rounded, _texts, remaining_slots = self._fill_overlap_fixture(False, True)
        self.assertEqual(report["status"], "partial_success")
        self.assertEqual(remaining_slots, [])
        self.assertEqual(len(pictures), 1)
        self.assertEqual(tuple(round(getattr(pictures[0], edge) / 360000, 2) for edge in ("left", "top", "width", "height")), (2.15, 8.46, 8.77, 4.72))
        self.assertEqual(rounded, [])

    def test_deck_fill_coordinate_and_card_slots_together_preserves_card_and_clears_both(self):
        report, pictures, rounded, texts, remaining_slots = self._fill_overlap_fixture(True, True)
        self.assertEqual(report["status"], "partial_success")
        self.assertEqual(remaining_slots, [])
        self.assertEqual(len(pictures), 2)
        geometry = [tuple(round(getattr(shape, edge) / 360000, 2) for edge in ("left", "top", "width", "height")) for shape in pictures]
        self.assertEqual(geometry, [(20.0, 10.0, 12.0, 6.0), (2.15, 8.46, 8.77, 4.72)])
        self.assertEqual(len(rounded), 1)
        self.assertIn("確認", texts)
        self.assertNotIn("画像スロット：main.png", texts)
        self.assertNotIn("prep.png", texts)

    def test_coordinate_slot_detection_handles_minimum_clamped_label_geometry(self):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Cm, Pt

        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        background = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(10), Cm(2), Cm(.1), Cm(.1))
        background.fill.background()
        background.line.width = Pt(2.25)
        label = slide.shapes.add_textbox(Cm(10.15), Cm(2.12), Cm(.1), Cm(.1))
        label.text = "画像スロット：tiny.png"

        slot = server._slot_shapes(presentation)["tiny.png"][0]
        self.assertEqual(slot["background_shape"].shape_id, background.shape_id)

    def _patch_deck_roots(self, root: Path):
        return (
            patch.object(server, "PROJECTS_ROOT", root / "projects"),
            patch.object(server, "DECKS_ROOT", root / "projects"),
            patch.object(server, "LEGACY_DECKS_ROOT", root / "decks"),
            patch.object(server, "ROOT", root),
        )

    def _png(self, directory: Path, name: str, size=(200, 100)) -> Path:
        from PIL import Image
        path = directory / name
        Image.new("RGB", size, (30, 120, 210)).save(path)
        return path

    def test_deck_upload_image_saves_and_freeform_renderer_embeds_png(self):
        from PIL import Image
        from pptx import Presentation

        scripts_dir = Path(__file__).parents[1] / "scripts"
        if str(scripts_dir) not in sys.path:
            sys.path.insert(0, str(scripts_dir))
        import freeform_pptx

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            deck_dir, qmd, _pptx = self._deck(root)
            image_buffer = io.BytesIO()
            Image.new("RGB", (2, 2), (12, 34, 56)).save(image_buffer, format="PNG")
            image_bytes = image_buffer.getvalue()
            payload = base64.b64encode(image_bytes).decode("ascii")
            with patch.object(server, "DECKS_ROOT", root):
                result = server.deck_upload_image("a" * 32, "hero.png", payload)
            self.assertEqual(set(result), {"src"})
            self.assertEqual(result["src"], "hero.png")
            self.assertEqual((deck_dir / "images" / "hero.png").read_bytes(), image_bytes)

            template = server.TEMPLATE_ROOT / "waves_blue" / "template.pptx"
            qmd.write_text(
                "---\ntitle: Uploaded image\nmd-slide-tool-format: freeform-v1\n"
                "template-id: waves_blue\n"
                f"reference-doc: {json.dumps(str(template).replace(chr(92), '/'))}\n"
                "---\n\n## Slide\n\n```slide-elements\n"
                "- id: uploaded-hero\n  type: image\n  x: 1\n  y: 1\n"
                f"  w: 4\n  h: 3\n  src: {result['src']}\n```\n",
                encoding="utf-8",
            )
            output = deck_dir / "deck.pptx"
            self.assertEqual(freeform_pptx.generate(output, qmd), [])
            pictures = [shape for shape in Presentation(str(output)).slides[0].shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
            self.assertEqual(len(pictures), 1)
            self.assertEqual(pictures[0].name, "mdst-freeform-uploaded-hero")
            self.assertEqual(pictures[0].image.blob, image_bytes)

    def test_deck_upload_image_rejects_invalid_names_and_data(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            self._deck(root)
            with patch.object(server, "DECKS_ROOT", root):
                for name, payload in (("../outside.png", ""), ("image.svg", ""), ("hero.png", "not base64!"),
                                      ("hero.png", base64.b64encode(b"not png").decode("ascii"))):
                    with self.subTest(name=name, payload=payload[:12]), self.assertRaises(server.DeckError):
                        server.deck_upload_image("a" * 32, name, payload)
            self.assertFalse((root / "outside.png").exists())

    def test_render_and_update_accept_image_payloads_and_report_missing_images(self):
        from PIL import Image
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            buffer = io.BytesIO()
            Image.new("RGB", (5, 3), "red").save(buffer, format="JPEG")
            payload = base64.b64encode(buffer.getvalue()).decode("ascii")
            template = Path(__file__).parents[1] / "mcp" / "templates" / "waves_blue"

            def render_summary(deck_id):
                folder, _metadata, qmd = server._read_deck(deck_id)
                return [server.TextContent(type="text", text=json.dumps({
                    "deck_id": deck_id, "qmd_path": str(qmd), "pptx_path": str(qmd.with_suffix(".pptx")),
                    "missing_images": server._missing_images(qmd),
                }))]

            body = ('## Slide\n```slide-elements\n- id: hero\n  type: image\n  src: images/hero.jpg\n'
                    '  x: 1\n  y: 1\n  w: 4\n  h: 2\n```\n')
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_template_dir", return_value=template), \
                 patch.object(server, "_run_render", side_effect=render_summary):
                result = server.deck_render("waves_blue", "Payload", "Title", "", body, "freeform", [
                    {"filename": "hero.jpg", "content_base64": payload},
                ])
                summary = self._report(result)
                deck_dir = Path(summary["qmd_path"]).parent
                self.assertEqual(summary["missing_images"], [])
                self.assertEqual((deck_dir / "images" / "hero.jpg").read_bytes(), buffer.getvalue())
                uploaded = server.deck_upload_image(summary["deck_id"], "uploaded.jpeg", payload)
                self.assertEqual(uploaded, {"src": "uploaded.jpeg"})
                self.assertEqual((deck_dir / "images" / "uploaded.jpeg").read_bytes(), buffer.getvalue())

                updated = server.deck_update(summary["deck_id"], body, images=[
                    {"filename": "later.jpeg", "content_base64": payload},
                ])
                self.assertTrue((deck_dir / "images" / "later.jpeg").is_file())

            qmd = deck_dir / "deck.qmd"
            qmd.write_text(body.replace("images/hero.jpg", "../outside.svg"), encoding="utf-8")
            missing = server._missing_images(qmd)
            self.assertEqual(missing, [{"slide": 1, "element_id": "hero", "src": "../outside.svg", "reason": "unsafe_path"}])

    def test_invalid_update_payload_leaves_qmd_and_images_unchanged(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            folder, qmd, _pptx = self._deck(root, slots=False)
            original = qmd.read_bytes()
            payload = base64.b64encode(self._png(root, "valid.png").read_bytes()).decode("ascii")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3], self.assertRaises(server.DeckError):
                server.deck_update("a" * 32, "## Changed", images=[
                    {"filename": "valid.png", "content_base64": payload},
                    {"filename": "broken.jpg", "content_base64": "not-base64"},
                ])
            self.assertEqual(qmd.read_bytes(), original)
            self.assertFalse((folder / "images").exists())

    def test_missing_image_report_ignores_unsupported_markdown_and_text_variant_card_directives(self):
        with tempfile.TemporaryDirectory() as directory:
            qmd = Path(directory) / "deck.qmd"
            qmd.write_text(
                "## Slide\n\n![legacy](missing.png)\n\n"
                "::: {.flowh variant=\"text\"}\n- A | Body | img:missing.jpg Caption\n:::\n",
                encoding="utf-8",
            )
            self.assertEqual(server._missing_images(qmd), [])

    def test_missing_image_report_uses_qmd_pptx_slide_level(self):
        with tempfile.TemporaryDirectory() as directory:
            qmd = Path(directory) / "deck.qmd"
            qmd.write_text(
                "---\nformat:\n  pptx:\n    slide-level: 3\n---\n\n"
                "### First\n\n### Second\n```slide-elements\n"
                "- id: second-image\n  type: image\n  src: absent.jpg\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n",
                encoding="utf-8",
            )
            self.assertEqual(server._missing_images(qmd), [{
                "slide": 2, "element_id": "second-image", "src": "absent.jpg", "reason": "not_found",
            }])

    def test_missing_image_report_matches_separated_design_by_qmd_slide_id(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            qmd = deck_dir / "deck.qmd"
            qmd.write_text(
                '---\nmd-slide-tool-format: separated-v1\n---\n\n'
                '## First {slide-id="first"}\n\n```slide-elements\n'
                '- id: first-image\n  type: image\n  src: missing-first.jpg\n```\n\n'
                '::: {#first-block}\ncontent\n:::\n\n'
                '## Second {slide-id="second"}\n\n::: {#second-block}\ncontent\n:::\n',
                encoding="utf-8",
            )
            (deck_dir / "deck.design.yaml").write_text(
                "slides:\n"
                "  - slide_id: second\n"
                "    elements:\n"
                "      - id: second-image\n"
                "        type: image\n"
                "        src: images/missing-second.png\n"
                "        x: 1\n        y: 1\n        w: 2\n        h: 1\n"
                "  - slide_id: first\n"
                "    elements:\n"
                "      - id: first-image\n"
                "        type: image\n"
                "        src: missing-first.jpg\n"
                "        x: 1\n        y: 1\n        w: 2\n        h: 1\n",
                encoding="utf-8",
            )
            self.assertEqual(server._missing_images(qmd), [
                {"slide": 1, "element_id": "first-image", "src": "missing-first.jpg", "reason": "not_found"},
                {"slide": 2, "element_id": "second-image", "src": "images/missing-second.png", "reason": "not_found"},
            ])

    def test_separated_update_reuses_saved_design_for_missing_image_report(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, qmd, _pptx = self._deck(projects, slots=False)
            body = '## First {slide-id="first"}\n\n::: {#content}\nText\n:::\n'
            server._write_qmd(qmd, "Title", "", body, "separated", "company_blue")
            design = (
                "slides:\n"
                "  - slide_id: first\n"
                "    blocks: {}\n"
                "    elements:\n"
                "      - id: design-image\n"
                "        type: image\n"
                "        src: images/missing.png\n"
                "        x: 1\n        y: 1\n        w: 2\n        h: 1\n"
            )
            (folder / "deck.design.yaml").write_text(design, encoding="utf-8")
            preview_dir = folder / "previews"
            preview_dir.mkdir()
            preview = preview_dir / "slide-0001.png"
            preview.write_bytes(b"preview")
            roots = self._patch_deck_roots(root)

            def render_saved_deck(deck_id):
                return server._render_deck(deck_id)

            with roots[0], roots[1], roots[2], \
                 patch.object(server, "_run_render", side_effect=render_saved_deck), \
                 patch.object(server, "_powerpoint_export", return_value=[preview]):
                result = server.deck_update("a" * 32, body)
            summary = self._report(result)
            self.assertEqual(summary["missing_images"], [{
                "slide": 1, "element_id": "design-image", "src": "images/missing.png", "reason": "not_found",
            }])

    def test_missing_image_report_accepts_bare_and_images_prefixed_sources(self):
        with tempfile.TemporaryDirectory() as directory:
            deck_dir = Path(directory)
            qmd = deck_dir / "deck.qmd"
            image_dir = deck_dir / "images"
            image_dir.mkdir()
            self._png(image_dir, "present.png")
            qmd.write_text(
                "## Slide\n```slide-elements\n"
                "- {id: bare, type: image, src: present.png}\n"
                "- {id: prefixed, type: image, src: images/present.png}\n"
                "- {id: missing, type: image, src: images/absent.png}\n"
                "```\n",
                encoding="utf-8",
            )
            self.assertEqual(server._missing_images(qmd), [{
                "slide": 1, "element_id": "missing", "src": "images/absent.png", "reason": "not_found",
            }])

    def _report(self, result):
        return json.loads(result[0].text)

    def test_deck_preview_returns_incomplete_diagnostics_for_invalid_separated_design(self):
        cases = {
            "invalid_yaml": "slides: [\n  - slide_id: first\n    elements: [\n",
            "slide_id_mismatch": "slides:\n  - slide_id: other\n    blocks: {}\n    elements: []\n",
        }
        for case, design in cases.items():
            with self.subTest(case=case), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                projects = root / "projects"
                projects.mkdir()
                folder, qmd, pptx = self._deck(projects, slots=False)
                server._write_qmd(
                    qmd, "Title", "", '## First {slide-id="first"}\n\n::: {#content}\nText\n:::\n',
                    "separated", "company_blue",
                )
                (folder / "deck.design.yaml").write_text(design, encoding="utf-8")
                preview_dir = folder / "previews"
                preview_dir.mkdir()
                preview = preview_dir / "slide-0001.png"
                preview.write_bytes(b"current pptx preview")
                roots = self._patch_deck_roots(root)
                with roots[0], roots[1], roots[2], roots[3], \
                     patch.object(server, "_powerpoint_export", return_value=[preview]):
                    result = server.deck_preview("a" * 32)
                summary = self._report(result)
                self.assertEqual(summary["status"], "incomplete")
                self.assertEqual(summary["design_check"]["state"], "not_checked")
                self.assertEqual(summary["design_check"]["issues"][0]["code"], "design_diagnostics_unavailable")
                self.assertTrue(summary["design_check"]["issues"][0]["message"])
                self.assertEqual(summary["images"], ["slide-0001.png"])
                self.assertTrue(summary["warnings"])
                self.assertIsNotNone(summary["design_warning"])
                self.assertEqual(len(result), 2)

    def test_worktree_common_git_directory_resolves_main_checkout(self):
        root = Path(tempfile.gettempdir()) / "main checkout"
        result = types.SimpleNamespace(returncode=0, stdout=str(root / ".git") + "\n", stderr="")
        with patch.object(server, "ROOT", root / ".worktrees" / "mcp"), patch.object(server, "_run_capture", return_value=result):
            self.assertEqual(server._main_repository_root(), root)

    def test_project_folder_name_sanitizes_windows_characters_and_keeps_japanese(self):
        with tempfile.TemporaryDirectory() as directory:
            with patch.object(server, "DECKS_ROOT", Path(directory)):
                self.assertEqual(server._new_deck_dir(" 報告/資料:*?. ", "b" * 32).name, f"mcp- 報告資料--{'b' * 32}")
                self.assertEqual(server._new_deck_dir(" \t/:?* ", "c" * 32).name, f"mcp-deck--{'c' * 32}")

    def test_projects_mount_and_qmd_container_path_are_fixed(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            # Keep the path construction explicit so a Japanese / space path is exercised.
            qmd = projects / "mcp-日本語 deck--" / "deck.qmd"
            qmd.parent.mkdir()
            qmd.write_text("", encoding="utf-8")
            with patch.object(server, "ROOT", root), patch.object(server, "PROJECTS_ROOT", projects), patch.object(server, "_DECKS_OVERRIDE", None):
                self.assertEqual(server._container_mount_args(), [
                    "--mount", f"type=bind,source={root.resolve()},target=/work",
                    "--mount", f"type=bind,source={projects.resolve()},target=/work/projects",
                ])
                self.assertEqual(server._container_qmd_path(qmd), "/work/projects/mcp-日本語 deck--/deck.qmd")

    def test_external_decks_override_gets_mount_and_path_mapping(self):
        with tempfile.TemporaryDirectory() as directory:
            temp_root = Path(directory)
            root = temp_root / "repo"
            root.mkdir()
            projects = root / "projects"
            override = temp_root / "external-decks"
            override.mkdir()
            qmd = override / "mcp-Deck--" / "deck.qmd"
            qmd.parent.mkdir()
            with patch.object(server, "PROJECTS_ROOT", projects), patch.object(server, "DECKS_ROOT", override), patch.object(server, "_DECKS_OVERRIDE", str(override)):
                self.assertEqual(server._container_mount_args()[-1], f"type=bind,source={override.resolve()},target=/mcp-decks")
                self.assertEqual(server._container_qmd_path(qmd), "/mcp-decks/mcp-Deck--/deck.qmd")

    def test_external_override_mount_is_added_to_the_docker_run(self):
        with tempfile.TemporaryDirectory() as directory:
            temp_root = Path(directory)
            root = temp_root / "repo"
            root.mkdir()
            projects = root / "projects"
            projects.mkdir()
            override = temp_root / "external-decks"
            override.mkdir()
            with patch.object(server, "ROOT", root), patch.object(server, "PROJECTS_ROOT", projects), \
                 patch.object(server, "DECKS_ROOT", override), patch.object(server, "_DECKS_OVERRIDE", str(override)):
                args = server._container_mount_args()
            self.assertIn(f"type=bind,source={root.resolve()},target=/work", args)
            self.assertIn(f"type=bind,source={projects.resolve()},target=/work/projects", args)
            self.assertIn(f"type=bind,source={override.resolve()},target=/mcp-decks", args)

    def test_project_symlink_deck_is_ignored_for_lookup_and_listing(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            outside = root / "outside"
            outside.mkdir()
            external_folder, _qmd, _pptx = self._deck(outside, "d" * 32, slots=False)
            link = projects / f"mcp-Escaped--{'d' * 32}"
            try:
                link.symlink_to(external_folder, target_is_directory=True)
            except (OSError, NotImplementedError) as exc:
                self.skipTest(f"directory symlinks are unavailable on this platform: {exc}")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                with self.assertRaisesRegex(server.DeckError, "Deck not found"):
                    server._deck_dir("d" * 32)
                self.assertEqual(server.decks_list()["decks"], [])

    def test_metadata_deck_lookup_supports_projects_and_legacy_and_rejects_duplicates(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            legacy = root / "decks"
            projects.mkdir()
            legacy.mkdir()
            new_folder, _qmd, _pptx = self._deck(projects, "a" * 32, slots=False)
            old_folder = legacy / ("b" * 32)
            old_folder.mkdir()
            (old_folder / "deck.json").write_text(json.dumps({"deck_id": "b" * 32, "name": "Old"}), encoding="utf-8")
            (old_folder / "deck.qmd").write_text("old", encoding="utf-8")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                self.assertEqual(server._deck_dir("a" * 32), new_folder.resolve())
                self.assertEqual(server._deck_dir("b" * 32), old_folder.resolve())
                duplicate = legacy / f"mcp-Duplicate--{'a' * 32}"
                duplicate.mkdir()
                (duplicate / "deck.json").write_text(json.dumps({"deck_id": "a" * 32}), encoding="utf-8")
                with self.assertRaisesRegex(server.DeckError, "Ambiguous deck_id"):
                    server._deck_dir("a" * 32)

    def test_decks_list_uses_metadata_deck_ids_and_includes_legacy(self):
        from pptx import Presentation

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            new_folder, _qmd, _pptx = self._deck(projects, "a" * 32, slots=False)
            old_folder = root / "decks" / ("b" * 32)
            old_folder.mkdir(parents=True)
            (old_folder / "deck.json").write_text(json.dumps({"deck_id": "b" * 32, "name": "Old", "title": "Old", "updated_at": "then"}), encoding="utf-8")
            (old_folder / "deck.qmd").write_text("old", encoding="utf-8")
            Presentation().save(old_folder / "deck.pptx")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                listed = server.decks_list()["decks"]
            self.assertEqual({item["deck_id"] for item in listed}, {"a" * 32, "b" * 32})
            self.assertEqual({item["name"] for item in listed}, {"Example", "Old"})

    def test_docker_engine_wait_retries_then_succeeds(self):
        self.assertEqual(server.DOCKER_ENGINE_TIMEOUT_SECONDS, 300)
        results = [types.SimpleNamespace(returncode=1, stderr="starting", stdout=""), types.SimpleNamespace(returncode=0, stderr="", stdout="ok")]
        with patch.object(server, "_run_capture", side_effect=results) as run, patch.object(server.time, "sleep") as sleep:
            server._wait_for_docker_engine("docker")
        self.assertEqual(run.call_count, 2)
        self.assertEqual(run.call_args_list[0].args[0], ["docker", "info"])
        sleep.assert_called_once()

    def test_docker_engine_wait_fails_with_container_start_stage_after_deadline(self):
        now = [0.0]

        def advance(seconds):
            now[0] += seconds

        failure = types.SimpleNamespace(returncode=1, stderr="engine unavailable", stdout="")
        with patch.object(server, "DOCKER_ENGINE_TIMEOUT_SECONDS", 10), patch.object(server, "DOCKER_ENGINE_RETRY_SECONDS", 5), \
             patch.object(server.time, "monotonic", side_effect=lambda: now[0]), patch.object(server.time, "sleep", side_effect=advance), \
             patch.object(server, "_run_capture", return_value=failure) as run:
            with self.assertRaises(server.StageError) as caught:
                server._wait_for_docker_engine("docker")
        self.assertEqual(caught.exception.stage, "container_start")
        self.assertIn("Docker Engine is not running", str(caught.exception))
        self.assertIn("engine unavailable", str(caught.exception))
        self.assertEqual(run.call_count, 2)

    def test_ensure_container_builds_image_and_uses_plain_docker_run(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "Dockerfile").write_text("FROM scratch\n", encoding="utf-8")
            result = types.SimpleNamespace(returncode=0, stdout="built\n", stderr="")
            with patch.object(server, "ROOT", root), patch.object(server.shutil, "which", return_value=sys.executable), \
                 patch.object(server, "_wait_for_docker_engine") as wait, patch.object(server, "_container_mount_args", return_value=["--mount", "type=bind,source=/repo,target=/work"]), \
                 patch.object(server, "_run_capture", return_value=result) as run:
                self.assertEqual(server._ensure_container(), [sys.executable, "run", "--rm", "--mount", "type=bind,source=/repo,target=/work", "--workdir", "/work", "md-slide-tool:local"])
            wait.assert_called_once_with(sys.executable)
            args = run.call_args.args[0]
            self.assertEqual(args[1:4], ["build", "--tag", "md-slide-tool:local"])
            self.assertIn(str(root / "Dockerfile"), args)

    def test_deck_slots_lists_coordinate_and_card_placeholders(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, _pptx = self._deck(projects, slots=True)
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                result = server.deck_slots("a" * 32)
            self.assertEqual(result["deck_id"], "a" * 32)
            self.assertEqual(result["slots"], [
                {"name": "hero", "description": "メイン画像", "slide_number": 1},
                {"name": "portrait.png", "description": "人物写真", "slide_number": 1},
            ])

    def test_deck_fill_images_replaces_both_slot_types_preserves_geometry_and_records_metadata(self):
        from PIL import Image
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, pptx_path = self._deck(projects, slots=True)
            _qmd.write_text(
                '## Slide\n::: {.slot name="hero" src="" x="1" y="1" w="2" h="1"}\n:::\n'
                '::: {.flowh variant="cards"}\n- A | body | img:portrait.png Portrait\n:::\n',
                encoding="utf-8",
            )
            hero = root / "hero.jpg"
            Image.new("RGB", (300, 100), "orange").save(hero, format="JPEG")
            portrait = self._png(root, "portrait.png", (100, 300))
            exported = folder / "previews" / "slide-0001.png"
            exported.parent.mkdir()
            exported.write_bytes(b"updated slide image")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3], patch.object(server, "_powerpoint_export", return_value=[exported]) as export:
                result = server.deck_fill_images("a" * 32, [
                    {"slot": "hero", "path": str(hero)}, {"slot": "portrait.png", "path": str(portrait)},
                ])
                after = Presentation(str(pptx_path))
                slots_after = server.deck_slots("a" * 32)["slots"]
            report = self._report(result)
            self.assertEqual(report["status"], "success")
            self.assertFalse(report["not_found"])
            self.assertEqual(len(report["filled"]), 2)
            self.assertEqual(report["images"], ["slide-0001.png"])
            self.assertTrue(any(getattr(item, "mimeType", None) == "image/png" for item in result[1:]))
            export.assert_called_once_with(folder, pptx_path)
            self.assertEqual(slots_after, [])
            pictures = [shape for shape in after.slides[0].shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
            self.assertEqual(len(pictures), 2)
            self.assertEqual([(round(shape.width / 914400, 2), round(shape.height / 914400, 2)) for shape in pictures], [(2, 1), (1.5, 1)])
            self.assertEqual([(round(shape.left / 914400, 2), round(shape.top / 914400, 2)) for shape in pictures], [(1, 1), (4, 1)])
            self.assertTrue(all(shape.crop_left > 0 and shape.crop_right > 0 or shape.crop_top > 0 and shape.crop_bottom > 0 for shape in pictures))
            metadata = json.loads((folder / "deck.json").read_text(encoding="utf-8"))
            self.assertEqual(set(metadata["image_fills"]), {"hero", "portrait.png"})
            self.assertEqual(metadata["pptx_sha256"], hashlib.sha256(pptx_path.read_bytes()).hexdigest())
            persisted_src_match = re.search(r'src="(images/[^"]+)"', _qmd.read_text(encoding="utf-8"))
            self.assertIsNotNone(persisted_src_match)
            persisted_src = persisted_src_match.group(1)
            self.assertTrue(persisted_src.endswith(".jpg"))
            self.assertEqual(Path(metadata["image_fills"]["hero"]["path"]), (folder / persisted_src).resolve())
            self.assertTrue(metadata["image_fills"]["hero"]["filled_at"])
            self.assertTrue((folder / persisted_src).is_file())
            updated_body = f'## Slide\n::: {{.slot name="hero" src="{persisted_src}" x="1" y="1" w="2" h="1"}}\n:::\n'
            with roots[0], roots[1], roots[2], roots[3], patch.object(server, "_run_render", return_value=[
                server.TextContent(type="text", text=json.dumps({"deck_id": "a" * 32}))
            ]):
                server.deck_update("a" * 32, updated_body)
            self.assertIn(f'src="{persisted_src}"', _qmd.read_text(encoding="utf-8"))
            self.assertTrue((folder / persisted_src).is_file())

    def test_deck_fill_images_rejects_unimported_manual_pptx_before_writes(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, qmd, pptx_path = self._deck(projects, slots=True)
            original_qmd = qmd.read_bytes()
            original_pptx = pptx_path.read_bytes()
            metadata_path = folder / "deck.json"
            metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
            metadata["pptx_sha256"] = hashlib.sha256(b"previous PPTX").hexdigest()
            metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
            metadata_before = metadata_path.read_bytes()
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                report = self._report(server.deck_fill_images("a" * 32, []))
            self.assertEqual(report["status"], "error")
            self.assertTrue(any("deck_import_freeform_edits" in str(error) for error in report["errors"]))
            self.assertEqual(qmd.read_bytes(), original_qmd)
            self.assertEqual(pptx_path.read_bytes(), original_pptx)
            self.assertEqual(metadata_path.read_bytes(), metadata_before)

    def test_deck_fill_images_backs_up_legacy_deck_without_saved_hash(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, pptx_path = self._deck(projects, slots=False)
            metadata_path = folder / "deck.json"
            metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
            metadata.pop("pptx_sha256", None)
            metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
            pptx_bytes = pptx_path.read_bytes()
            backup = folder / "preserved" / f"pre-update-{hashlib.sha256(pptx_bytes).hexdigest()[:8]}.pptx"
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                report = self._report(server.deck_fill_images("a" * 32, []))
            self.assertTrue(backup.is_file())
            self.assertEqual(backup.read_bytes(), pptx_bytes)
            self.assertTrue(any("pre-update-" in str(item) for item in report["warnings"]))

    def test_deck_fill_images_returns_the_exported_preview_not_a_same_named_material(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, _pptx = self._deck(projects, slots=True)
            # A legal registered source can have the same basename as a preview.
            material_dir = folder / "images"
            material_dir.mkdir(exist_ok=True)
            material = material_dir / "slide-0001.png"
            material.write_bytes(b"registered image material")
            preview_dir = folder / "previews"
            preview_dir.mkdir()
            exported = preview_dir / "slide-0001.png"
            preview_bytes = b"new generated preview bytes"
            exported.write_bytes(preview_bytes)
            source = self._png(root, "replacement.png")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3], \
                 patch.object(server, "_powerpoint_export", return_value=[exported]):
                result = server.deck_fill_images("a" * 32, [{"slot": "hero", "path": str(source)}])
            report = self._report(result)
            image_blocks = [item for item in result[1:] if getattr(item, "mimeType", None) == "image/png"]
            self.assertEqual(report["images"], ["slide-0001.png"])
            self.assertEqual(len(image_blocks), 1)
            self.assertEqual(base64.b64decode(image_blocks[0].data), preview_bytes)
            self.assertEqual(material.read_bytes(), b"registered image material")

    def test_render_deck_returns_only_current_previews_in_export_order(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, qmd, pptx = self._deck(projects, slots=False)
            preview_dir = folder / "previews"
            preview_dir.mkdir()
            (folder / "deck.preserved.yaml").write_text(
                "schema_version: 1\nentries:\n  - {slide_id: slide-a, element_id: item, kind: element, reasons: [effect]}\nmappings: []\n",
                encoding="utf-8",
            )
            images = [preview_dir / "slide-0001.png", preview_dir / "slide-0002.png"]
            contents = [b"first preview", b"second preview"]
            for image, content in zip(images, contents):
                image.write_bytes(content)
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3], \
                 patch.object(server, "_powerpoint_export", return_value=images):
                result = server._render_deck("a" * 32)
            summary = self._report(result)
            blocks = [item for item in result[1:] if getattr(item, "mimeType", None) == "image/png"]
            self.assertEqual(summary["images"], ["slide-0001.png", "slide-0002.png"])
            self.assertEqual(summary["slide_count"], 2)
            self.assertEqual(summary["preserved_elements"][0]["element_id"], "item")
            self.assertEqual([base64.b64decode(item.data) for item in blocks], contents)

    def test_registered_image_materials_survive_render_preview_update_lifecycle(self):
        from PIL import Image

        def image_payload(format_name, filename):
            buffer = io.BytesIO()
            Image.new("RGB", (8, 5), (70, 120, 190)).save(buffer, format=format_name)
            return {"filename": filename, "content_base64": base64.b64encode(buffer.getvalue()).decode("ascii")}

        materials = [
            image_payload("PNG", "slide-0001.png"),
            image_payload("JPEG", "referenced.jpg"),
            image_payload("JPEG", "referenced.jpeg"),
            image_payload("PNG", "unused.png"),
            image_payload("JPEG", "unused.jpg"),
            image_payload("JPEG", "unused.jpeg"),
        ]
        design = (
            "slides:\n"
            "  - slide_id: slide-one\n"
            "    blocks: {}\n"
            "    elements:\n"
            "      - {id: png, type: image, src: slide-0001.png, x: 1, y: 1, w: 2, h: 1}\n"
            "      - {id: jpg, type: image, src: images/referenced.jpg, x: 4, y: 1, w: 2, h: 1}\n"
            "      - {id: jpeg, type: image, src: referenced.jpeg, x: 7, y: 1, w: 2, h: 1}\n"
        )
        freeform_body = (
            "## Slide\n```slide-elements\n"
            "- {id: png, type: image, src: slide-0001.png, x: 1, y: 1, w: 2, h: 1}\n"
            "- {id: jpg, type: image, src: images/referenced.jpg, x: 4, y: 1, w: 2, h: 1}\n"
            "- {id: jpeg, type: image, src: referenced.jpeg, x: 7, y: 1, w: 2, h: 1}\n````\n"
        ).replace("````", "```")
        separated_body = (
            '## Slide {slide-id="slide-one"}\n\n::: {#content}\nText\n:::\n'
        )

        for mode, body in (("freeform", freeform_body), ("separated", separated_body)):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                template = server.TEMPLATE_ROOT / "company_blue"
                preview_count = 0

                def render(deck_id):
                    deck_dir, _metadata, qmd = server._read_deck(deck_id)
                    pptx_path = qmd.with_suffix(".pptx")
                    if not pptx_path.exists():
                        presentation = Presentation()
                        presentation.slides.add_slide(presentation.slide_layouts[6])
                        presentation.save(pptx_path)
                    return server._render_deck(deck_id)

                def export(deck_dir, _pptx_path):
                    nonlocal preview_count
                    preview_count += 1
                    preview_dir = deck_dir / "previews"
                    preview_dir.mkdir(exist_ok=True)
                    for old in preview_dir.glob("slide-*.png"):
                        old.unlink()
                    preview = preview_dir / "slide-0001.png"
                    preview.write_bytes(f"preview-{preview_count}".encode())
                    return [preview]

                with patch.object(server, "DECKS_ROOT", root / "projects"), \
                     patch.object(server, "PROJECTS_ROOT", root / "projects"), \
                     patch.object(server, "LEGACY_DECKS_ROOT", root / "decks"), \
                     patch.object(server, "_template_dir", return_value=template), \
                     patch.object(server, "_run_render", side_effect=render), \
                     patch.object(server, "_powerpoint_export", side_effect=export):
                    created = server.deck_render(
                        "company_blue", f"material-{mode}", "Title", "", body, mode, materials,
                        design_yaml=design if mode == "separated" else None,
                    )
                    initial = self._report(created)
                    deck_id = initial["deck_id"]
                    folder = Path(initial["qmd_path"]).parent

                    def material_snapshot():
                        image_dir = folder / "images"
                        return {
                            path.name: hashlib.sha256(path.read_bytes()).hexdigest()
                            for path in image_dir.iterdir() if path.is_file()
                        }

                    expected = material_snapshot()
                    self.assertEqual(set(expected), {item["filename"] for item in materials})
                    self.assertEqual(initial["missing_images"], [])
                    self.assertEqual(material_snapshot(), expected)

                    for _ in range(2):
                        preview = server.deck_preview(deck_id)
                        self.assertEqual(self._report(preview)["images"], ["slide-0001.png"])
                        self.assertEqual(material_snapshot(), expected)

                    updated = server.deck_update(deck_id, body)
                    self.assertEqual(self._report(updated)["missing_images"], [])
                    self.assertEqual(material_snapshot(), expected)
                    after_update_preview = server.deck_preview(deck_id)
                    self.assertEqual(self._report(after_update_preview)["images"], ["slide-0001.png"])
                    self.assertEqual(material_snapshot(), expected)

    def test_capture_timeout_kills_grandchild_holding_output_pipes(self):
        with tempfile.TemporaryDirectory() as directory:
            marker = Path(directory) / "grandchild-survived.txt"
            grandchild = "import pathlib,sys,time; time.sleep(0.8); pathlib.Path(sys.argv[1]).write_text('survived')"
            parent = (
                "import subprocess,sys,time; "
                f"subprocess.Popen([sys.executable, '-c', {grandchild!r}, sys.argv[1]]); "
                "time.sleep(30)"
            )

            started = time.monotonic()
            with self.assertRaises(subprocess.TimeoutExpired):
                server._run_capture([sys.executable, "-c", parent, str(marker)], timeout=0.2)
            elapsed = time.monotonic() - started

            self.assertLess(elapsed, 1.5, "timeout waited for the grandchild to close inherited output pipes")
            time.sleep(0.9)
            self.assertFalse(marker.exists(), "grandchild survived process-tree termination")

    def test_missing_file_and_unknown_slot_do_not_modify_presentation(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, pptx_path = self._deck(projects, slots=True)
            before = hashlib.sha256(pptx_path.read_bytes()).hexdigest()
            roots = self._patch_deck_roots(root)
            missing = root / "absent.png"
            with roots[0], roots[1], roots[2], roots[3], patch.object(server, "_powerpoint_export") as export:
                report = self._report(server.deck_fill_images("a" * 32, [
                    {"slot": "hero", "path": str(missing)}, {"slot": "does-not-exist", "path": str(missing)},
                ]))
            self.assertEqual(report["status"], "error")
            self.assertEqual(report["missing_files"][0]["slot"], "hero")
            self.assertEqual(report["not_found"], ["does-not-exist"])
            self.assertEqual(hashlib.sha256(pptx_path.read_bytes()).hexdigest(), before)
            export.assert_not_called()
            self.assertFalse((folder / "deck.json").read_text(encoding="utf-8").find("image_fills") >= 0)

    def test_partial_fill_saves_valid_slot_and_reports_missing_peer(self):
        from pptx import Presentation
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, pptx_path = self._deck(projects, slots=True)
            hero = self._png(root, "hero.png")
            export_image = folder / "images" / "slide-0001.png"
            export_image.parent.mkdir()
            export_image.write_bytes(b"png")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3], patch.object(server, "_powerpoint_export", return_value=[export_image]):
                result = server.deck_fill_images("a" * 32, [
                    {"slot": "hero", "path": str(hero)},
                    {"slot": "portrait.png", "path": str(root / "missing-portrait.png")},
                    {"slot": "missing-slot", "path": str(hero)},
                ])
            report = self._report(result)
            self.assertEqual(report["status"], "partial_success")
            self.assertTrue(report["partial_success"])
            self.assertEqual([item["slot"] for item in report["filled"]], ["hero"])
            self.assertEqual(report["missing_files"][0]["slot"], "portrait.png")
            self.assertEqual(report["not_found"], ["missing-slot"])
            self.assertTrue(Presentation(str(pptx_path)).slides[0].shapes)

    def test_duplicate_slot_name_is_reported_as_ambiguous_without_edit(self):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Inches, Pt

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            projects = root / "projects"
            projects.mkdir()
            folder, _qmd, pptx_path = self._deck(projects, slots=False)
            presentation = Presentation(str(pptx_path))
            for _ in range(2):
                slide = presentation.slides[0]
                bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))
                bg.fill.background()
                label = slide.shapes.add_textbox(Inches(1.1), Inches(1.1), Inches(1.8), Inches(.8))
                label.text = "画像スロット：same\nDescription"
            presentation.save(pptx_path)
            metadata_path = folder / "deck.json"
            metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
            metadata["pptx_sha256"] = hashlib.sha256(pptx_path.read_bytes()).hexdigest()
            metadata_path.write_text(json.dumps(metadata), encoding="utf-8")
            before = hashlib.sha256(pptx_path.read_bytes()).hexdigest()
            hero = self._png(root, "hero.png")
            roots = self._patch_deck_roots(root)
            with roots[0], roots[1], roots[2], roots[3]:
                report = self._report(server.deck_fill_images("a" * 32, [{"slot": "same", "path": str(hero)}]))
            self.assertEqual(report["ambiguous_slots"], [{"slot": "same", "slide_numbers": [1, 1]}])
            self.assertEqual(hashlib.sha256(pptx_path.read_bytes()).hexdigest(), before)

    def test_template_and_tool_descriptions_explain_persistent_fills(self):
        info = server._template_info("company_blue")
        self.assertIn("deck_update", info["materials"]["image_fill_note"])
        self.assertTrue(any("deck_update" in item for item in info["notes"]))
        self.assertIn("matching QMD", server.deck_fill_images.__doc__)
        self.assertIn("missing_images", server.deck_update.__doc__)
        self.assertIn("warnings and design_warning separately", server.deck_update.__doc__)

    def test_image_fill_and_update_respect_shared_render_lock(self):
        class Locked:
            @staticmethod
            def acquire(timeout=None):
                return False

            @staticmethod
            def release():
                raise AssertionError("release must not be called when acquisition fails")

        with patch.object(server, "_render_lock", Locked):
            fill = self._report(server.deck_fill_images("a" * 32, []))
            update = self._report(server.deck_update("a" * 32, "new body"))
        self.assertEqual(fill["status"], "error")
        self.assertTrue(any("lock timed out" in message for message in fill["errors"]))
        self.assertTrue(update["timed_out"])


if __name__ == "__main__":
    unittest.main()
