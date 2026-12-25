from __future__ import annotations

import json
import importlib.util
import re
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

ROOT = Path(__file__).parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
SERVER_PATH = ROOT / "mcp" / "server.py"
SPEC = importlib.util.spec_from_file_location("slide_mcp_server_template_selection", SERVER_PATH)
server = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(server)

def add_second_master_reference(pptx_path: Path) -> None:
    """Build a synthetic two-master PPTX by adding a second master entry to its package."""
    presentation = Presentation(str(pptx_path))
    master_part = presentation.slide_masters[0].part
    relationship_id = presentation.part.relate_to(master_part, RT.SLIDE_MASTER)
    node = parse_xml(f'<p:sldMasterId id="2147483648" r:id="{relationship_id}" {nsdecls("p", "r")}/>')
    presentation.part._element.sldMasterIdLst.append(node)
    presentation.save(str(pptx_path))


def summary_response(deck_id: str) -> list:
    return [server.TextContent(type="text", text=json.dumps({
        "deck_id": deck_id,
        "status": "success",
        "design_check": {"state": "passed"},
        "warnings": [],
    }))]


class TemplateSelectionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def _composite_template(self) -> Path:
        source = ROOT / "mcp" / "templates" / "company_blue" / "template.pptx"
        target = self.root / "composite.pptx"
        shutil.copy2(source, target)
        add_second_master_reference(target)
        return target

    def test_mcp_tool_count_remains_twelve(self):
        source = SERVER_PATH.read_text(encoding="utf-8")
        self.assertEqual(len(re.findall(r"(?m)^@mcp\.tool\(\)", source)), 12)

    def test_second_master_layout_and_cover_layout_are_applied(self):
        template = self._composite_template()
        prs = Presentation(str(template))
        self.assertEqual(len(prs.slide_masters), 2)
        master = prs.slide_masters[1]
        title_layouts = [i for i, layout in enumerate(master.slide_layouts)
                         if any(getattr(shape, "is_placeholder", False)
                                and int(shape.placeholder_format.type) in (1, 3)
                                for shape in layout.shapes)]
        normal_index = title_layouts[0]
        cover_index = title_layouts[-1]
        normal = master.slide_layouts[normal_index]
        cover = master.slide_layouts[cover_index]
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.slides.add_slide(prs.slide_layouts[0])

        from scripts.freeform_pptx import apply_template_selection

        apply_template_selection(prs, {
            "master_index": 1,
            "layout_index": normal_index,
            "cover_layout_index": cover_index,
            "master_name": master.name,
            "layout_name": normal.name,
        })
        self.assertIs(prs.slides[0].slide_layout.part, cover.part)
        self.assertIs(prs.slides[1].slide_layout.part, normal.part)

    def test_freeform_generation_uses_selected_master_and_cover_layout(self):
        template = self._composite_template()
        source = Presentation(str(template))
        master = source.slide_masters[1]
        title_indices = [i for i, layout in enumerate(master.slide_layouts)
                         if any(getattr(shape, "is_placeholder", False)
                                and int(shape.placeholder_format.type) in (1, 3)
                                for shape in layout.shapes)]
        normal_index, cover_index = title_indices[-1], title_indices[0]
        deck = self.root / "deck"
        deck.mkdir()
        shutil.copy2(template, deck / "template.pptx")
        (deck / "deck.json").write_text(json.dumps({
            "template_id": "company_blue",
            "template_selection": {"master_index": 1, "layout_index": normal_index,
                                   "cover_layout_index": cover_index},
        }), encoding="utf-8")
        qmd = deck / "deck.qmd"
        qmd.write_text(
            "---\nmd-slide-tool-format: freeform-v1\ntemplate-id: company_blue\n"
            "reference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n"
            "## Cover\n\n```slide-elements\n- id: cover-shape\n  type: shape\n  shape: rectangle\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n\n"
            "## Body\n\n```slide-elements\n- id: body-shape\n  type: shape\n  shape: rectangle\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n",
            encoding="utf-8",
        )
        from scripts.freeform_pptx import generate

        generate(deck / "deck.pptx", qmd)
        result = Presentation(str(deck / "deck.pptx"))
        expected_master = result.slide_masters[1]
        self.assertIs(result.slides[0].slide_layout.part, expected_master.slide_layouts[cover_index].part)
        self.assertIs(result.slides[1].slide_layout.part, expected_master.slide_layouts[normal_index].part)

    def test_builtin_template_freeform_generation_remains_clean(self):
        from scripts.freeform_pptx import generate

        body = (
            "## One\n\n```slide-elements\n- id: item-1\n  type: shape\n"
            "  shape: rectangle\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n```\n"
        )
        for template_id in ("company_blue", "waves_blue", "garden_green"):
            with self.subTest(template_id=template_id):
                deck = self.root / template_id
                deck.mkdir()
                shutil.copy2(ROOT / "mcp" / "templates" / template_id / "template.pptx",
                             deck / "template.pptx")
                (deck / "deck.json").write_text(json.dumps({"template_id": template_id}), encoding="utf-8")
                qmd = deck / "deck.qmd"
                qmd.write_text(
                    "---\nmd-slide-tool-format: freeform-v1\n"
                    f"template-id: {template_id}\nreference-doc: template.pptx\n"
                    "format:\n  pptx:\n    slide-level: 2\n---\n\n" + body,
                    encoding="utf-8",
                )
                warnings = generate(deck / "deck.pptx", qmd)
                self.assertEqual(warnings, [])
                self.assertEqual(server._design_check(qmd, "freeform", 1)["state"], "passed")

    def test_legacy_and_separated_postprocess_apply_selected_layout(self):
        template = self._composite_template()
        source = Presentation(str(template))
        master = source.slide_masters[1]
        target_index = next(i for i, layout in enumerate(master.slide_layouts)
                            if any(getattr(shape, "is_placeholder", False)
                                   and int(shape.placeholder_format.type) in (1, 3)
                                   for shape in layout.shapes))
        for mode in ("legacy", "separated"):
            with self.subTest(mode=mode):
                deck = self.root / mode
                deck.mkdir()
                shutil.copy2(template, deck / "template.pptx")
                pptx = deck / "deck.pptx"
                presentation = Presentation(str(deck / "template.pptx"))
                slide = presentation.slides.add_slide(presentation.slide_layouts[0])
                for shape in slide.shapes:
                    if getattr(shape, "is_placeholder", False) and int(shape.placeholder_format.type) in (1, 3):
                        shape.text = "Slide"
                presentation.save(str(pptx))
                (deck / "deck.json").write_text(json.dumps({
                    "template_selection": {"master_index": 1, "layout_index": target_index},
                }), encoding="utf-8")
                qmd = deck / "deck.qmd"
                qmd.write_text("---\ntitle: Deck\nsubtitle: Sub\n---\n\n## Slide\n\nBody\n", encoding="utf-8")
                from scripts.m7_generate import generate

                generate(pptx, qmd, ROOT / "mcp" / "templates" / "company_blue" / "style.css")
                rendered = Presentation(str(pptx))
                expected = rendered.slide_masters[1].slide_layouts[target_index]
                self.assertIs(rendered.slides[0].slide_layout.part, expected.part)

    def test_out_of_range_name_mismatch_and_missing_title_are_rejected(self):
        template = self._composite_template()
        prs = Presentation(str(template))
        with self.assertRaisesRegex(ValueError, "master_index.*out of range"):
            server._validate_template_selection("company_blue", {"master_index": 9, "layout_index": 0})
        good_index = next(i for i, layout in enumerate(prs.slide_masters[1].slide_layouts)
                          if any(getattr(shape, "is_placeholder", False)
                                 and int(shape.placeholder_format.type) in (1, 3)
                                 for shape in layout.shapes))
        with self.assertRaisesRegex(ValueError, "layout_name does not match"):
            from scripts.freeform_pptx import _selected_layouts
            _selected_layouts(prs, {"master_index": 1, "layout_index": good_index, "layout_name": "wrong"})
        no_title = next(i for i, layout in enumerate(prs.slide_masters[1].slide_layouts)
                        if not any(getattr(shape, "is_placeholder", False)
                                   and int(shape.placeholder_format.type) in (1, 3)
                                   for shape in layout.shapes))
        with self.assertRaisesRegex(ValueError, "no title placeholder"):
            _selected_layouts(prs, {"master_index": 1, "layout_index": no_title})

    def test_deck_selection_persists_replaces_and_clears(self):
        deck_root = self.root / "decks"
        template_root = self.root / "templates"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", template_root / "company_blue")
        with patch.object(server, "DECKS_ROOT", deck_root), \
             patch.object(server, "TEMPLATE_ROOT", template_root), \
             patch.object(server, "_run_render", side_effect=summary_response):
            created = server.deck_render("company_blue", "Selection", "Title", "Subtitle", "## One\n",
                                         template_selection={"master_index": 0, "layout_index": 1})
            payload = json.loads(created[0].text)
            deck_id = payload["deck_id"]
            deck_dir = next(deck_root.iterdir())
            metadata_path = deck_dir / "deck.json"
            self.assertEqual(json.loads(metadata_path.read_text())["template_selection"],
                             {"master_index": 0, "layout_index": 1})
            server.deck_update(deck_id, "## Two\n")
            self.assertEqual(json.loads(metadata_path.read_text())["template_selection"],
                             {"master_index": 0, "layout_index": 1})
            server.deck_update(deck_id, "## Three\n", template_selection={"master_index": 0, "layout_index": 2})
            self.assertEqual(json.loads(metadata_path.read_text())["template_selection"],
                             {"master_index": 0, "layout_index": 2})
            server.deck_update(deck_id, "## Four\n", template_selection={"clear": True})
            self.assertNotIn("template_selection", json.loads(metadata_path.read_text()))

    def test_invalid_render_selection_returns_failed_status_and_reason(self):
        deck_root = self.root / "decks"
        template_root = self.root / "templates"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", template_root / "company_blue")
        with patch.object(server, "DECKS_ROOT", deck_root), patch.object(server, "TEMPLATE_ROOT", template_root):
            response = server.deck_render("company_blue", "Bad selection", "Title", "Subtitle", "## One\n",
                                          template_selection={"master_index": 4, "layout_index": 0})
        payload = json.loads(response[0].text)
        self.assertEqual(payload["status"], "failed")
        self.assertIn("master_index 4 is out of range", payload["error"])
        self.assertFalse(deck_root.exists())

    def test_unknown_template_info_reports_measured_facts_and_unknown_roles(self):
        template_root = self.root / "templates"
        unknown = template_root / "user_material"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", unknown)
        template_path = unknown / "template.pptx"
        rewritten = self.root / "user-template.pptx"
        with zipfile.ZipFile(template_path, "r") as source, zipfile.ZipFile(rewritten, "w") as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename.startswith("ppt/theme/") and item.filename.endswith(".xml"):
                    data = data.replace(b"4472C4", b"A1B2C3")
                target.writestr(item, data)
        shutil.move(rewritten, template_path)
        with patch.object(server, "TEMPLATE_ROOT", template_root):
            info = server._template_info("user_material")
        self.assertTrue(info["facts"]["masters"])
        self.assertIsNone(info["roles"]["semantic_styles"])
        self.assertIsNone(info["roles"]["standard_card_outline"])
        self.assertIn("reason", info["roles"])
        self.assertIsNone(info["standard_card_outline"])
        self.assertIsNone(info["semantic_styles"])
        self.assertIsNone(info["master"])
        self.assertIn("#A1B2C3", info["facts"]["theme_palette"].values())
        self.assertIsNone(info["layouts"])


if __name__ == "__main__":
    unittest.main()
