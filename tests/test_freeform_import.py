import re
import shutil
import sys
import tempfile
import types
import unittest
from copy import deepcopy
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt
from pptx.oxml import parse_xml

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import freeform_import
import freeform_pptx


class FreeformImportTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.template = ROOT / "mcp" / "templates" / "waves_blue" / "template.pptx"
        shutil.copy2(self.template, self.root / "template.pptx")
        self.qmd = self.root / "deck.qmd"
        self.pptx = self.root / "deck.pptx"

    def tearDown(self):
        self.temp.cleanup()

    def _write(self, elements: str, slide_heading: str = '## Slide {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}'):
        self.qmd.write_text(
            "---\ntitle: Test # keep comment\nmd-slide-tool-format: freeform-v1\n"
            "template-id: waves_blue\nreference-doc: template.pptx\ncustom: preserve\n---\n\n"
            + slide_heading
            + "\n\nOutside text stays.\n\n::: {.notes}\nSpeaker note stays.\n:::\n\n"
            + "```slide-elements\n"
            + elements
            + "\n```\n",
            encoding="utf-8",
        )

    def test_imports_geometry_text_color_and_uniform_font_size_only_in_element(self):
        self._write(
            "- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 2\n  w: 8\n  h: 2\n  color: '#0F2A4D'\n  font_size: 18"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        shape = next(item for item in slide.shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        shape.top += 720000
        shape.width += 360000
        shape.height += 180000
        run = shape.text_frame.paragraphs[0].runs[0]
        run.text = "Edited text"
        run.font.size = Pt(26)
        run.font.color.rgb = RGBColor(0x12, 0x34, 0x56)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        updated = self.qmd.read_bytes()
        self.assertEqual(result["updated_elements"], 1)
        self.assertEqual(result["warnings"], [])
        self.assertNotIn(b"\n...\n", updated)
        block = re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", updated.decode("utf-8"))
        self.assertEqual(freeform_import._records(block.group(1))[0]["text"], "Edited text")
        self.assertEqual(before.split(b"```slide-elements", 1)[0], updated.split(b"```slide-elements", 1)[0])
        self.assertIn(b"Outside text stays.", updated)
        self.assertIn(b"Speaker note stays.", updated)
        self.assertIn(b"custom: preserve", updated)
        self.assertIn(b"x: 2.0", updated)
        self.assertIn(b"y: 4.0", updated)
        self.assertIn(b"w: 9.0", updated)
        self.assertIn(b"h: 2.5", updated)
        self.assertIn(b"text: Edited text", updated)
        self.assertIn(b"color: '#123456'", updated)
        self.assertIn(b"font_size: 26.0", updated)

    def test_powerpoint_default_save_metadata_does_not_block_supported_edits(self):
        images = self.root / "images"
        images.mkdir()
        Image.new("RGB", (8, 8), (40, 90, 160)).save(images / "photo.png")
        self._write(
            "- id: card\n  type: shape\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n"
            "- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 4\n  w: 5\n  h: 1\n"
            "- id: photo\n  type: image\n  src: photo.png\n  x: 7\n  y: 1\n  w: 2\n  h: 2"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shapes = {item.name: item for item in prs.slides[0].shapes if item.name.startswith("mdst-freeform-")}
        card = shapes["mdst-freeform-card"]
        card.left += 360000
        card.text_frame.paragraphs[0]._p.append(parse_xml(
            f'<a:endParaRPr xmlns:a="{freeform_pptx.NS_A}"/>'
        ))
        label = shapes["mdst-freeform-label"]
        label.left += 360000
        label.text_frame.paragraphs[0].runs[0].text = "PowerPoint edited"
        rpr = label.text_frame.paragraphs[0].runs[0]._r.rPr
        rpr.set("lang", "en-US")
        end_rpr = deepcopy(rpr)
        end_rpr.tag = f"{{{freeform_pptx.NS_A}}}endParaRPr"
        end_rpr.attrib.pop("lang", None)
        label.text_frame.paragraphs[0]._p.append(end_rpr)
        photo = shapes["mdst-freeform-photo"]
        photo.left += 360000
        photo._element.xpath(".//a:picLocks")[0].attrib.pop("noChangeAspect", None)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["updated_elements"], 3, result["warnings"])
        self.assertEqual(result["warnings"], [])
        updated = self.qmd.read_bytes()
        self.assertNotIn(b"\n...\n", updated)
        block = re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", updated.decode("utf-8"))
        records = freeform_import._records(block.group(1))
        self.assertEqual({item["id"]: item for item in records}["label"]["text"], "PowerPoint edited")

    def test_warns_for_added_deleted_and_unrepresentable_changes_without_removing_qmd_elements(self):
        self._write(
            "- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 2\n  w: 8\n  h: 2\n  color: '#0F2A4D'\n  font_size: 18\n"
            "- id: deleted\n  type: shape\n  x: 1\n  y: 1\n  w: 2\n  h: 2\n  fill: '#FFFFFF'\n  line_color: '#000000'"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        label = next(item for item in slide.shapes if item.name == "mdst-freeform-label")
        first = label.text_frame.paragraphs[0].runs[0]
        first.font.size = Pt(20)
        second = label.text_frame.paragraphs[0].add_run()
        second.text = " mixed"
        second.font.size = Pt(24)
        shape = next(item for item in slide.shapes if item.name == "mdst-freeform-deleted")
        slide.shapes._spTree.remove(shape._element)
        added = slide.shapes.add_shape(1, 0, 0, 100000, 100000)
        added.name = "PowerPoint Shape 8"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        text = self.qmd.read_text(encoding="utf-8")
        self.assertIn("UNREPRESENTABLE", "\n".join(result["warnings"]))
        self.assertIn("mixed font sizes", "\n".join(result["warnings"]))
        self.assertIn("STRUCTURE", "\n".join(result["warnings"]))
        self.assertIn("id: deleted", text)
        self.assertIn("font_size: 18", text)

    def test_reports_reordered_slides_and_keeps_import_scoped_to_stable_ids(self):
        self._write("- id: one\n  type: text\n  text: One\n  x: 1\n  y: 1\n  w: 2\n  h: 1")
        with self.qmd.open("a", encoding="utf-8") as handle:
            handle.write('\n## Second {slide-id="slide-223e4567-e89b-42d3-a456-426614174000"}\n\n'
                         '```slide-elements\n- id: two\n  type: text\n  text: Two\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n')
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        prs.slides[1].name, prs.slides[0].name = prs.slides[0].name, prs.slides[1].name
        prs.slides[0].shapes.title.text = "Changed title"
        prs.save(str(self.pptx))
        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any("reordered" in warning for warning in result["warnings"]))
        self.assertNotIn("Changed title", self.qmd.read_text(encoding="utf-8"))
        self.assertTrue(any("title placeholder edit" in warning for warning in result["warnings"]))

    def test_duplicate_shape_ids_skip_all_shapes_without_choosing_a_representative(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        original = next(item for item in slide.shapes if item.name == "mdst-freeform-label")
        original.left += 360000
        duplicate = slide.shapes.add_textbox(original.left + 360000, original.top, original.width, original.height)
        duplicate.name = "mdst-freeform-label"
        duplicate.text_frame.text = "Different duplicate"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)
        self.assertTrue(any("duplicate shape ID 'label'" in warning for warning in result["warnings"]))

    def test_unsupported_run_formatting_and_fill_effects_skip_the_whole_element(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        run = shape.text_frame.paragraphs[0].runs[0]
        run.font.italic = True
        run.font.underline = True
        run._r.get_or_add_rPr().set("strike", "sngSm")
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        warnings = "\n".join(result["warnings"])
        self.assertIn("italic formatting", warnings)
        self.assertIn("underline formatting", warnings)
        self.assertIn("run decoration or effect", warnings)
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)

    def test_run_color_alpha_skips_geometry_and_text_import_for_the_element(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1\n  color: '#0F2A4D'")
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        run = shape.text_frame.paragraphs[0].runs[0]
        run.text = "Edited"
        solid_fill = run._r.rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
        color = next(iter(solid_fill))
        color.append(parse_xml('<a:alpha xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="50000"/>'))
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any("text color transparency" in warning for warning in result["warnings"]))
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)

    def test_run_signatures_keep_identity_when_formatting_is_swapped(self):
        def shape_with_strikes(strikes):
            runs = []
            for index, strike in enumerate(strikes):
                rpr = parse_xml('<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>')
                if strike:
                    rpr.set("strike", "sng")
                runs.append(types.SimpleNamespace(text=f"run-{index}", _r=types.SimpleNamespace(rPr=rpr)))
            paragraph = types.SimpleNamespace(runs=runs)
            return types.SimpleNamespace(text_frame=types.SimpleNamespace(paragraphs=[paragraph]))

        baseline = freeform_import._run_decoration_signatures(shape_with_strikes([True, False]))
        swapped = freeform_import._run_decoration_signatures(shape_with_strikes([False, True]))
        self.assertEqual(set(baseline), set(swapped))
        self.assertNotEqual(baseline, swapped)

        def shape_with_italic(values):
            runs = [types.SimpleNamespace(text=f"run-{index}", font=types.SimpleNamespace(italic=value))
                    for index, value in enumerate(values)]
            paragraph = types.SimpleNamespace(runs=runs)
            return types.SimpleNamespace(text_frame=types.SimpleNamespace(paragraphs=[paragraph]))

        baseline_italic = freeform_import._run_property_signatures(shape_with_italic([True, False]), "italic")
        swapped_italic = freeform_import._run_property_signatures(shape_with_italic([False, True]), "italic")
        self.assertEqual(set(baseline_italic), set(swapped_italic))
        self.assertNotEqual(baseline_italic, swapped_italic)

    def test_leading_and_trailing_whitespace_text_edit_imports(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.text_frame.paragraphs[0].runs[0].text = "  Edited  "
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["updated_elements"], 1)
        block = re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8"))
        records = freeform_import._records(block.group(1))
        self.assertEqual(records[0]["text"], "  Edited  ")

    def test_newline_text_edit_with_same_style_imports(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        original = shape.text_frame.paragraphs[0].runs[0]
        original.text = "First line"
        paragraph = shape.text_frame.add_paragraph()
        paragraph.alignment = shape.text_frame.paragraphs[0].alignment
        added = paragraph.add_run()
        added.text = "Second line"
        added.font.name = original.font.name
        added.font.size = original.font.size
        added.font.bold = original.font.bold
        added.font.color.rgb = original.font.color.rgb
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["updated_elements"], 1, result["warnings"])
        block = re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8"))
        records = freeform_import._records(block.group(1))
        self.assertEqual(records[0]["text"], "First line\nSecond line")

    def test_nondefault_line_break_style_skips_the_entire_element(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        paragraph = shape.text_frame.paragraphs[0]
        paragraph._p.append(parse_xml(
            '<a:br xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:rPr i="1"/></a:br>'
        ))
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any("unsupported paragraph or run style property" in warning for warning in result["warnings"]))
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)

    def test_changed_fill_transparency_skips_geometry_and_color_for_that_element(self):
        self._write("- id: card\n  type: shape\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n  fill: '#E2E8F0'\n  line_color: '#2563EB'")
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-card")
        shape.left += 360000
        color = next(iter(shape._element.spPr.solidFill))
        color.append(parse_xml('<a:alpha xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="50000"/>'))
        shape._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any("fill transparency" in warning for warning in result["warnings"]))
        self.assertTrue(any("shape effects" in warning for warning in result["warnings"]))
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)

    def test_character_spacing_change_skips_the_entire_element(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        run = shape.text_frame.paragraphs[0].runs[0]
        run.text = "Edited"
        run._r.get_or_add_rPr().set("spc", "150")
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any("unsupported paragraph or run style property" in warning for warning in result["warnings"]))
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)

    def test_duplicate_pptx_slide_names_skip_every_ambiguous_slide(self):
        self._write("- id: one\n  type: text\n  text: One\n  x: 1\n  y: 1\n  w: 2\n  h: 1")
        with self.qmd.open("a", encoding="utf-8") as handle:
            handle.write('\n## Second {slide-id="slide-223e4567-e89b-42d3-a456-426614174000"}\n\n'
                         '```slide-elements\n- id: two\n  type: text\n  text: Two\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n')
        freeform_pptx.generate(self.pptx, self.qmd)
        before = self.qmd.read_bytes()
        prs = Presentation(str(self.pptx))
        prs.slides[1].name = prs.slides[0].name
        for slide in prs.slides:
            shape = next(item for item in slide.shapes if item.name.startswith("mdst-freeform-"))
            shape.left += 360000
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(self.qmd.read_bytes(), before)
        self.assertTrue(any("duplicate PPTX slide-id/name" in warning for warning in result["warnings"]))


if __name__ == "__main__":
    unittest.main()
