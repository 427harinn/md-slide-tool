import re
import math
import shutil
import sys
import tempfile
import types
import unittest
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as lxml_etree

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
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

    def test_body_element_is_imported_when_it_is_the_only_reserved_name_shape(self):
        self._write(
            "- id: body\n  type: text\n  text: Original body element\n  x: 1\n  y: 2\n  w: 8\n  h: 2"
        )
        self.qmd.write_text(self.qmd.read_text(encoding="utf-8").replace("Outside text stays.\n\n", ""), encoding="utf-8")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        body = next(shape for shape in prs.slides[0].shapes if shape.name == "mdst-freeform-body")
        body.left += 360000
        body.text_frame.paragraphs[0].runs[0].text = "Edited body element"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        source = self.qmd.read_text(encoding="utf-8")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", source).group(1))

        self.assertEqual(result["updated_elements"], 1)
        self.assertEqual(result["deleted_elements"], [])
        self.assertEqual(records[0]["id"], "body")
        self.assertEqual(records[0]["text"], "Edited body element")
        self.assertEqual(records[0]["x"], 2.0)

    def test_prose_body_shape_is_skipped_when_qmd_has_no_body_element(self):
        self._write("", slide_heading='## Slide {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}')
        freeform_pptx.generate(self.pptx, self.qmd)
        result = freeform_import.import_edits(self.pptx, self.qmd)

        self.assertEqual(result["updated_elements"], 0)
        self.assertEqual(result["deleted_elements"], [])
        self.assertEqual(result["warnings"], [])

    def test_ambiguous_body_shapes_warn_and_do_not_delete_qmd_body_element(self):
        self._write(
            "- id: body\n  type: text\n  text: Original body element\n  x: 1\n  y: 2\n  w: 8\n  h: 2",
            slide_heading='## Slide {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\nProse body text.',
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        result = freeform_import.import_edits(self.pptx, self.qmd)
        source = self.qmd.read_text(encoding="utf-8")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", source).group(1))

        self.assertEqual(result["deleted_elements"], [])
        self.assertEqual(records[0]["id"], "body")
        self.assertTrue(any("AMBIGUOUS" in warning and "element 'body'" in warning for warning in result["warnings"]))

    def test_ambiguous_body_baseline_stays_ambiguous_after_one_shape_is_deleted(self):
        self._write(
            "- id: body\n  type: text\n  text: Original body element\n  x: 1\n  y: 2\n  w: 8\n  h: 2",
            slide_heading='## Slide {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\nProse body text.',
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        element_shape = next(shape for shape in prs.slides[0].shapes if shape.name == "mdst-freeform-body" and shape.text == "Original body element")
        prs.slides[0].shapes._spTree.remove(element_shape._element)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        source = self.qmd.read_text(encoding="utf-8")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", source).group(1))

        self.assertEqual(result["deleted_elements"], [])
        self.assertEqual(records[0]["id"], "body")
        self.assertTrue(any("AMBIGUOUS" in warning and "element 'body'" in warning for warning in result["warnings"]))

    def test_ambiguous_body_baseline_does_not_delete_qmd_when_all_shapes_are_deleted(self):
        self._write(
            "- id: body\n  type: text\n  text: Original body element\n  x: 1\n  y: 2\n  w: 8\n  h: 2",
            slide_heading='## Slide {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\nProse body text.',
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        for shape in list(prs.slides[0].shapes):
            if shape.name == "mdst-freeform-body":
                prs.slides[0].shapes._spTree.remove(shape._element)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        source = self.qmd.read_text(encoding="utf-8")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", source).group(1))

        self.assertEqual(result["deleted_elements"], [])
        self.assertEqual(records[0]["id"], "body")
        self.assertTrue(any("AMBIGUOUS" in warning and "element 'body'" in warning for warning in result["warnings"]))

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

    def test_preserved_and_image_write_targets_reject_paths_outside_deck(self):
        with self.assertRaisesRegex(ValueError, "escapes deck directory"):
            freeform_import._safe_deck_child(self.root, "../outside/manual.png")
        outside_temp = tempfile.TemporaryDirectory(dir=self.root.parent)
        outside = Path(outside_temp.name)
        link = self.root / "preserved"
        try:
            link.symlink_to(outside, target_is_directory=True)
        except (OSError, NotImplementedError) as exc:
            outside_temp.cleanup()
            self.skipTest(f"directory symlink/junction creation unavailable; direct containment check passed: {exc}")
        with self.assertRaisesRegex(ValueError, "escapes deck directory"):
            freeform_import._safe_deck_child(self.root, "preserved/source.pptx")
        outside_temp.cleanup()

    def test_manual_image_import_does_not_write_through_images_symlink(self):
        outside_temp = tempfile.TemporaryDirectory(dir=self.root.parent)
        outside = Path(outside_temp.name)
        image_dir = self.root / "images"
        try:
            image_dir.symlink_to(outside, target_is_directory=True)
        except (OSError, NotImplementedError) as exc:
            outside_temp.cleanup()
            self.skipTest(f"directory symlink/junction creation unavailable; containment helper test covers target rejection: {exc}")
        image_path = self.root / "manual-source.png"
        Image.new("RGB", (12, 8), (20, 30, 40)).save(image_path)
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        shape = slide.shapes.add_picture(str(image_path), 0, 0)
        with self.assertRaisesRegex(ValueError, "escapes deck directory"):
            freeform_import._manual_element_record(shape, "manual-1", self.root)
        self.assertEqual(list(outside.iterdir()), [])
        outside_temp.cleanup()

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

    def test_empty_text_import_keeps_valid_font_size_across_rebuilds(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 2\n  w: 8\n  h: 2\n  font_size: 18")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.text_frame.clear()
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["warnings"], [])
        imported = self.qmd.read_text(encoding="utf-8")
        self.assertNotRegex(imported, r"(?m)^\s*(?:font_size|[A-Za-z_]+): null\s*$")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", imported).group(1))
        self.assertEqual(records[0]["text"], "")
        self.assertEqual(records[0]["font_size"], 18)

        freeform_pptx.generate(self.pptx, self.qmd)
        second = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(second["warnings"], [])
        freeform_pptx.generate(self.pptx, self.qmd)
        self.assertEqual(freeform_pptx._front_matter(self.qmd.read_text(encoding="utf-8"))[1],
                         freeform_pptx._front_matter(imported)[1])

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
        photo.width += 360000
        photo._element.xpath(".//a:picLocks")[0].attrib.pop("noChangeAspect", None)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(result["updated_elements"], 3, result["warnings"])
        self.assertEqual(result["warnings"], [])
        updated = self.qmd.read_bytes()
        self.assertNotIn(b"\n...\n", updated)
        block = re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", updated.decode("utf-8"))
        records = freeform_import._records(block.group(1))
        by_id = {item["id"]: item for item in records}
        self.assertEqual(by_id["label"]["text"], "PowerPoint edited")
        self.assertEqual(by_id["photo"]["x"], 8.0)
        self.assertEqual(by_id["photo"]["w"], 3.0)

    def test_powerpoint_save_relationship_and_copied_card_creation_id_are_supported(self):
        images = self.root / "images"
        images.mkdir()
        Image.new("RGB", (12, 8), (45, 95, 155)).save(images / "photo.png")
        self._write(
            "- id: card-copy\n  type: shape\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n  fill: '#E2E8F0'\n"
            "- id: photo\n  type: image\n  src: photo.png\n  x: 7\n  y: 1\n  w: 2\n  h: 2"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        presentation = Presentation(str(self.pptx))
        slide = presentation.slides[0]
        photo = next(item for item in slide.shapes if item.name == "mdst-freeform-photo")
        photo.left += 720000
        presentation.save(str(self.pptx))

        # Evidence-backed PowerPoint package normalization: point at a second
        # relationship to the same image part. Image bytes and crop do not change.
        temporary = self.root / "renumbered.pptx"
        with ZipFile(self.pptx, "r") as source, ZipFile(temporary, "w") as target:
            for info in source.infolist():
                payload = source.read(info.filename)
                if info.filename == "ppt/slides/_rels/slide1.xml.rels":
                    rels = lxml_etree.fromstring(payload)
                    image_rel = next(rel for rel in rels if rel.attrib.get("Type", "").endswith("/image"))
                    duplicate_rel = lxml_etree.fromstring(lxml_etree.tostring(image_rel))
                    duplicate_rel.set("Id", "rId154")
                    rels.append(duplicate_rel)
                    payload = lxml_etree.tostring(rels, encoding="utf-8", xml_declaration=True)
                elif info.filename == "ppt/slides/slide1.xml":
                    root = lxml_etree.fromstring(payload)
                    picture = next(node for node in root.iter() if node.tag.endswith("}pic")
                                   and any(child.attrib.get("name") == "mdst-freeform-photo"
                                           for child in node.iter() if child.tag.endswith("}cNvPr")))
                    blip = next(node for node in picture.iter() if node.tag.endswith("}blip"))
                    blip.set("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", "rId154")
                    # A copied card receives this nonvisual PowerPoint ID.
                    shape = next(node for node in root.iter() if node.tag.endswith("}sp")
                                 and any(child.attrib.get("name") == "mdst-freeform-card-copy"
                                         for child in node.iter() if child.tag.endswith("}cNvPr")))
                    c_nv_pr = next(node for node in shape.iter() if node.tag.endswith("}cNvPr"))
                    extension = lxml_etree.SubElement(c_nv_pr, "{http://schemas.openxmlformats.org/drawingml/2006/main}extLst")
                    ext = lxml_etree.SubElement(extension, "{http://schemas.openxmlformats.org/drawingml/2006/main}ext",
                                                uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}")
                    lxml_etree.SubElement(ext, "{http://schemas.microsoft.com/office/drawing/2014/main}creationId",
                                          id="{278B9D76-6212-D755-074F-27B66A27A8C7}")
                    lxml_etree.SubElement(ext, "{urn:mdst-test}manualMarker", value="edited")
                    payload = lxml_etree.tostring(root, encoding="utf-8", xml_declaration=True)
                target.writestr(info, payload)
        temporary.replace(self.pptx)

        baseline_path = self.root / "baseline.pptx"
        freeform_pptx.generate(baseline_path, self.qmd)
        baseline_photo = next(item for item in Presentation(str(baseline_path)).slides[0].shapes
                              if item.name == "mdst-freeform-photo")
        current_photo = next(item for item in Presentation(str(self.pptx)).slides[0].shapes
                             if item.name == "mdst-freeform-photo")
        self.assertEqual(freeform_import._normalized_style_xml(current_photo),
                         freeform_import._normalized_style_xml(baseline_photo))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        source = self.qmd.read_text(encoding="utf-8")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", source).group(1))
        by_id = {item["id"]: item for item in records}
        self.assertEqual(by_id["card-copy"]["x"], 1.0)
        self.assertEqual(by_id["photo"]["x"], 9.0)
        card_preservation = next(item for item in result["preserved_elements"]
                                 if item["element_id"] == "card-copy")
        self.assertEqual(card_preservation["reasons"], ["unsupported text or shape style property"],
                         result["warnings"])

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
        self.assertNotIn("id: deleted", text)
        self.assertTrue(any(item.get("element_id") == "deleted" for item in result["deleted_elements"]))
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

    def test_duplicate_shape_ids_keep_both_shapes_with_stable_copy_id(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        original = next(item for item in slide.shapes if item.name == "mdst-freeform-label")
        original.left += 360000
        duplicate = slide.shapes.add_textbox(original.left + 360000, original.top, original.width, original.height)
        duplicate.name = "mdst-freeform-label"
        duplicate.text_frame.text = "Different duplicate"
        duplicate._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        duplicate2 = slide.shapes.add_textbox(original.left + 720000, original.top, original.width, original.height)
        duplicate2.name = "mdst-freeform-label"
        duplicate2.text_frame.text = "Third duplicate"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual([item["element_id"] for item in result["duplicated_elements"]], ["label-copy", "label-copy2"])
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")).group(1))
        by_id = {item["id"]: item for item in records}
        self.assertEqual(set(by_id), {"label", "label-copy", "label-copy2"})
        self.assertEqual(by_id["label"]["text"], "Original")
        # Text changes on a shape preserved for an unsupported effect stay out
        # of QMD; the snapshot remains the source until explicit unlock.
        self.assertEqual(by_id["label-copy"]["text"], "Original")
        self.assertTrue(by_id["label-copy"]["locked"])
        preserved_copy = next(item for item in result["preserved_elements"] if item["element_id"] == "label-copy")
        self.assertTrue(preserved_copy["origin_uncertain"])
        import yaml
        manifest = yaml.safe_load((self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))
        manifest_copies = {item["element_id"]: item for item in manifest["entries"]}
        self.assertEqual(manifest_copies["label-copy"]["occurrence"], 1)
        self.assertEqual(manifest_copies["label-copy2"]["occurrence"], 2)
        self.assertTrue(any("text change remains in preserved manual design until unlock" in warning for warning in result["warnings"]))
        freeform_pptx.generate(self.pptx, self.qmd)
        regenerated = Presentation(str(self.pptx))
        self.assertEqual(next(item for item in regenerated.slides[0].shapes if item.name == "mdst-freeform-label-copy").text, "Different duplicate")
        self.assertEqual(next(item for item in regenerated.slides[0].shapes if item.name == "mdst-freeform-label-copy2").text, "Third duplicate")

        second = freeform_import.import_edits(self.pptx, self.qmd)
        records_again = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")).group(1))
        self.assertEqual({item["id"] for item in records_again}, {"label", "label-copy", "label-copy2"})
        self.assertFalse(second["duplicated_elements"])

    def test_duplicate_qmd_records_follow_manual_shape_z_order(self):
        self._write(
            "- id: back\n  type: text\n  text: Back\n  x: 1\n  y: 1\n  w: 4\n  h: 1\n"
            "- id: front\n  type: text\n  text: Front\n  x: 1\n  y: 3\n  w: 4\n  h: 1"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        back = next(item for item in slide.shapes if item.name == "mdst-freeform-back")
        front = next(item for item in slide.shapes if item.name == "mdst-freeform-front")
        duplicate = slide.shapes.add_textbox(back.left, back.top + 360000, back.width, back.height)
        duplicate.name = "mdst-freeform-back"
        duplicate.text_frame.text = "Middle copy"
        slide.shapes._spTree.remove(duplicate._element)
        slide.shapes._spTree.insert(slide.shapes._spTree.index(front._element), duplicate._element)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(len(result["duplicated_elements"]), 1)
        records = freeform_import._records(re.search(
            r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")
        ).group(1))
        self.assertEqual([item["id"] for item in records], ["back", "back-copy", "front"])
        self.assertEqual(records[1]["text"], "Back")
        self.assertTrue(records[1]["locked"])
        entry = next(item for item in result["preserved_elements"] if item["element_id"] == "back-copy")
        self.assertTrue(any("text change remains in preserved manual design" in reason for reason in entry["reasons"]))

        freeform_pptx.generate(self.pptx, self.qmd)
        regenerated = Presentation(str(self.pptx))
        names = [item.name for item in regenerated.slides[0].shapes]
        self.assertLess(names.index("mdst-freeform-back"), names.index("mdst-freeform-back-copy"))
        self.assertLess(names.index("mdst-freeform-back-copy"), names.index("mdst-freeform-front"))
        self.assertEqual(
            next(item for item in regenerated.slides[0].shapes if item.name == "mdst-freeform-back-copy").text,
            "Middle copy",
        )

    def test_style_matched_duplicate_imports_supported_text_change(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        original = next(item for item in slide.shapes if item.name == "mdst-freeform-label")
        duplicate_xml = deepcopy(original._element)
        duplicate_xml.xpath(".//p:cNvPr")[0].set("id", "999")
        slide.shapes._spTree.insert(slide.shapes._spTree.index(original._element) + 1, duplicate_xml)
        duplicate = [item for item in slide.shapes if item.name == "mdst-freeform-label"][1]
        duplicate.left += 360000
        duplicate.text_frame.paragraphs[0].runs[0].text = "Supported duplicate text"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertEqual(len(result["duplicated_elements"]), 1)
        records = freeform_import._records(re.search(
            r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")
        ).group(1))
        copy_record = next(item for item in records if item["id"] == "label-copy")
        self.assertEqual(copy_record["text"], "Supported duplicate text", {"copy": copy_record, "preserved": result["preserved_elements"], "warnings": result["warnings"]})
        self.assertNotIn("locked", copy_record)

    def test_unsupported_run_formatting_preserves_whole_shape_but_imports_supported_geometry(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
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
        self.assertEqual(result["updated_elements"], 1)
        self.assertIn(b"x: 2.0", self.qmd.read_bytes())
        self.assertIn(b"locked: true", self.qmd.read_bytes())
        self.assertTrue((self.root / "deck.preserved.yaml").is_file())
        self.assertIn("source-", (self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))

    def test_run_color_alpha_preserves_shape_and_does_not_import_text_change(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1\n  color: '#0F2A4D'")
        freeform_pptx.generate(self.pptx, self.qmd)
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
        self.assertEqual(result["updated_elements"], 1)
        self.assertIn(b"x: 2.0", self.qmd.read_bytes())
        self.assertIn(b"text: Original", self.qmd.read_bytes())
        self.assertNotIn(b"text: Edited", self.qmd.read_bytes())
        self.assertIn(b"locked: true", self.qmd.read_bytes())
        self.assertEqual(result["preserved_elements"][0]["element_id"], "label")
        self.assertTrue(any("text change remains in preserved manual design until unlock" in warning for warning in result["warnings"]))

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

    def test_nondefault_line_break_style_preserves_shape_but_imports_geometry(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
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
        self.assertEqual(result["updated_elements"], 1)
        self.assertIn(b"x: 2.0", self.qmd.read_bytes())
        self.assertIn(b"locked: true", self.qmd.read_bytes())

    def test_changed_fill_transparency_preserves_shape_but_imports_geometry_and_color(self):
        self._write("- id: card\n  type: shape\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n  fill: '#E2E8F0'\n  line_color: '#2563EB'")
        freeform_pptx.generate(self.pptx, self.qmd)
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
        self.assertEqual(result["updated_elements"], 1)
        self.assertIn(b"x: 2.0", self.qmd.read_bytes())
        self.assertIn(b"locked: true", self.qmd.read_bytes())

    def test_character_spacing_change_preserves_shape_but_imports_geometry(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        run = shape.text_frame.paragraphs[0].runs[0]
        run.text = "Edited"
        run._r.get_or_add_rPr().set("spc", "150")
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any("unsupported paragraph or run style property" in warning for warning in result["warnings"]))
        self.assertEqual(result["updated_elements"], 1)
        self.assertIn(b"x: 2.0", self.qmd.read_bytes())
        self.assertIn(b"locked: true", self.qmd.read_bytes())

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

    def test_shape_kind_and_line_width_import_independently(self):
        from pptx.enum.shapes import MSO_SHAPE

        self._write("- id: card\n  type: shape\n  shape: rectangle\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n  fill: '#E2E8F0'\n  line_width: 1.5")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        old = next(item for item in slide.shapes if item.name == "mdst-freeform-card")
        replacement = slide.shapes.add_shape(MSO_SHAPE.OVAL, old.left, old.top, old.width, old.height)
        replacement.name = old.name
        replacement.line.width = Pt(4.25)
        slide.shapes._spTree.remove(old._element)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")).group(1))
        card = records[0]
        self.assertEqual(card["shape"], "ellipse")
        self.assertEqual(card["line_width"], 4.25)
        self.assertFalse(result["preserved_elements"])

    def test_block_arrow_dimension_changes_import_for_endpoint_and_vector_records(self):
        forms = (
            "x: 2\n  y: 2\n  w: 5\n  h: 1",
            "x1: 2\n  y1: 2\n  x2: 7\n  y2: 3",
        )
        for index, geometry in enumerate(forms):
            with self.subTest(geometry_form=index):
                self._write(
                    "- id: arrow\n  type: arrow\n  arrow_style: block\n  thickness_cm: 1.2\n  " + geometry
                )
                freeform_pptx.generate(self.pptx, self.qmd)
                prs = Presentation(str(self.pptx))
                arrow = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-arrow")
                arrow.width += 360000
                arrow.height += 180000
                prs.save(str(self.pptx))

                result = freeform_import.import_edits(self.pptx, self.qmd)
                record = freeform_import._records(re.search(
                    r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")
                ).group(1))[0]
                self.assertGreater(record["thickness_cm"], 1.2)
                delta_x = record["w"] if "w" in record else record["x2"] - record["x1"]
                delta_y = record["h"] if "h" in record else record["y2"] - record["y1"]
                self.assertGreater(math.hypot(delta_x, delta_y), 5)
                self.assertFalse(result["preserved_elements"])

    def test_title_text_imports_while_styling_is_preserved_as_title_entry(self):
        import yaml

        self._write("- id: label\n  type: text\n  text: Label\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        title = prs.slides[0].shapes.title
        title.text = "Edited title"
        title.text_frame.paragraphs[0].runs[0].font.bold = True
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertIn("Edited title", self.qmd.read_text(encoding="utf-8"))
        title_entries = [item for item in result["preserved_elements"] if item["element_id"] == "__title__"]
        self.assertEqual(len(title_entries), 1)
        manifest = (self.root / "deck.preserved.yaml").read_text(encoding="utf-8")
        self.assertIn("element_id: __title__", manifest)

        prs = Presentation(str(self.pptx))
        title = prs.slides[0].shapes.title
        prs.slides[0].shapes._spTree.remove(title._element)
        prs.save(str(self.pptx))
        deleted = freeform_import.import_edits(self.pptx, self.qmd)
        active_manifest = yaml.safe_load((self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))
        self.assertFalse(any(entry.get("element_id") == "__title__" for entry in active_manifest.get("entries", [])))
        self.assertTrue(any(item.get("element_id") == "__title__" for item in deleted["deleted_elements"]))

    def test_same_unsupported_edit_import_is_manifest_idempotent(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        shape._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        prs.save(str(self.pptx))

        first = freeform_import.import_edits(self.pptx, self.qmd)
        manifest_before = (self.root / "deck.preserved.yaml").read_bytes()
        second = freeform_import.import_edits(self.pptx, self.qmd)
        manifest_after = (self.root / "deck.preserved.yaml").read_bytes()
        self.assertEqual(first["preserved_elements"], second["preserved_elements"])
        self.assertEqual(manifest_before, manifest_after)
        self.assertEqual(len(list((self.root / "preserved").glob("source-*.pptx"))), 1)

    def test_deleted_preserved_element_is_removed_from_active_manifest(self):
        import yaml

        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.left += 360000
        shape._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        prs.save(str(self.pptx))
        freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(yaml.safe_load((self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))["entries"])

        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        prs.slides[0].shapes._spTree.remove(shape._element)
        prs.save(str(self.pptx))
        result = freeform_import.import_edits(self.pptx, self.qmd)
        manifest = yaml.safe_load((self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))
        self.assertFalse(any(item.get("element_id") == "label" for item in manifest.get("entries", [])))
        self.assertTrue(any(item.get("element_id") == "label" for item in result["deleted_elements"]))

    def test_supported_unmanaged_shape_and_textbox_are_added_once(self):
        from pptx.enum.shapes import MSO_SHAPE

        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 360000, 360000, 720000, 720000)
        rect.text_frame.text = "Manual card"
        textbox = slide.shapes.add_textbox(1440000, 1440000, 1080000, 360000)
        textbox.text_frame.text = "Manual note"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        text = self.qmd.read_text(encoding="utf-8")
        self.assertEqual(set(result["added_elements"]), {
            "slide-123e4567-e89b-42d3-a456-426614174000:manual-1",
            "slide-123e4567-e89b-42d3-a456-426614174000:manual-2",
        })
        self.assertIn("id: manual-1", text)
        self.assertIn("id: manual-2", text)
        self.assertIn("Manual card", text)
        self.assertIn("Manual note", text)
        second = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertFalse(second["added_elements"])
        self.assertEqual(text, self.qmd.read_text(encoding="utf-8"))

    def test_unrepresentable_unmanaged_table_is_preserved_without_qmd_element(self):
        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        table = prs.slides[0].shapes.add_table(1, 1, 360000, 360000, 720000, 360000)
        table.table.cell(0, 0).text = "Manual table"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any(item["kind"] == "added" and item["element_id"].startswith("manual-")
                            for item in result["preserved_elements"]))
        self.assertNotIn("Manual table", self.qmd.read_text(encoding="utf-8"))
        self.assertTrue((self.root / "deck.preserved.yaml").is_file())

    def test_deleted_preserved_added_table_is_removed_from_active_manifest(self):
        import yaml

        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        table = prs.slides[0].shapes.add_table(1, 1, 360000, 360000, 720000, 360000)
        table.table.cell(0, 0).text = "Manual table"
        prs.save(str(self.pptx))
        first = freeform_import.import_edits(self.pptx, self.qmd)
        added_id = next(item["element_id"] for item in first["preserved_elements"] if item["kind"] == "added")
        self.assertTrue(any(item.get("element_id") == added_id for item in yaml.safe_load(
            (self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))["entries"]))

        prs = Presentation(str(self.pptx))
        table = next(item for item in prs.slides[0].shapes if item.shape_type == MSO_SHAPE_TYPE.TABLE)
        prs.slides[0].shapes._spTree.remove(table._element)
        prs.save(str(self.pptx))
        freeform_import.import_edits(self.pptx, self.qmd)
        manifest = yaml.safe_load((self.root / "deck.preserved.yaml").read_text(encoding="utf-8"))
        self.assertFalse(any(item.get("element_id") == added_id for item in manifest.get("entries", [])))

    def test_reimport_changed_preserved_addition_uses_new_snapshot_and_regenerates_latest_design(self):
        import yaml
        from pptx.enum.shapes import MSO_SHAPE

        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = prs.slides[0].shapes.add_shape(MSO_SHAPE.CHEVRON, 360000, 360000, 720000, 540000)
        shape.text_frame.text = "First preserved text"
        prs.save(str(self.pptx))
        first = freeform_import.import_edits(self.pptx, self.qmd)
        entry_id = next(item["element_id"] for item in first["preserved_elements"] if item["kind"] == "added")
        manifest_path = self.root / "deck.preserved.yaml"
        first_manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8"))
        first_entry = next(item for item in first_manifest["entries"] if item["element_id"] == entry_id)
        first_snapshot = first_entry["snapshot"]

        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes
                     if item.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and item.auto_shape_type == MSO_SHAPE.CHEVRON)
        shape.left += 540000
        shape.text_frame.text = "Updated preserved text"
        prs.save(str(self.pptx))
        changed_hash = __import__("hashlib").sha256(self.pptx.read_bytes()).hexdigest()
        second = freeform_import.import_edits(self.pptx, self.qmd)
        second_manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8"))
        second_entries = [item for item in second_manifest["entries"] if item.get("kind") == "added"]
        updated_entry = next(item for item in second_entries if item["element_id"] == entry_id)
        self.assertEqual(updated_entry["snapshot"], f"preserved/source-{changed_hash[:16]}.pptx")
        self.assertNotEqual(updated_entry["snapshot"], first_snapshot)
        self.assertEqual(updated_entry["text"], "Updated preserved text")
        self.assertEqual([item["element_id"] for item in second_entries], [entry_id])
        self.assertEqual([item["element_id"] for item in second["preserved_elements"]], [entry_id])

        expected_left = shape.left
        freeform_pptx.generate(self.pptx, self.qmd)
        generated = Presentation(str(self.pptx))
        restored = next(item for item in generated.slides[0].shapes if item.name == f"mdst-freeform-{entry_id}")
        self.assertEqual(restored.left, expected_left)
        self.assertEqual(restored.text_frame.text, "Updated preserved text")

    def test_colliding_added_preserve_fingerprints_reimport_by_occurrence(self):
        import yaml
        from pptx.enum.shapes import MSO_SHAPE

        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        first = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, 720000, 720000, 1080000, 720000)
        first.name = "Manual same-name"
        first.text_frame.text = "Same text"
        first.fill.solid()
        first.fill.fore_color.rgb = RGBColor(0xD0, 0x20, 0x20)
        second = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, 720000, 720000, 1080000, 720000)
        second.name = "Manual same-name"
        second.text_frame.text = "Same text"
        second.fill.solid()
        second.fill.fore_color.rgb = RGBColor(0x20, 0x30, 0xD0)
        prs.save(str(self.pptx))

        first_result = freeform_import.import_edits(self.pptx, self.qmd)
        manifest_path = self.root / "deck.preserved.yaml"
        first_manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8"))
        first_entries = [item for item in first_manifest["entries"] if item.get("kind") == "added"]
        self.assertEqual(len(first_entries), 2)
        self.assertEqual({item["shape_name"] for item in first_entries}, {"Manual same-name"})
        self.assertEqual(sorted(item["occurrence"] for item in first_entries), [0, 1])
        self.assertEqual([item["z_index"] for item in first_entries],
                         sorted(item["z_index"] for item in first_entries))
        self.assertLess(first_entries[0]["z_index"], first_entries[1]["z_index"])
        self.assertTrue(all(item["origin_uncertain"] for item in first_entries), first_entries)
        first_ids = {item["element_id"] for item in first_entries}
        self.assertEqual(len(first_ids), 2)

        second_result = freeform_import.import_edits(self.pptx, self.qmd)
        second_manifest = yaml.safe_load(manifest_path.read_text(encoding="utf-8"))
        second_entries = [item for item in second_manifest["entries"] if item.get("kind") == "added"]
        self.assertEqual(len(second_entries), 2)
        self.assertEqual({item["element_id"] for item in second_entries}, first_ids)
        self.assertEqual([item["occurrence"] for item in second_entries], [item["occurrence"] for item in first_entries])
        self.assertEqual([item["z_index"] for item in second_entries], [item["z_index"] for item in first_entries])
        self.assertEqual(len(second_result["preserved_elements"]), len(first_result["preserved_elements"]))
        self.assertEqual(len([item for item in second_result["preserved_elements"] if item["kind"] == "added"]), 2)

        freeform_pptx.generate(self.pptx, self.qmd)
        regenerated = Presentation(str(self.pptx))
        restored = {item.name: item for item in regenerated.slides[0].shapes
                    if item.name in {f"mdst-freeform-{element_id}" for element_id in first_ids}}
        self.assertEqual(len(restored), 2)
        colors = {name: str(shape.fill.fore_color.rgb) for name, shape in restored.items()}
        self.assertEqual(colors["mdst-freeform-manual-1"], "D02020")
        self.assertEqual(colors["mdst-freeform-manual-2"], "2030D0")

    def test_no_crop_image_addition_extracts_without_overwrite_and_cropped_image_is_preserved(self):
        image_dir = self.root / "images"
        image_dir.mkdir()
        source = image_dir / "manual-source.png"
        Image.new("RGB", (14, 9), (23, 45, 67)).save(source)
        blob = source.read_bytes()
        digest = __import__("hashlib").sha256(blob).hexdigest()
        collision = image_dir / f"manual-{digest[:8]}.png"
        collision.write_bytes(b"existing unrelated asset")
        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        slide.shapes.add_picture(str(source), 360000, 360000, width=720000, height=460000)
        cropped = slide.shapes.add_picture(str(source), 1800000, 360000, width=720000, height=460000)
        cropped.crop_left = 0.1
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        qmd = self.qmd.read_text(encoding="utf-8")
        self.assertEqual(collision.read_bytes(), b"existing unrelated asset")
        records = freeform_import._records(re.search(r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", qmd).group(1))
        image_record = next(item for item in records if item.get("type") == "image")
        extracted = image_dir / image_record["src"]
        self.assertEqual(extracted.read_bytes(), blob)
        self.assertNotEqual(extracted, collision)
        self.assertTrue(any(item["kind"] == "added" for item in result["preserved_elements"]))

    def test_replaced_image_relationship_is_preserved_alongside_other_qmd_image(self):
        images = self.root / "images"
        images.mkdir()
        Image.new("RGB", (12, 8), (210, 20, 30)).save(images / "photo.png")
        Image.new("RGB", (12, 8), (20, 40, 210)).save(images / "other.png")
        replacement = images / "replacement.png"
        Image.new("RGB", (12, 8), (20, 210, 40)).save(replacement)
        self._write(
            "- id: photo\n  type: image\n  src: photo.png\n  x: 1\n  y: 1\n  w: 2\n  h: 2\n"
            "- id: other\n  type: image\n  src: other.png\n  x: 5\n  y: 1\n  w: 2\n  h: 2"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        photo = next(item for item in slide.shapes if item.name == "mdst-freeform-photo")
        replacement_picture = slide.shapes.add_picture(str(replacement), 0, 0)
        replacement_rid = replacement_picture._pic.blipFill.blip.rEmbed
        self.assertNotEqual(photo._pic.blipFill.blip.rEmbed, replacement_rid)
        photo._pic.blipFill.blip.rEmbed = replacement_rid
        slide.shapes._spTree.remove(replacement_picture._element)
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        self.assertTrue(any(item["element_id"] == "photo" for item in result["preserved_elements"]),
                        result["warnings"])
        records = freeform_import._records(re.search(
            r"(?ms)^```slide-elements\s*\n(.*?)^```\s*$", self.qmd.read_text(encoding="utf-8")
        ).group(1))
        self.assertEqual({item["id"] for item in records}, {"photo", "other"})
        self.assertEqual(next(item for item in records if item["id"] == "photo")["x"], 1.0)
        self.assertEqual(next(item for item in records if item["id"] == "other")["x"], 5.0)

    def test_added_picture_effect_and_border_are_preserved_as_added_shapes(self):
        image_dir = self.root / "images"
        image_dir.mkdir()
        source = image_dir / "manual-source.png"
        Image.new("RGB", (16, 10), (45, 90, 135)).save(source)
        self._write("- id: label\n  type: text\n  text: Base\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        effected = slide.shapes.add_picture(str(source), 360000, 360000, width=720000, height=450000)
        effected._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        bordered = slide.shapes.add_picture(str(source), 1440000, 360000, width=720000, height=450000)
        bordered.line.width = Pt(2.5)
        bordered.line.color.rgb = RGBColor(0x12, 0x34, 0x56)
        styled_text = slide.shapes.add_textbox(2520000, 360000, 1080000, 450000)
        styled_text.text_frame.text = "Manual font"
        styled_text.text_frame.paragraphs[0].runs[0].font.name = "Arial"
        prs.save(str(self.pptx))

        result = freeform_import.import_edits(self.pptx, self.qmd)
        added_entries = [item for item in result["preserved_elements"] if item["kind"] == "added"]
        self.assertEqual(len(added_entries), 3)
        self.assertEqual(len({item["element_id"] for item in added_entries}), 3)
        self.assertNotIn("manual-", self.qmd.read_text(encoding="utf-8"))
        freeform_pptx.generate(self.pptx, self.qmd)
        generated = Presentation(str(self.pptx))
        preserved = [next(item for item in generated.slides[0].shapes
                          if item.name == f"mdst-freeform-{entry['element_id']}") for entry in added_entries]
        self.assertEqual(len(preserved), 3)
        self.assertTrue(any("softEdge" in item._element.spPr.xml for item in preserved),
                        {"entries": added_entries, "shapes": [(item.name, item.shape_type, item.left, item._element.xml) for item in generated.slides[0].shapes if item.name.startswith("mdst-freeform-manual-")]})
        self.assertTrue(any(item.line.width.pt == 2.5 and item.line.color.rgb == RGBColor(0x12, 0x34, 0x56)
                            for item in preserved))
        self.assertTrue(any(item.has_text_frame and item.text_frame.text == "Manual font"
                            and item.text_frame.paragraphs[0].runs[0].font.name == "Arial" for item in preserved))

    def test_preserved_picture_relationship_and_shape_survive_two_regenerations(self):
        images = self.root / "images"
        images.mkdir()
        Image.new("RGB", (12, 8), (12, 34, 56)).save(images / "photo.png")
        self._write(
            "- id: card\n  type: shape\n  shape: rectangle\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n  fill: '#E2E8F0'\n"
            "- id: photo\n  type: image\n  src: photo.png\n  x: 6\n  y: 1\n  w: 3\n  h: 2"
        )
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        slide = prs.slides[0]
        card = next(item for item in slide.shapes if item.name == "mdst-freeform-card")
        card.left += 360000
        card.text_frame.text = "Manual card"
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0x12, 0x34, 0x56)
        card._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        photo = next(item for item in slide.shapes if item.name == "mdst-freeform-photo")
        photo.crop_left = 0.1
        prs.save(str(self.pptx))
        freeform_import.import_edits(self.pptx, self.qmd)

        expected_left = card.left
        expected_fill = RGBColor(0x12, 0x34, 0x56)
        self.assertIn(b"locked: true", self.qmd.read_bytes())
        self.assertTrue(any(entry.name.startswith("source-") for entry in (self.root / "preserved").iterdir()))

        # A locked QMD record may be omitted by an author; the manifest remains
        # authoritative and restores the exact hand-edited shape.
        qmd_text = self.qmd.read_text(encoding="utf-8")
        qmd_text = re.sub(r"(?ms)^- id: card\n.*?(?=^- id:|\Z)", "", qmd_text)
        self.qmd.write_text(qmd_text, encoding="utf-8")
        for _ in range(2):
            warnings = freeform_pptx.generate(self.pptx, self.qmd)
            self.assertTrue(any("reapplied (locked manual design)" in warning for warning in warnings))
            generated = Presentation(str(self.pptx))
            generated_slide = generated.slides[0]
            restored = next(item for item in generated_slide.shapes if item.name == "mdst-freeform-card")
            restored_photo = next(item for item in generated_slide.shapes if item.name == "mdst-freeform-photo")
            self.assertEqual(restored.left, expected_left)
            self.assertEqual(restored.text, "Manual card")
            self.assertEqual(restored.fill.fore_color.rgb, expected_fill)
            self.assertEqual(restored_photo.shape_type, MSO_SHAPE_TYPE.PICTURE)
            self.assertGreaterEqual(generated_slide.shapes._spTree.index(restored._element), 2)

    def test_unresolved_external_preserved_relationship_fails_without_overwriting_pptx(self):
        self._write("- id: label\n  type: text\n  text: Original\n  x: 1\n  y: 1\n  w: 4\n  h: 1")
        freeform_pptx.generate(self.pptx, self.qmd)
        prs = Presentation(str(self.pptx))
        shape = next(item for item in prs.slides[0].shapes if item.name == "mdst-freeform-label")
        shape.click_action.hyperlink.address = "https://example.invalid/manual-target"
        shape._element.spPr.append(parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:softEdge rad="63500"/></a:effectLst>'
        ))
        prs.save(str(self.pptx))
        freeform_import.import_edits(self.pptx, self.qmd)
        manual_bytes = self.pptx.read_bytes()

        with self.assertRaisesRegex(freeform_pptx.FreeformError, "external relationship"):
            freeform_pptx.generate(self.pptx, self.qmd)
        self.assertEqual(self.pptx.read_bytes(), manual_bytes)


if __name__ == "__main__":
    unittest.main()
