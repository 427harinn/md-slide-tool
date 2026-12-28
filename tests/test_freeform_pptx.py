import json
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from pptx import Presentation
from pptx.dml.color import RGBColor

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import freeform_pptx


class FreeformGenerationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.template = ROOT / "mcp" / "templates" / "waves_blue" / "template.pptx"
        self.qmd = self.root / "deck.qmd"
        self.output = self.root / "deck.pptx"
        shutil.copy2(self.template, self.root / "template.pptx")

    def tearDown(self):
        self.temp.cleanup()

    def _write(self, body):
        self.qmd.write_text(
            "---\ntitle: Test\nmd-slide-tool-format: freeform-v1\ntemplate-id: waves_blue\n"
            "reference-doc: template.pptx\n---\n\n" + body,
            encoding="utf-8",
        )

    def _render_image_element(self, image_size, frame_size):
        from PIL import Image

        image_dir = self.root / "images"
        image_dir.mkdir(exist_ok=True)
        Image.new("RGB", image_size, "white").save(image_dir / "photo.png")
        self._write(
            "## Slide\n\n```slide-elements\n"
            f"- id: photo\n  type: image\n  src: photo.png\n  x: 1\n  y: 1\n  w: {frame_size[0]}\n  h: {frame_size[1]}\n"
            "```\n"
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        picture = next(
            shape for shape in Presentation(str(self.output)).slides[0].shapes
            if shape.name == "mdst-freeform-photo"
        )
        return picture, warnings

    def _assert_effective_image_ratio_matches_frame(self, picture):
        image_width, image_height = picture.image.size
        effective_width = image_width * (1 - picture.crop_left - picture.crop_right)
        effective_height = image_height * (1 - picture.crop_top - picture.crop_bottom)
        self.assertAlmostEqual(effective_width / effective_height, picture.width / picture.height, places=4)

    def test_only_explicit_marker_selects_new_format(self):
        self._write("## Slide\n")
        self.assertTrue(freeform_pptx.is_freeform_qmd(self.qmd))
        self.qmd.write_text("---\ntitle: Test\n---\n\n## Slide\n", encoding="utf-8")
        self.assertFalse(freeform_pptx.is_freeform_qmd(self.qmd))

    def test_freeform_keeps_ordinary_bullet_body_when_elements_are_absent(self):
        self._write("## Decisions\n\n- Keep the current API\n- Add a clear warning\n")
        warnings = freeform_pptx.generate(self.output, self.qmd)
        slide = Presentation(str(self.output)).slides[0]
        body = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-body")
        self.assertEqual([paragraph.text for paragraph in body.text_frame.paragraphs], ["Keep the current API", "Add a clear warning"])
        self.qmd.write_text("---\ntitle: Test\n---\n\n```yaml\nmd-slide-tool-format: freeform-v1\n```\n", encoding="utf-8")
        self.assertFalse(freeform_pptx.is_freeform_qmd(self.qmd))

    def test_reference_doc_can_be_quoted_or_absolute(self):
        self._write("## Slide\n")
        absolute_path = str((self.root / "template.pptx").resolve()).replace("\\", "/")
        text = self.qmd.read_text(encoding="utf-8").replace("reference-doc: template.pptx", f'reference-doc: "{absolute_path}"')
        self.qmd.write_text(text, encoding="utf-8")
        metadata, _ = freeform_pptx._front_matter(text)
        self.assertEqual(freeform_pptx._template_path(metadata, self.qmd), (self.root / "template.pptx").resolve())

    def test_template_info_measures_master_layout_font_and_semantic_styles(self):
        info = freeform_pptx.template_info("waves_blue", self.template)
        self.assertEqual(info["slide_size_cm"], {"width": 33.87, "height": 19.05})
        self.assertIsNotNone(info["title_layout"])
        self.assertEqual(info["master_decoration"]["picture_count"], 1)
        self.assertTrue(info["fonts"]["minor"])
        self.assertEqual(info["semantic_styles"]["accent"], "#2563EB")

    def test_new_textbox_does_not_inherit_bullet_font_defaults(self):
        for template_id in ("waves_blue", "company_blue"):
            template = ROOT / "mcp" / "templates" / template_id / "template.pptx"
            prs = Presentation(str(template))
            slide = prs.slides.add_slide(freeform_pptx._choose_layout(prs))
            box = slide.shapes.add_textbox(100000, 100000, 1000000, 300000)
            box.text = "Bullet"
            run = box.text_frame.paragraphs[0].runs[0]
            self.assertIsNone(run.font.name, template_id)
            self.assertIsNone(run.font.size, template_id)
            info = freeform_pptx.template_info(template_id, template)
            self.assertTrue(info["fonts"]["minor"] or info["fonts"]["major"])
            if template_id == "company_blue":
                accent = freeform_pptx._rgb("accent", freeform_pptx.SEMANTIC_STYLES[template_id], info["theme_palette"], "text")
                text = freeform_pptx._rgb("text", freeform_pptx.SEMANTIC_STYLES[template_id], info["theme_palette"], "text")
                self.assertEqual(accent, RGBColor.from_string("0066FF"))
                self.assertEqual(text, RGBColor.from_string(info["theme_palette"]["dk1"][1:]))

    def test_render_preserves_master_and_title_placeholder_removes_body(self):
        self._write('## Title {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\n- one\n- two\n')
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(warnings, [])
        prs = Presentation(str(self.output))
        self.assertEqual(len(prs.slides), 1)
        slide = prs.slides[0]
        self.assertEqual(slide.name, "slide-123e4567-e89b-42d3-a456-426614174000")
        title = next(s for s in slide.shapes if s.is_placeholder and int(s.placeholder_format.type) in (1, 3))
        self.assertEqual(title.text, "Title")
        self.assertFalse(any(s.is_placeholder and int(s.placeholder_format.type) in (2, 7) for s in slide.shapes))
        body = next(s for s in slide.shapes if s.name == "mdst-freeform-body")
        self.assertIn("one", body.text)
        self.assertIn("two", body.text)
        self.assertIsNone(body.text_frame.paragraphs[0].runs[0].font.name)
        body_style = freeform_pptx._master_body_text_style(self.template)
        self.assertEqual(body.text_frame.paragraphs[0].runs[0].font.size.pt, body_style["font_size_pt"])
        body_p_xml = body.text_frame.paragraphs[0]._p.xml
        self.assertIn(f'marL="{body_style["left_indent_emu"]}"', body_p_xml)
        self.assertIn(f'indent="{body_style["hanging_indent_emu"]}"', body_p_xml)
        self.assertIn('<a:buChar char="•"', body.text_frame.paragraphs[0]._p.xml)
        self.assertIn(f'<a:buFont typeface="{body_style["bullet_font"]}"', body.text_frame.paragraphs[0]._p.xml)
        self.assertTrue(any(rel.reltype.endswith("/slideLayout") for rel in slide.part.rels.values()))

    def test_orphan_preservation_entry_warns_and_remains_in_manifest(self):
        self._write('## Slide {slide-id="slide-current"}\n')
        manifest = self.root / "deck.preserved.yaml"
        manifest.write_text(
            "schema_version: 1\nentries:\n  - slide_id: slide-missing\n    element_id: manual-1\n"
            "    kind: added\n    reasons: [unsupported]\n    z_index: 0\n    shape_name: Shape 1\n"
            "    occurrence: 0\n    snapshot: preserved/source-deadbeef.pptx\n    text: ''\n    origin_uncertain: false\n"
            "mappings: []\n",
            encoding="utf-8",
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertTrue(any("orphan slide slide-missing" in warning for warning in warnings))
        self.assertIn("element_id: manual-1", manifest.read_text(encoding="utf-8"))

    def test_missing_and_corrupt_preserved_snapshot_fail_without_replacing_existing_output(self):
        slide_id = "slide-123e4567-e89b-42d3-a456-426614174000"
        self._write(f'## Slide {{slide-id="{slide_id}"}}\n')
        original_qmd = self.qmd.read_text(encoding="utf-8")
        freeform_pptx.generate(self.output, self.qmd)
        old_bytes = self.output.read_bytes()
        manifest = self.root / "deck.preserved.yaml"
        manifest.write_text(
            f"schema_version: 1\nentries:\n  - slide_id: {slide_id}\n    element_id: item\n"
            "    kind: element\n    reasons: [effect]\n    z_index: 0\n    shape_name: Missing shape\n"
            "    occurrence: 0\n    snapshot: preserved/missing.pptx\n    text: ''\n    origin_uncertain: false\n",
            encoding="utf-8",
        )
        with self.assertRaisesRegex(freeform_pptx.FreeformError, "snapshot is missing"):
            freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(self.output.read_bytes(), old_bytes)
        self.assertEqual(self.qmd.read_text(encoding="utf-8"), original_qmd)

        snapshot = self.root / "preserved" / "broken.pptx"
        snapshot.parent.mkdir(exist_ok=True)
        snapshot.write_bytes(b"not a pptx")
        manifest.write_text(manifest.read_text(encoding="utf-8").replace("preserved/missing.pptx", "preserved/broken.pptx"), encoding="utf-8")
        with self.assertRaises(freeform_pptx.FreeformError):
            freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(self.output.read_bytes(), old_bytes)

    def test_atomic_replace_failure_leaves_previous_output_intact(self):
        self._write("## First\n")
        freeform_pptx.generate(self.output, self.qmd)
        old_bytes = self.output.read_bytes()
        self._write("## Changed\n")
        with patch.object(freeform_pptx.os, "replace", side_effect=OSError("synthetic replace failure")):
            with self.assertRaisesRegex(OSError, "synthetic replace failure"):
                freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(self.output.read_bytes(), old_bytes)
        self.assertFalse(list(self.root.glob(f".{self.output.name}.*.tmp")))

    def test_invalid_preservation_manifest_fails_without_replacing_output(self):
        self._write("## Slide\n")
        freeform_pptx.generate(self.output, self.qmd)
        old_bytes = self.output.read_bytes()
        (self.root / "deck.preserved.yaml").write_text("schema_version: [broken\n", encoding="utf-8")
        with self.assertRaises(freeform_pptx.FreeformError):
            freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(self.output.read_bytes(), old_bytes)

    def test_slide_composition_examples_generate_with_freeform_contract(self):
        from PIL import Image

        guide = (ROOT / "docs" / "SLIDE_COMPOSITION_EXAMPLES.md").read_text(encoding="utf-8")
        examples = re.findall(r"```slide-elements\n(.*?)\n```", guide, re.DOTALL)
        self.assertEqual(len(examples), 9)
        image_dir = self.root / "images"
        image_dir.mkdir()
        Image.new("RGB", (32, 18), "white").save(image_dir / "screenshot.png")
        Image.new("RGB", (32, 18), "white").save(image_dir / "feature.png")
        qmd_body = "\n\n".join(
            f"## Example {index}\n\n::: {{.notes}}\nSample note.\n:::\n\n```slide-elements\n{example}\n```"
            for index, example in enumerate(examples, 1)
        )
        self._write(qmd_body)

        warnings = freeform_pptx.generate(self.output, self.qmd)

        self.assertEqual(warnings, [])
        prs = Presentation(str(self.output))
        self.assertEqual(len(prs.slides), 9)
        self.assertEqual(sum(1 for slide in prs.slides for shape in slide.shapes if shape.shape_type == 13), 2)

    def test_freeform_body_cards_and_default_arrow_reach_pptx_with_template_colors(self):
        self._write(
            "## Slide\n\nA paragraph that must remain visible.\n\n"
            "```slide-elements\n"
            "- id: card\n  type: shape\n  shape: round_rect\n  x: 2\n  y: 5\n"
            "  w: 10\n  h: 4\n  fill: white\n  line_color: outline\n  line_width: 4.5\n"
            "- id: next\n  type: arrow\n  x: 12\n  y: 7\n  w: 4\n  h: 0\n  color: accent\n"
            "```\n"
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        slide = Presentation(str(self.output)).slides[0]
        body = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-body")
        card = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-card")
        arrow = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-next")

        self.assertIn("A paragraph that must remain visible.", body.text)
        self.assertEqual(card.line.color.rgb, RGBColor(0x25, 0x63, 0xEB))
        self.assertEqual(arrow.auto_shape_type, freeform_pptx.MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW)
        self.assertTrue(arrow.name.startswith("mdst-freeform-"))
        adjustment_guides = arrow._element.spPr.prstGeom.xpath("./a:avLst/a:gd")
        self.assertEqual(
            [(guide.get("name"), guide.get("fmla")) for guide in adjustment_guides],
            [("adj1", "val 50000"), ("adj2", "val 50000")],
        )
        self.assertAlmostEqual(arrow.height / freeform_pptx.EMU_PER_CM, 1.2)
        self.assertEqual(arrow.fill.fore_color.rgb, RGBColor(0x25, 0x63, 0xEB))
        self.assertEqual(warnings, [])

    def test_width_pt_alias_sets_shape_line_width_and_unknown_keys_warn(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: outline-card\n  type: shape\n  x: 2\n  y: 4\n  w: 8\n  h: 5\n"
            "  line_width: 3.25\n  width_pt: 4.5\n  mystery: ignored\n"
            "```\n"
        )

        warnings = freeform_pptx.generate(self.output, self.qmd)
        card = next(shape for shape in Presentation(str(self.output)).slides[0].shapes
                    if shape.name == "mdst-freeform-outline-card")

        self.assertAlmostEqual(card.line.width.pt, 3.25)
        self.assertTrue(any("outline-card" in warning and "mystery" in warning and "unknown key" in warning
                            for warning in warnings), warnings)
        self.assertTrue(any("outline-card" in warning and "line_width takes precedence" in warning
                            for warning in warnings), warnings)

    def test_width_pt_alias_is_used_when_line_width_is_absent(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: outline-card\n  type: shape\n  x: 2\n  y: 4\n  w: 8\n  h: 5\n"
            "  width_pt: 4.5\n```\n"
        )

        warnings = freeform_pptx.generate(self.output, self.qmd)
        card = next(shape for shape in Presentation(str(self.output)).slides[0].shapes
                    if shape.name == "mdst-freeform-outline-card")

        self.assertAlmostEqual(card.line.width.pt, 4.5)
        self.assertEqual(warnings, [])

    def test_render_persists_missing_slide_ids_once_without_changing_notes_or_code(self):
        self._write("## First\n\n::: {.notes}\nkeep note\n:::\n\n```text\n## Not a slide\n```\n\n## Second {custom=\"keep\"}\n")
        freeform_pptx.generate(self.output, self.qmd)
        after_first = self.qmd.read_text(encoding="utf-8")
        ids = re.findall(r'slide-id="(slide-[0-9a-f-]{36})"', after_first)
        self.assertEqual(len(ids), 2)
        self.assertIn("::: {.notes}\nkeep note\n:::", after_first)
        self.assertIn("```text\n## Not a slide\n```", after_first)
        self.assertIn('Second {custom="keep" slide-id=', after_first)
        freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(self.qmd.read_text(encoding="utf-8"), after_first)
        prs = Presentation(str(self.output))
        self.assertEqual([slide.name for slide in prs.slides], ids)

    def test_same_element_id_is_valid_on_distinct_slides_and_updates_keep_matching_slide_ids(self):
        old = (
            '## First {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n'
            '```slide-elements\n- id: item\n  type: text\n  text: A\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n\n'
            '## Second {slide-id="slide-223e4567-e89b-42d3-a456-426614174000"}\n'
            '```slide-elements\n- id: item\n  type: text\n  text: B\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n'
        )
        new = '## First\n\nUpdated\n'
        preserved = freeform_pptx.preserve_matching_slide_ids(new, old)
        self.assertIn('slide-id="slide-123e4567-e89b-42d3-a456-426614174000"', preserved)
        self._write(old)
        freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual([slide.name for slide in Presentation(str(self.output)).slides], [
            "slide-123e4567-e89b-42d3-a456-426614174000",
            "slide-223e4567-e89b-42d3-a456-426614174000",
        ])

    def test_update_resubmitted_human_readable_id_keeps_saved_canonical_id(self):
        old = '## Cover {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n'
        new = '## Cover {slide-id="cover"}\n\nUpdated\n\n## New {slide-id="goals"}\n'
        warnings = []
        preserved = freeform_pptx.preserve_matching_slide_ids(new, old, replacement_warnings=warnings)
        self.assertIn('## Cover {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}', preserved)
        self.assertEqual(len(warnings), 1)
        self.assertIn('slide 1 (\'Cover\') slide-id "cover" -> "slide-123e4567-e89b-42d3-a456-426614174000"', warnings[0])
        # No title match: left for prepare-qmd to replace with a warning.
        self.assertIn('## New {slide-id="goals"}', preserved)

    def test_unquoted_slide_id_is_rendered_and_only_actual_attribute_is_replaced(self):
        slide_id = "slide-123e4567-e89b-42d3-a456-426614174000"
        self._write(f'## Cover {{custom="example slide-id=cover" slide-id={slide_id}}}\n')
        slides = freeform_pptx._split_slides(self.qmd.read_text(encoding="utf-8"))
        self.assertEqual(slides[0]["slide_id"], slide_id)
        freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(Presentation(str(self.output)).slides[0].name, slide_id)

        self._write('## Cover {custom="example slide-id=cover" slide-id="cover"}\n')
        warnings = []
        freeform_pptx._persist_missing_slide_ids(
            self.qmd, self.qmd.read_text(encoding="utf-8"), 2, warnings, replace_noncanonical=True)
        saved = self.qmd.read_text(encoding="utf-8")
        replaced = re.search(r'slide-id="(slide-[0-9a-f-]{36})"', saved).group(1)
        self.assertIn('custom="example slide-id=cover"', saved)
        self.assertEqual(saved.count(f'slide-id="{replaced}"'), 1)
        self.assertEqual(warnings, [f'slide 1 (\'Cover\') slide-id "cover" -> "{replaced}"'])
        freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(Presentation(str(self.output)).slides[0].name, replaced)

    def test_mcp_replaces_each_human_id_while_internal_generate_keeps_its_contract(self):
        self._write(
            '## Cover {slide-id="cover"}\n\n'
            'Text {slide-id="not-a-heading-attribute"}\n\n'
            '```markdown\n## Example {slide-id="ignored"}\n```\n'
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(warnings, [])
        self.assertEqual(self.qmd.read_text(encoding="utf-8").count('slide-id="cover"'), 1)
        self._write(
            '## Cover {slide-id="cover"}\n\n'
            'Text {slide-id="not-a-heading-attribute"}\n\n'
            '```markdown\n## Example {slide-id="ignored"}\n```\n\n'
            '## Goals {slide-id="cover"}\n'
        )
        warnings = []
        freeform_pptx._persist_missing_slide_ids(
            self.qmd, self.qmd.read_text(encoding="utf-8"), 2, warnings, replace_noncanonical=True)
        ids = re.findall(r'slide-id="(slide-[0-9a-f-]{36})"', self.qmd.read_text(encoding="utf-8"))
        self.assertEqual(len(ids), 2)
        self.assertEqual(len(set(ids)), 2)
        self.assertEqual(len([warning for warning in warnings if "slide-id \"cover\" ->" in warning]), 2)
        self.assertNotIn("ignored", "\n".join(warnings))

        original = '## A {slide-id="slide-123e4567-e89b-42d3-a456-426614174000" slide-id="cover"}\n'
        self._write(original)
        persisted_before = self.qmd.read_text(encoding="utf-8")
        with self.assertRaisesRegex(freeform_pptx.FreeformError, "duplicate slide-id attributes"):
            freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(self.qmd.read_text(encoding="utf-8"), persisted_before)

    def test_m7_dispatches_explicit_freeform_marker_to_direct_generator(self):
        import m7_generate

        self._write("## Dispatched\n")
        warnings = m7_generate.generate(self.output, self.qmd, ROOT / "mcp" / "templates" / "waves_blue" / "style.css")
        self.assertEqual(warnings, [])
        self.assertEqual(Presentation(str(self.output)).slides[0].shapes.title.text, "Dispatched")

    def test_managed_pipeline_defers_generation_to_single_m7_postprocess_dispatch(self):
        pipeline = (ROOT / "scripts" / "render-current-pipeline.sh").read_text(encoding="utf-8")
        self.assertIn("--print-template", pipeline)
        self.assertIn('cp "$TEMPLATE_PATH" "$CANDIDATE_PPTX"', pipeline)
        self.assertNotIn('freeform_pptx.py" --qmd "$FILE" --output "$CANDIDATE_PPTX"', pipeline)
        self.assertLess(pipeline.index('cp "$TEMPLATE_PATH" "$CANDIDATE_PPTX"'), pipeline.index('scripts/postprocess-pptx.py'))

    def test_devcontainer_repairs_missing_freeform_yaml_dependency_on_start(self):
        import json

        config = json.loads((ROOT / ".devcontainer" / "devcontainer.json").read_text(encoding="utf-8"))
        self.assertEqual(config["postStartCommand"], "bash /work/scripts/ensure-freeform-deps.sh")
        ensure_script = (ROOT / "scripts" / "ensure-freeform-deps.sh").read_text(encoding="utf-8")
        self.assertIn("python3 -c 'import yaml'", ensure_script)
        self.assertIn("python3 -m pip install --no-cache-dir PyYAML", ensure_script)
        self.assertIn("python3 -c 'import yaml;", ensure_script)

    def test_only_configured_slide_level_splits_and_notes_are_preserved(self):
        self._write(
            "# Deck title\n\n## Slide one\n\n### Subheading\n\nBody\n\n"
            "```markdown\n## Heading inside code\n```\n\n"
            "::: {.notes}\n## Notes heading\n### Notes subheading\n:::\n\n"
            "## Slide two\n\nEnd\n"
        )
        freeform_pptx.generate(self.output, self.qmd)
        prs = Presentation(str(self.output))
        self.assertEqual(len(prs.slides), 2)
        self.assertEqual(prs.slides[0].shapes.title.text, "Slide one")
        self.assertIn("### Subheading", next(s.text for s in prs.slides[0].shapes if s.name == "mdst-freeform-body"))
        self.assertIn("## Heading inside code", next(s.text for s in prs.slides[0].shapes if s.name == "mdst-freeform-body"))
        self.assertIn("## Notes heading", prs.slides[0].notes_slide.notes_text_frame.text)
        self.assertIn("### Notes subheading", prs.slides[0].notes_slide.notes_text_frame.text)
        self.assertEqual(prs.slides[1].shapes.title.text, "Slide two")

    def test_line_and_arrow_support_all_endpoint_directions(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: northwest\n  type: line\n  x1: 10\n  y1: 10\n  x2: 3\n  y2: 2\n  color: accent\n  width_pt: 2\n"
            "- id: southwest\n  type: arrow\n  arrow_style: line\n  x: 3\n  y: 2\n  w: -2\n  h: 5\n  color: accent\n  line_width: 2\n"
            "- id: northeast\n  type: line\n  x1: 2\n  y1: 9\n  x2: 8\n  y2: 3\n  color: accent\n  width_pt: 2\n```\n"
        )
        freeform_pptx.generate(self.output, self.qmd)
        shapes = Presentation(str(self.output)).slides[0].shapes
        transforms = {shape.name: shape._element.spPr.xfrm for shape in shapes if shape.name.startswith("mdst-freeform-")}
        by_name = {shape.name: shape for shape in shapes if shape.name.startswith("mdst-freeform-")}
        self.assertEqual(transforms["mdst-freeform-northwest"].get("flipH"), "1")
        self.assertEqual(transforms["mdst-freeform-northwest"].get("flipV"), "1")
        self.assertAlmostEqual(by_name["mdst-freeform-northwest"].left / freeform_pptx.EMU_PER_CM, 3)
        self.assertAlmostEqual(by_name["mdst-freeform-northwest"].top / freeform_pptx.EMU_PER_CM, 2)
        self.assertAlmostEqual(by_name["mdst-freeform-northwest"].width / freeform_pptx.EMU_PER_CM, 7)
        self.assertAlmostEqual(by_name["mdst-freeform-northwest"].height / freeform_pptx.EMU_PER_CM, 8)
        self.assertEqual(transforms["mdst-freeform-southwest"].get("flipH"), "1")
        self.assertIsNone(transforms["mdst-freeform-southwest"].get("flipV"))
        self.assertEqual(by_name["mdst-freeform-southwest"]._element.spPr.ln.find(f"{{{freeform_pptx.NS_A}}}tailEnd").get("type"), "triangle")
        self.assertIsNone(by_name["mdst-freeform-southwest"]._element.spPr.ln.find(f"{{{freeform_pptx.NS_A}}}headEnd"))
        self.assertAlmostEqual(by_name["mdst-freeform-southwest"].left / freeform_pptx.EMU_PER_CM, 1)
        self.assertAlmostEqual(by_name["mdst-freeform-southwest"].top / freeform_pptx.EMU_PER_CM, 2)
        self.assertAlmostEqual(by_name["mdst-freeform-southwest"].width / freeform_pptx.EMU_PER_CM, 2)
        self.assertAlmostEqual(by_name["mdst-freeform-southwest"].height / freeform_pptx.EMU_PER_CM, 5)
        self.assertIsNone(transforms["mdst-freeform-northeast"].get("flipH"))
        self.assertEqual(transforms["mdst-freeform-northeast"].get("flipV"), "1")

    def test_decreasing_explicit_endpoints_validate_actual_segment_bounds(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: inside-reverse\n  type: line\n  x1: 10\n  y1: 10\n  x2: 3\n  y2: 2\n```\n"
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertEqual(warnings, [])

    def test_identical_explicit_line_endpoints_are_rejected(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: point\n  type: line\n  x1: 4\n  y1: 5\n  x2: 4\n  y2: 5\n```\n"
        )
        with self.assertRaisesRegex(freeform_pptx.FreeformError, "must not be identical"):
            freeform_pptx.generate(self.output, self.qmd)

    def test_nonpositive_line_width_and_unknown_color_tokens_are_rejected(self):
        for element, expected in (
            ('- id: line\n  type: line\n  x: 1\n  y: 1\n  w: 2\n  h: 2\n  line_width: 0', "line width"),
            ('- id: infinite-line\n  type: line\n  x: 1\n  y: 1\n  w: 2\n  h: 2\n  line_width: .inf', "line width"),
            ('- id: nan-shape\n  type: shape\n  x: .nan\n  y: 1\n  w: 2\n  h: 2', "numbers in cm"),
            ('- id: bad-color\n  type: shape\n  x: 1\n  y: 1\n  w: 2\n  h: 2\n  fill: neon', "unknown color/style token"),
        ):
            with self.subTest(expected=expected):
                self._write(f"## Slide\n\n```slide-elements\n{element}\n```\n")
                with self.assertRaisesRegex(freeform_pptx.FreeformError, expected):
                    freeform_pptx.generate(self.output, self.qmd)

    def test_shape_requires_positive_width_and_height(self):
        for key, value in (("w", 0), ("w", -1), ("h", 0), ("h", -1)):
            with self.subTest(key=key, value=value):
                self._write(
                    "## Slide\n\n```slide-elements\n"
                    f"- id: invalid-size\n  type: shape\n  x: 1\n  y: 1\n  w: {value if key == 'w' else 2}\n"
                    f"  h: {value if key == 'h' else 2}\n```\n"
                )
                with self.assertRaisesRegex(freeform_pptx.FreeformError, "w/h must be positive"):
                    freeform_pptx.generate(self.output, self.qmd)

    def test_invalid_yaml_multiple_fences_and_missing_fields_are_rejected(self):
        cases = (
            ("```slide-elements\n- id: [broken\n```", "YAML is invalid"),
            (
                "```slide-elements\n- id: first\n  type: text\n  text: one\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n\n"
                "```slide-elements\n- id: second\n  type: text\n  text: two\n  x: 1\n  y: 2\n  w: 2\n  h: 1\n```",
                "only one slide-elements fence",
            ),
            ("```slide-elements\n- type: text\n  text: no id\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```", "needs a non-empty id"),
        )
        for body, expected in cases:
            with self.subTest(expected=expected):
                self._write(f"## Slide\n\n{body}\n")
                with self.assertRaisesRegex(freeform_pptx.FreeformError, expected):
                    freeform_pptx.generate(self.output, self.qmd)

    def test_slide_elements_keep_qmd_back_to_front_order(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: back\n  type: shape\n  x: 1\n  y: 1\n  w: 4\n  h: 3\n  fill: surface\n"
            "- id: front\n  type: text\n  x: 2\n  y: 2\n  w: 2\n  h: 1\n  text: Front\n```\n"
        )
        freeform_pptx.generate(self.output, self.qmd)
        names = [shape.name for shape in Presentation(str(self.output)).slides[0].shapes]
        self.assertLess(names.index("mdst-freeform-back"), names.index("mdst-freeform-front"))

    def test_timeline_and_four_box_fixtures_render(self):
        fixtures = ROOT / "tests" / "fixtures" / "freeform"
        for fixture in (fixtures / "waves-blue-timeline.qmd", fixtures / "waves-blue-four-boxes.qmd"):
            with self.subTest(fixture=fixture.name):
                shutil.copy2(self.template, self.root / "template.pptx")
                work_qmd = self.root / fixture.name
                shutil.copy2(fixture, work_qmd)
                work_qmd.write_text(
                    work_qmd.read_text(encoding="utf-8").replace(
                        "../../../mcp/templates/waves_blue/template.pptx", "template.pptx"
                    ),
                    encoding="utf-8",
                )
                warnings = freeform_pptx.generate(self.output, work_qmd)
                self.assertTrue(self.output.is_file())
                slide = Presentation(str(self.output)).slides[0]
                names = [shape.name for shape in slide.shapes]
                self.assertTrue(any(name.startswith("mdst-freeform-") for name in names))
                if "four-boxes" in fixture.name:
                    self.assertEqual(sum(name.startswith("mdst-freeform-box-") for name in names), 4)
                else:
                    self.assertTrue(any("AIの変遷" in shape.text for shape in slide.shapes if shape.has_text_frame))
                    self.assertTrue(slide.notes_slide.notes_text_frame.text)

    def test_horizontal_image_is_center_cropped_to_frame_without_stretching(self):
        picture, warnings = self._render_image_element((400, 200), (1.2, 1))

        self.assertAlmostEqual(picture.crop_left, picture.crop_right)
        self.assertGreater(picture.crop_left, 0)
        self.assertAlmostEqual(picture.crop_top, 0)
        self.assertAlmostEqual(picture.crop_bottom, 0)
        self._assert_effective_image_ratio_matches_frame(picture)
        self.assertEqual(warnings, [])

    def test_vertical_image_is_center_cropped_to_frame_without_stretching(self):
        picture, warnings = self._render_image_element((200, 400), (1, 1.2))

        self.assertAlmostEqual(picture.crop_top, picture.crop_bottom)
        self.assertGreater(picture.crop_top, 0)
        self.assertAlmostEqual(picture.crop_left, 0)
        self.assertAlmostEqual(picture.crop_right, 0)
        self._assert_effective_image_ratio_matches_frame(picture)
        self.assertEqual(warnings, [])

    def test_image_is_not_kept_when_crop_dimensions_are_unavailable(self):
        from PIL import Image

        image_dir = self.root / "images"
        image_dir.mkdir(exist_ok=True)
        Image.new("RGB", (400, 200), "white").save(image_dir / "photo.png")
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: photo\n  type: image\n  src: photo.png\n  x: 1\n  y: 1\n  w: 1.2\n  h: 1\n"
            "```\n"
        )

        with patch.object(freeform_pptx, "_crop_picture_to_frame", side_effect=ValueError("dimensions unavailable")):
            warnings = freeform_pptx.generate(self.output, self.qmd)

        presentation = Presentation(str(self.output))
        pictures = [shape for shape in presentation.slides[0].shapes if shape.shape_type == 13]
        self.assertEqual(pictures, [])
        self.assertTrue(any("aspect ratio could not be preserved" in warning for warning in warnings))

    def test_matching_image_and_frame_ratios_need_no_crop(self):
        picture, warnings = self._render_image_element((400, 200), (8, 4))

        self.assertAlmostEqual(picture.crop_left, 0, places=6)
        self.assertAlmostEqual(picture.crop_right, 0, places=6)
        self.assertAlmostEqual(picture.crop_top, 0, places=6)
        self.assertAlmostEqual(picture.crop_bottom, 0, places=6)
        self._assert_effective_image_ratio_matches_frame(picture)
        self.assertEqual(warnings, [])

    def test_jpeg_and_images_prefixed_src_are_embedded(self):
        from PIL import Image

        image_dir = self.root / "images"
        image_dir.mkdir(exist_ok=True)
        Image.new("RGB", (400, 200), "blue").save(image_dir / "photo.jpg", format="JPEG")
        for source in ("photo.jpg", "images/photo.jpg"):
            with self.subTest(source=source):
                self._write(
                    "## Slide\n\n```slide-elements\n"
                    f"- id: photo\n  type: image\n  src: {source}\n  x: 1\n  y: 1\n  w: 4\n  h: 3\n````\n".replace("````", "```")
                )
                warnings = freeform_pptx.generate(self.output, self.qmd)
                pictures = [shape for shape in Presentation(str(self.output)).slides[0].shapes if shape.shape_type == 13]
                self.assertEqual(len(pictures), 1)
                self.assertEqual(pictures[0].image.ext, "jpg")
                self.assertEqual(warnings, [])

    def test_missing_png_escaped_image_and_unreadable_png_warn(self):
        (self.root / "images").mkdir(exist_ok=True)
        (self.root / "images" / "unreadable.png").write_bytes(b"not a PNG")
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: missing\n  type: image\n  src: absent.png\n  x: 1\n  y: 1\n  w: 4\n  h: 3\n"
            "- id: escaped\n  type: image\n  src: ../outside.png\n  x: 2\n  y: 1\n  w: 4\n  h: 3\n"
            "- id: unreadable\n  type: image\n  src: unreadable.png\n  x: 3\n  y: 1\n  w: 4\n  h: 3\n```\n"
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertTrue(any("missing" in warning and "PNG" in warning for warning in warnings))
        self.assertTrue(any("escapes" in warning for warning in warnings))
        self.assertTrue(any("could not be embedded" in warning and "unreadable.png" in warning for warning in warnings))

    def test_template_info_exposes_arrow_contract(self):
        info = freeform_pptx.template_info("waves_blue", self.template)
        self.assertIn("arrow", info["slide_elements"]["types"])
        self.assertEqual(info["slide_elements"]["arrow"], {
            "default_style": "block",
            "default_thickness_cm": 1.2,
            "line_style": "explicit opt-in via arrow_style: line",
        })

    def test_duplicate_element_id_is_rejected(self):
        self._write('## Slide\n\n```slide-elements\n- id: dup\n  type: text\n  text: one\n  x: 1\n  y: 1\n  w: 4\n  h: 1\n- id: dup\n  type: text\n  text: two\n  x: 1\n  y: 3\n  w: 4\n  h: 1\n```\n')
        with self.assertRaisesRegex(freeform_pptx.FreeformError, "duplicate element id"):
            freeform_pptx.generate(self.output, self.qmd)

    def test_out_of_bounds_geometry_warns(self):
        self._write(
            '## Slide\n\n```slide-elements\n'
            '- id: overflow\n  type: shape\n  x: 32\n  y: 17\n  w: 4\n  h: 4\n'
            '- id: endpoint-overflow\n  type: line\n  x1: 3\n  y1: 3\n  x2: 35\n  y2: 3\n```\n'
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertTrue(any("extends beyond" in warning for warning in warnings))
        self.assertTrue(any("endpoint-overflow" in warning for warning in warnings))

    def test_default_block_arrow_validates_rotated_right_and_bottom_bounds(self):
        self._write(
            "## Slide\n\n```slide-elements\n"
            "- id: edge-arrow\n  type: arrow\n  x: 32\n  y: 18.9\n  w: 1\n  h: 0\n"
            "```\n"
        )
        warnings = freeform_pptx.generate(self.output, self.qmd)
        self.assertTrue(any("edge-arrow" in warning and "slide bounds" in warning for warning in warnings))


if __name__ == "__main__":
    unittest.main()
