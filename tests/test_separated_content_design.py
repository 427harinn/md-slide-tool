from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation

from scripts.separated_content_design import SeparationError, _natural_text_height, compose


ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "mcp" / "templates" / "company_blue" / "template.pptx"


class SeparatedContentDesignTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        shutil.copy2(TEMPLATE, self.root / "template.pptx")
        self.qmd = self.root / "deck.qmd"
        self.design = self.root / "deck.design.yaml"
        self.output = self.root / "deck.pptx"

    def tearDown(self):
        self.temp.cleanup()

    def _qmd(self, body: str):
        self.qmd.write_text(
            "---\ntitle: 試作\nreference-doc: template.pptx\ntemplate-id: company_blue\n---\n\n" + body,
            encoding="utf-8",
        )

    def _design(self, slides):
        import yaml

        self.design.write_text(yaml.safe_dump({"slides": slides}, allow_unicode=True, sort_keys=False), encoding="utf-8")

    def _one_block_design(self, block_id="card", **block):
        value = {"x": 2, "y": 2, "width": 9, "height": 5, "shape": "round_rect", "fill": "white",
                 "line_color": "#0066FF", "line_width": 4.5, **block}
        self._design([{"slide_id": "slide-one", "blocks": {block_id: value}, "elements": []}])

    def test_card_splits_heading_and_body_and_renders_role_styles(self):
        self._qmd('## 忘れ物を防ぐ {slide-id="slide-one"}\n\n::: {#card}\n### 忘れ物 **重要**\n出発前に **必要品を確認** する。\n:::\n\n::: {.notes}\n口頭で具体例を補足する。\n:::\n')
        self._one_block_design("card", styles={"heading": {"font_size": 22, "bold": True, "color": "#0066FF"},
                                                "body": {"font_size": 18, "color": "#000000"}})
        result = compose(self.qmd, self.design, self.output)
        self.assertTrue(self.output.is_file())
        self.assertTrue(any("partial inline strong in heading" in warning for warning in result.warnings))
        self.assertFalse(any("partial inline strong was flattened" in warning for warning in result.warnings))
        prs = Presentation(str(self.output))
        slide = prs.slides[0]
        boxes = {shape.name: shape for shape in slide.shapes if shape.name.startswith("mdst-freeform-")}
        self.assertIn("忘れ物を防ぐ", [shape.text for shape in slide.shapes if shape.has_text_frame])
        self.assertEqual(boxes["mdst-freeform-card-frame"].text, "")
        heading = boxes["mdst-freeform-card-heading"]
        self.assertEqual(heading.text, "忘れ物 重要")
        body = next(shape for name, shape in boxes.items() if "card-body" in name)
        self.assertEqual(body.text, "出発前に 必要品を確認 する。")
        self.assertEqual(body.text_frame.paragraphs[0].runs[0].font.color.rgb, (0, 0, 0))
        self.assertIn("口頭で具体例", slide.notes_slide.notes_text_frame.text)
        self.assertEqual(heading.left, boxes["mdst-freeform-card-frame"].left + int(0.45 * 360000))

    def test_whole_line_strong_uses_strong_style(self):
        self._qmd('## 強調 {slide-id="slide-one"}\n\n::: {#card}\n### 持ち物\n**必要品を確認**\n通常の説明\n:::\n')
        self._one_block_design("card", styles={"body": {"font_size": 18, "color": "#000000"},
                                                "strong": {"color": "#0066FF", "bold": True}})
        result = compose(self.qmd, self.design, self.output)
        slide = Presentation(str(self.output)).slides[0]
        strong = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-card-body-1")
        normal = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-card-body-2")
        self.assertEqual(strong.text, "必要品を確認")
        self.assertEqual(strong.text_frame.paragraphs[0].runs[0].font.color.rgb, (0, 102, 255))
        self.assertTrue(strong.text_frame.paragraphs[0].runs[0].font.bold)
        self.assertEqual(normal.text_frame.paragraphs[0].runs[0].font.color.rgb, (0, 0, 0))
        self.assertEqual(result.warnings, [])

    def test_dash_bullets_render_with_existing_bullet_mark_and_inline_strong(self):
        self._qmd('## 持ち物 {slide-id="slide-one"}\n\n::: {#card}\n### 確認項目\n- **財布** を入れる\n- 予約情報を確認\n:::\n')
        self._one_block_design("card")
        compose(self.qmd, self.design, self.output)
        slide = Presentation(str(self.output)).slides[0]
        first = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-card-body-1")
        second = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-card-body-2")
        self.assertEqual(first.text, "財布 を入れる")
        self.assertEqual(second.text, "予約情報を確認")
        self.assertEqual(first.text_frame.paragraphs[0]._p.pPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}buChar").get("char"), "•")
        self.assertTrue(first.text_frame.paragraphs[0].runs[0].font.bold)
        self.assertFalse(first.text_frame.paragraphs[0].runs[1].font.bold)
        self.assertEqual(second.text_frame.paragraphs[0]._p.pPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}buChar").get("char"), "•")

    def test_multiple_headings_after_first_become_body_text_without_markers(self):
        self._qmd('## 複数見出し {slide-id="slide-one"}\n\n::: {#card}\n### 最初\n### 二つ目\n説明\n:::\n')
        self._one_block_design("card")
        compose(self.qmd, self.design, self.output)
        labels = [shape.text for shape in Presentation(str(self.output)).slides[0].shapes if shape.has_text_frame]
        self.assertIn("最初", labels)
        self.assertIn("二つ目", labels)
        self.assertNotIn("### 二つ目", labels)

    def test_no_shape_and_width_aliases_make_text_block(self):
        self._qmd('## 表紙 {slide-id="slide-one"}\n\n::: {#subtitle}\n旅行の準備を進めます。\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"subtitle": {"x": 2, "y": 3, "w": 8, "h": 2}}, "elements": []}])
        compose(self.qmd, self.design, self.output)
        slide = Presentation(str(self.output)).slides[0]
        self.assertTrue(any(shape.name == "mdst-freeform-subtitle-body-1" and shape.text == "旅行の準備を進めます。" for shape in slide.shapes))
        self.assertFalse(any(shape.name == "mdst-freeform-subtitle-frame" for shape in slide.shapes))

    def test_text_rows_use_natural_heights_and_leave_space_below(self):
        self._qmd('## 説明 {slide-id="slide-one"}\n\n::: {#point}\n### 要点\n短い説明\nもう一つ\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"point": {
            "x": 2, "y": 3, "width": 10, "height": 8,
            "styles": {"heading": {"font_size": 24}, "body": {"font_size": 18}},
        }}, "elements": []}])
        compose(self.qmd, self.design, self.output)
        slide = Presentation(str(self.output)).slides[0]
        heading = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-point-heading")
        first = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-point-body-1")
        second = next(shape for shape in slide.shapes if shape.name == "mdst-freeform-point-body-2")
        self.assertAlmostEqual(heading.height / 360000, 24 * 2.54 / 72 * 1.25 + 0.254, places=2)
        self.assertAlmostEqual(first.height / 360000, 18 * 2.54 / 72 * 1.25 + 0.254, places=2)
        self.assertLessEqual(abs(second.top - (first.top + first.height)), 1)
        self.assertGreater(3 + 8 - (second.top + second.height) / 360000, 4.5)

    def test_short_block_warns_when_text_exceeds_available_height(self):
        self._qmd('## 短い枠 {slide-id="slide-one"}\n\n::: {#point}\n### 要点\n説明その一\n説明その二\n説明その三\n説明その四\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"point": {
            "x": 2, "y": 3, "width": 4, "height": 3.5,
            "styles": {"heading": {"font_size": 24}, "body": {"font_size": 18}},
        }}, "elements": []}])
        result = compose(self.qmd, self.design, self.output)
        self.assertTrue(self.output.is_file())
        self.assertTrue(any(warning == "text may overflow its assigned box" for warning in result.warnings))
        detail = next(item for item in result.warning_details if item["code"] == "text_overflow_risk")
        self.assertEqual((detail["page"], detail["slide_id"]), (1, "slide-one"))

    def test_overflowing_heading_never_overlaps_body_rows(self):
        self._qmd('## Slide {slide-id="slide-one"}\n\n::: {#point}\n### A heading that is too tall\nBody remains present\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"point": {
            "x": 2, "y": 3, "width": 4, "height": 0.8,
            "styles": {"heading": {"font_size": 28}, "body": {"font_size": 18}},
        }}, "elements": []}])
        result = compose(self.qmd, self.design, self.output)
        shapes = Presentation(str(self.output)).slides[0].shapes
        heading = next(shape for shape in shapes if shape.name == "mdst-freeform-point-heading")
        body = next(shape for shape in shapes if shape.name == "mdst-freeform-point-body-1")
        self.assertGreater(heading.top + heading.height, int((3 + 0.8 - 0.254) * 360000))
        self.assertGreaterEqual(body.top + 1, heading.top + heading.height)
        self.assertTrue(any(item["element_id"] == "point-heading" for item in result.warning_details))
        self.assertTrue(any(item["element_id"] == "point-body-1" for item in result.warning_details))

    def test_long_japanese_text_estimates_more_wrapped_lines_than_latin(self):
        style = {"font_size": 18}
        latin_height = _natural_text_height("A" * 30, 10, style)
        japanese_height = _natural_text_height("あ" * 30, 10, style)

        self.assertGreater(japanese_height, latin_height)
        one_line_height = 18 * 2.54 / 72 * 1.25
        self.assertAlmostEqual(japanese_height / one_line_height, 3 + 0.254 / one_line_height)

    def test_long_japanese_text_warns_instead_of_blocking_render(self):
        self._qmd('## 説明 {slide-id="slide-one"}\n\n::: {#point}\nとても長い和文の説明文です。文字が多いので狭い枠では複数行に折り返します。\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"point": {
            "x": 2, "y": 3, "width": 4, "height": 2,
            "styles": {"body": {"font_size": 18}},
        }}, "elements": []}])

        result = compose(self.qmd, self.design, self.output)
        self.assertTrue(self.output.is_file())
        self.assertTrue(any(item["code"] == "text_overflow_risk" and item["element_id"] == "point-body-1"
                            for item in result.warning_details))

    def test_normal_japanese_text_fits_wide_block(self):
        self._qmd('## 説明 {slide-id="slide-one"}\n\n::: {#point}\n旅行の準備を進めます。\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"point": {
            "x": 2, "y": 3, "width": 10, "height": 2,
            "styles": {"body": {"font_size": 18}},
        }}, "elements": []}])

        compose(self.qmd, self.design, self.output)

        body = next(shape for shape in Presentation(str(self.output)).slides[0].shapes
                    if shape.name == "mdst-freeform-point-body-1")
        self.assertAlmostEqual(body.height / 360000, 18 * 2.54 / 72 * 1.25 + 0.254, places=2)

    def test_slide_level_elements_render_line_and_image_with_explanation(self):
        from PIL import Image

        image_path = self.root / "example.png"
        Image.new("RGB", (20, 10), "blue").save(image_path)
        (self.root / "images").mkdir()
        shutil.copy2(image_path, self.root / "images" / image_path.name)
        self._qmd('## 手順 {slide-id="slide-one"}\n\n::: {#explanation}\n操作画面の説明\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {"explanation": {"x": 15, "y": 3, "w": 8, "h": 3}}, "elements": [
            {"id": "subject-image", "type": "image", "src": "images/example.png", "x": 2, "y": 3, "w": 10, "h": 5},
            {"id": "next", "type": "arrow", "x": 12, "y": 4, "w": 2, "h": 0, "color": "accent"},
        ]}])
        compose(self.qmd, self.design, self.output)
        slide = Presentation(str(self.output)).slides[0]
        self.assertTrue(any(shape.shape_type == 13 for shape in slide.shapes))
        self.assertTrue(any(shape.name == "mdst-freeform-next" for shape in slide.shapes))
        self.assertTrue(any(shape.text == "操作画面の説明" for shape in slide.shapes if shape.has_text_frame))

    def test_design_reference_to_missing_qmd_block_is_rejected(self):
        self._qmd('## A {slide-id="slide-one"}\n\n::: {#present}\n本文\n:::\n')
        self._one_block_design("missing")
        with self.assertRaisesRegex(SeparationError, "slide-one, block missing: design references"):
            compose(self.qmd, self.design, self.output)

    def test_unassigned_qmd_block_is_rejected(self):
        self._qmd('## A {slide-id="slide-one"}\n\n::: {#unassigned}\n本文\n:::\n')
        self._design([{"slide_id": "slide-one", "blocks": {}, "elements": []}])
        with self.assertRaisesRegex(SeparationError, "slide-one, block unassigned: QMD block has no design assignment"):
            compose(self.qmd, self.design, self.output)

    def test_duplicate_qmd_block_id_is_rejected(self):
        self._qmd('## A {slide-id="slide-one"}\n\n::: {#same}\na\n:::\n\n::: {#same}\nb\n:::\n')
        self._one_block_design("same")
        with self.assertRaisesRegex(SeparationError, "slide-one, block same: duplicate QMD block id"):
            compose(self.qmd, self.design, self.output)

    def test_duplicate_design_block_id_is_rejected(self):
        self._qmd('## A {slide-id="slide-one"}\n\n::: {#same}\na\n:::\n')
        self._one_block_design("same")
        self.design.write_text("slides:\n- slide_id: slide-one\n  blocks:\n    same: {}\n    same: {}\n", encoding="utf-8")
        with self.assertRaisesRegex(SeparationError, "slide slide-one, block same: duplicate design block id"):
            compose(self.qmd, self.design, self.output)

    def test_duplicate_style_key_is_not_reported_as_duplicate_block_id(self):
        self._qmd('## A {slide-id="slide-one"}\n\n::: {#same}\na\n:::\n')
        self.design.write_text(
            "slides:\n- slide_id: slide-one\n  blocks:\n    same:\n      styles:\n        body:\n          font_size: 18\n          font_size: 19\n",
            encoding="utf-8",
        )
        with self.assertRaisesRegex(SeparationError, "slide slide-one: design YAML has duplicate key 'font_size'") as caught:
            compose(self.qmd, self.design, self.output)
        self.assertNotIn("duplicate design block id", str(caught.exception))

    def test_visible_text_outside_block_is_rejected(self):
        self._qmd('## A {slide-id="slide-one"}\n\n未割当の段落\n\n::: {#card}\n本文\n:::\n')
        self._one_block_design("card")
        with self.assertRaisesRegex(SeparationError, "slide slide-one: visible text outside a content block"):
            compose(self.qmd, self.design, self.output)

    def test_slide_id_mismatch_is_rejected(self):
        self._qmd('## A {slide-id="slide-one"}\n\n::: {#card}\n本文\n:::\n')
        self._design([{"slide_id": "slide-other", "blocks": {"card": {"x": 1, "y": 1, "w": 2, "h": 2}}}])
        with self.assertRaisesRegex(SeparationError, "slide_id mismatch: QMD slide slide-one"):
            compose(self.qmd, self.design, self.output)


if __name__ == "__main__":
    unittest.main()
