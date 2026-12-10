import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.dml.color import MSO_THEME_COLOR
from pptx.dml.color import RGBColor
from pptx.util import Cm


ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import m7_generate

POSTPROCESS_PATH = SCRIPTS / "postprocess-pptx.py"
_spec = importlib.util.spec_from_file_location("postprocess_pptx_m7_tests", POSTPROCESS_PATH)
postprocess = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(postprocess)


class M7CoverTests(unittest.TestCase):
    def test_title_and_subtitle_fill_empty_title_slide_placeholders(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[0])
            title = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
            subtitle = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) == 4)
            title.text = ""
            subtitle.text = ""
            presentation.save(str(pptx_path))
            qmd_path.write_text("---\ntitle: Document title\nsubtitle: Document subtitle\n---\n", encoding="utf-8")

            with patch("m6_generate.generate", side_effect=AssertionError("M7 must not invoke M6 generation")):
                warnings = m7_generate.generate(pptx_path, qmd_path, root / "style.css")

            rendered = Presentation(str(pptx_path))
            title = next(shape for shape in rendered.slides[0].shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
            subtitle = next(shape for shape in rendered.slides[0].shapes if shape.is_placeholder and int(shape.placeholder_format.type) == 4)
        self.assertEqual(title.text, "Document title")
        self.assertEqual(subtitle.text, "Document subtitle")
        title_run = title.text_frame.paragraphs[0].runs[0]
        self.assertEqual(title_run.font.color.theme_color, MSO_THEME_COLOR.DARK_1)
        self.assertEqual(warnings, [])

    def test_existing_cover_title_is_not_recolored(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[0])
        title = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
        title.text = "Existing title"
        title_run = title.text_frame.paragraphs[0].runs[0]
        title_run.font.color.theme_color = MSO_THEME_COLOR.BACKGROUND_1
        rgb_run = title.text_frame.paragraphs[0].add_run()
        rgb_run.text = " RGB"
        rgb_run.font.color.rgb = RGBColor(12, 34, 56)

        warnings = m7_generate.ensure_cover_title(presentation, "Replacement", "Subtitle")

        self.assertEqual(title.text, "Existing title RGB")
        self.assertEqual(title_run.font.color.theme_color, MSO_THEME_COLOR.BACKGROUND_1)
        self.assertEqual(rgb_run.font.color.rgb, RGBColor(12, 34, 56))
        self.assertEqual(warnings, [])

    def test_existing_cover_title_without_explicit_run_color_gets_dark_1(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[0])
            title = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
            title.text = "Pandoc supplied title"
            title_run = title.text_frame.paragraphs[0].runs[0]
            self.assertIsNone(title_run.font.color.type)
            presentation.save(str(pptx_path))
            qmd_path.write_text("---\ntitle: Replacement\nsubtitle: Subtitle\n---\n", encoding="utf-8")

            warnings = m7_generate.generate(pptx_path, qmd_path, root / "style.css")
            rendered = Presentation(str(pptx_path))
            title = next(shape for shape in rendered.slides[0].shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
            title_run = title.text_frame.paragraphs[0].runs[0]

        self.assertEqual(title.text, "Pandoc supplied title")
        self.assertEqual(title_run.font.color.theme_color, MSO_THEME_COLOR.DARK_1)
        self.assertEqual(warnings, [])

    def test_existing_cover_text_is_preserved_and_missing_source_warns(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[0])
        title = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
        subtitle = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) == 4)
        title.text = "Existing title"
        subtitle.text = ""

        warnings = m7_generate.ensure_cover_title(presentation, None, None)

        self.assertEqual(title.text, "Existing title")
        self.assertTrue(any("サブタイトルを取得できず" in warning for warning in warnings))

    def test_missing_title_slide_classification_always_warns(self):
        presentation = Presentation()
        presentation.slides.add_slide(presentation.slide_layouts[6])

        warnings = m7_generate.ensure_cover_title(presentation, None, None)

        self.assertTrue(any("Title Slide レイアウトを特定できず" in warning for warning in warnings))

    def test_title_layout_without_slide_title_placeholder_warns(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[0])
        title = next(shape for shape in slide.shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
        title._element.getparent().remove(title._element)

        warnings = m7_generate.ensure_cover_title(presentation, "Title", "Subtitle")

        self.assertTrue(any("表紙タイトルプレースホルダーがありません" in warning for warning in warnings))


class M7ImagePlacementTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.image_path = self.root / "wide.png"
        Image.new("RGB", (160, 80), "blue").save(self.image_path)

    def tearDown(self):
        self.temp.cleanup()

    def test_unsaved_image_uses_default_area_and_preserves_ratio(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        image = {
            "resolved_path": self.image_path,
            "raw_path": "wide.png",
            "slide_id": "slide-1",
            "element_id": "image-1",
            "caption": "",
        }

        layout = postprocess.add_default_images_to_slide(presentation, slide, [image], False)[0]

        self.assertEqual(layout["x"], int(Cm(2.0)))
        self.assertEqual(layout["y"], int(Cm(3.8)))
        self.assertLessEqual(layout["width"], int(Cm(29.6)))
        self.assertLessEqual(layout["height"], int(Cm(13.0)))
        self.assertAlmostEqual(layout["width"] / layout["height"], 2.0, places=2)

    def test_body_text_caps_default_image_width_at_half_area(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.shapes.add_textbox(Cm(2), Cm(3.8), Cm(8), Cm(2)).text = "Body text"
        image = {
            "resolved_path": self.image_path,
            "raw_path": "wide.png",
            "slide_id": "slide-1",
            "element_id": "image-1",
            "caption": "",
        }

        layout = postprocess.add_default_images_to_slide(presentation, slide, [image], postprocess.has_body_text(slide))[0]

        self.assertLessEqual(layout["width"], int(Cm(14.8)))

    def test_existing_assets_geometry_is_retained(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        saved = {
            "slideId": "slide-1", "elementId": "image-1", "type": "image",
            "x": int(Cm(8)), "y": int(Cm(6)), "width": int(Cm(4)), "height": int(Cm(2)),
        }
        slide_info = {"slide_id": "slide-1", "images": [{"path": "wide.png", "element_id": "image-1"}]}

        layout = postprocess.add_images_to_slide(
            presentation, slide, slide_info, self.root,
            {("slide-1", "image-1"): saved}, is_m3_assets=True,
        )[0]

        self.assertEqual((layout["x"], layout["y"], layout["width"], layout["height"]),
                         (saved["x"], saved["y"], saved["width"], saved["height"]))

    def test_missing_geometry_uses_default_when_other_image_has_saved_geometry(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        saved = {
            "slideId": "slide-1", "elementId": "image-known", "type": "image",
            "x": int(Cm(8)), "y": int(Cm(6)), "width": int(Cm(4)), "height": int(Cm(2)),
        }
        slide_info = {"slide_id": "slide-1", "images": [
            {"path": "wide.png", "element_id": "image-known"},
            {"path": "wide.png", "element_id": "image-default"},
        ]}

        layouts = postprocess.add_images_to_slide(
            presentation, slide, slide_info, self.root,
            {("slide-1", "image-known"): saved}, is_m3_assets=True,
        )

        known, default = layouts
        self.assertEqual((known["x"], known["y"], known["width"], known["height"]),
                         (saved["x"], saved["y"], saved["width"], saved["height"]))
        self.assertEqual((default["x"], default["y"]), (int(Cm(2)), int(Cm(3.8))))

    def test_degenerate_saved_geometry_uses_default_area(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        # Reproduce assets recorded by an earlier render: a 0.03 cm point past
        # the right edge. It is present in assets but is not usable geometry.
        saved = {
            "slideId": "slide-1", "elementId": "image-1", "type": "image",
            "x": 12265152, "y": int(Cm(1.85)), "width": 9525, "height": 9525,
        }
        slide_info = {"slide_id": "slide-1", "images": [
            {"path": "wide.png", "element_id": "image-1"},
        ]}

        layout = postprocess.add_images_to_slide(
            presentation, slide, slide_info, self.root,
            {("slide-1", "image-1"): saved}, is_m3_assets=True,
        )[0]

        self.assertEqual((layout["x"], layout["y"]), (int(Cm(2)), int(Cm(3.8))))
        self.assertLessEqual(layout["width"], int(Cm(29.6)))
        self.assertLessEqual(layout["height"], int(Cm(13.0)))
        self.assertAlmostEqual(layout["width"] / layout["height"], 2.0, places=2)


class M7WarningTests(unittest.TestCase):
    def test_missing_qmd_image_warns_without_failing_postprocess(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            images_json = root / ".deck.images.json"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[0])
            slide.name = "slide-1"
            presentation.save(str(pptx_path))
            qmd_path.write_text("---\ntitle: Title\nsubtitle: Subtitle\n---\n", encoding="utf-8")
            images_json.write_text(json.dumps([{
                "slide_id": "slide-1", "title": "", "images": [{"path": "missing.png", "element_id": "image-1"}]
            }]), encoding="utf-8")

            with patch("m6_generate.generate", side_effect=AssertionError("M7 must not invoke M6 generation")), patch("sys.argv", [
                "postprocess-pptx.py", "--pptx", str(pptx_path), "--images-json", str(images_json), "--qmd", str(qmd_path)
            ]), patch("builtins.print") as mocked_print:
                exit_code = postprocess.main()
            output = "\n".join(str(call.args[0]) for call in mocked_print.call_args_list)

            rendered = Presentation(str(pptx_path))
            title = next(shape for shape in rendered.slides[0].shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
        self.assertEqual(exit_code, 0)
        self.assertIn("M7-WARNING: ", output)
        self.assertIn("missing.png", output)
        self.assertEqual(title.text, "Title")


if __name__ == "__main__":
    unittest.main()
