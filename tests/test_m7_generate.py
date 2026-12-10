import importlib.util
from copy import deepcopy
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
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Pt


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


class M7BlockRenderingTests(unittest.TestCase):
    def setUp(self):
        self.presentation = Presentation()
        self.slide = self.presentation.slides.add_slide(self.presentation.slide_layouts[6])
        self.accent = RGBColor(20, 80, 140)

    @staticmethod
    def cards(shapes):
        return [shape for shape in shapes if shape.shape_type == 1 and shape.auto_shape_type == 5]

    def test_flowv_geometry_and_arrow(self):
        block = {"kind": "flowv", "content": [f"- L{i} | body {i}" for i in range(5)]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 2)
        cards = [s for s in shapes if s.shape_type == 1 and s.width == int(Cm(29.6))]
        arrows = [s for s in shapes if s.shape_type == 1 and s.width == int(Cm(2.0))]
        self.assertEqual(len(cards), 5)
        self.assertEqual((cards[0].left, cards[0].width, cards[0].height), (int(Cm(2)), int(Cm(29.6)), int(Cm(2.2))))
        self.assertEqual(cards[0].fill.fore_color.rgb, RGBColor(255, 255, 255))
        self.assertEqual(cards[0].line.color.rgb, self.accent)
        self.assertEqual(cards[0].line.width, Pt(2.25))
        self.assertAlmostEqual(cards[0].adjustments[0], 0.08, places=2)
        self.assertEqual(len(arrows), 4)
        self.assertEqual((arrows[0].left, arrows[0].width, arrows[0].height), (int(Cm(15.8)), int(Cm(2.0)), int(Cm(.5))))
        label_run = shapes[1].text_frame.paragraphs[0].runs[0]
        self.assertEqual((label_run.text, label_run.font.size.pt, label_run.font.bold), ("L0  ", 20, True))
        self.assertEqual(warnings, [])

    def test_flowv_one_item_is_centered_without_an_arrow(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide, {"kind": "flowv", "content": ["- One | body"]}, self.accent, warnings, 2
        )
        cards = [shape for shape in shapes if shape.shape_type == 1 and shape.width == int(Cm(29.6))]
        self.assertEqual(len(cards), 1)
        self.assertAlmostEqual(cards[0].top / 360000, 9.2, places=3)
        self.assertEqual(cards[0].height, int(Cm(2.2)))
        self.assertEqual(len([shape for shape in shapes if shape.shape_type == 1
                              and shape.auto_shape_type == MSO_SHAPE.DOWN_ARROW]), 0)
        self.assertEqual(warnings, [])

    def test_flowv_six_items_use_fixed_gap_and_preserve_all_cards(self):
        block = {"kind": "flowv", "content": [f"- L{i} | body" for i in range(6)]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 2)
        cards = [s for s in shapes if s.shape_type == 1 and s.width == int(Cm(29.6))]
        arrows = [s for s in shapes if s.shape_type == 1 and s.auto_shape_type == MSO_SHAPE.DOWN_ARROW]
        self.assertEqual(len(cards), 6)
        self.assertEqual(cards[0].height, int(Cm(1.75)))
        self.assertEqual(len(arrows), 5)
        self.assertTrue(all(arrow.height == int(Cm(.5)) and arrow.width == int(Cm(2.0)) for arrow in arrows))
        self.assertLessEqual(cards[-1].top + cards[-1].height, int(Cm(16.8)))
        self.assertFalse(any("カード高さが下限" in warning for warning in warnings))

    def test_flowv_warns_below_minimum_card_height_without_dropping_content(self):
        block = {"kind": "flowv", "content": [f"- L{i} | body" for i in range(8)]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 2)
        cards = [shape for shape in shapes if shape.shape_type == 1 and shape.width == int(Cm(29.6))]
        self.assertEqual(len(cards), 8)
        self.assertAlmostEqual(cards[0].height / 360000, (13.0 - .5 * 7) / 8, places=3)
        self.assertTrue(any("カード高さが下限を下回ります" in warning for warning in warnings))

    def test_flowv_27_and_30_items_clamp_card_height_warn_and_keep_all_shapes(self):
        for count in (27, 30):
            with self.subTest(count=count):
                block = {"kind": "flowv", "content": [f"- L{i} | body {i}" for i in range(count)]}
                warnings = []
                shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 2)
                cards = [shape for shape in shapes if shape.shape_type == 1 and shape.width == int(Cm(29.6))]
                text_boxes = [shape for shape in shapes if getattr(shape, "has_text_frame", False)
                              and shape.text.strip()]
                arrows = [shape for shape in shapes if shape.shape_type == 1
                          and shape.auto_shape_type == MSO_SHAPE.DOWN_ARROW]
                self.assertEqual(len(cards), count)
                self.assertEqual(len(text_boxes), count)
                self.assertEqual(len(arrows), count - 1)
                self.assertTrue(all(card.height == int(Cm(0.25)) for card in cards))
                self.assertTrue(all(f"L{i}  body {i}" in box.text for i, box in enumerate(text_boxes)))
                self.assertTrue(any("カード高さが下限を下回ります" in warning for warning in warnings))

    def test_flowh_three_item_geometry_and_arrow(self):
        block = {"kind": "flowh", "content": ["- A | a", "- B | b", "- C | c"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.height == int(Cm(7.2))]
        arrows = [s for s in shapes if s.shape_type == 1 and s.auto_shape_type == MSO_SHAPE.RIGHT_ARROW]
        self.assertEqual(len(cards), 3)
        self.assertEqual((cards[0].left, cards[0].width, cards[0].height),
                         (int(Cm(2)), int(Cm((29.6 - 2.4) / 3)), int(Cm(7.2))))
        self.assertAlmostEqual(cards[0].top / 360000, 6.7, places=3)
        self.assertAlmostEqual(arrows[0].left / 360000, cards[0].left / 360000 + cards[0].width / 360000 + .1, places=3)
        self.assertAlmostEqual(arrows[0].top / 360000, 9.4, places=3)
        self.assertEqual((arrows[0].width, arrows[0].height), (int(Cm(1.0)), int(Cm(1.8))))

    def test_flowh_non_three_count_evenly_divides_width(self):
        block = {"kind": "flowh", "content": ["- A | a", "- B | b"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.height == int(Cm(7.2))]
        self.assertEqual(cards[0].width, int(Cm((29.6 - 1.2) / 2)))
        self.assertAlmostEqual(cards[1].left / 360000, 2 + (29.6 - 1.2) / 2 + 1.2, places=3)

    def test_grid_two_columns_four_items_geometry(self):
        block = {"kind": "grid", "attrs": {"cols": "2"}, "content": [f"- K{i} | V{i}" for i in range(4)]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.width == int(Cm(14.05))]
        self.assertEqual(len(cards), 4)
        self.assertEqual((cards[0].left, cards[0].top, cards[0].width, cards[0].height),
                         (int(Cm(2)), int(Cm(3.8)), int(Cm(14.05)), int(Cm(5.9))))
        self.assertEqual(cards[1].left - cards[0].left, int(Cm(15.55)))
        self.assertEqual(cards[2].top - cards[0].top, int(Cm(7.1)))
        self.assertEqual(m7_generate._lighten(self.accent), RGBColor(236, 241, 246))
        text_box = next(shape for shape in shapes if getattr(shape, "has_text_frame", False) and shape.text.startswith("K0"))
        self.assertEqual(text_box.text_frame.paragraphs[0].alignment, PP_ALIGN.CENTER)
        self.assertEqual(text_box.text_frame.paragraphs[1].alignment, PP_ALIGN.CENTER)

    def test_grid_defaults_to_two_columns(self):
        block = {"kind": "grid", "content": [f"- K{i} | V{i}" for i in range(4)]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.width == int(Cm(14.05))]
        self.assertEqual(len(cards), 4)

    def test_cols3h_geometry(self):
        block = {"kind": "cols3h", "content": ["- A | alpha", "- B | beta", "- C | gamma"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.height == int(Cm(9.0))]
        self.assertEqual(len(cards), 3)
        self.assertEqual((cards[0].left, cards[0].top, cards[0].width, cards[0].height),
                         (int(Cm(2)), int(Cm(5.8)), int(Cm(9.3)), int(Cm(9))))
        self.assertEqual(cards[2].left, int(Cm(22.3)))

    def test_cols3v_geometry_without_cards_or_rules(self):
        block = {"kind": "cols3v", "content": ["- Label | Body"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        self.assertEqual(len(shapes), 2)
        self.assertEqual((shapes[0].left, shapes[0].top, shapes[0].width, shapes[0].height),
                         (int(Cm(2)), int(Cm(4.25)), int(Cm(7.8)), int(Cm(12.1))))
        self.assertEqual((shapes[1].left, shapes[1].width), (int(Cm(9.8)), int(Cm(21.2))))
        self.assertEqual(shapes[0].text_frame.paragraphs[0].runs[0].font.size.pt, 20)
        self.assertEqual(shapes[1].text_frame.paragraphs[0].runs[0].font.size.pt, 17)
        self.assertEqual(shapes[0].text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)
        self.assertEqual(shapes[1].text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)

    def test_cols3v_four_and_five_rows_are_centered_and_do_not_overlap(self):
        for count, expected_pitch, expected_height in ((4, 3.25, 2.35), (5, 2.6, 2.0)):
            slide = self.presentation.slides.add_slide(self.presentation.slide_layouts[6])
            block = {"kind": "cols3v", "content": [f"- L{i} | B{i}" for i in range(count)]}
            warnings = []
            shapes = m7_generate._draw_block(slide, block, self.accent, warnings, 1)
            self.assertEqual(len(shapes), count * 2)
            for row in range(count):
                left, right = shapes[row * 2:row * 2 + 2]
                expected_y = 3.8 + row * expected_pitch + (expected_pitch - expected_height) / 2
                self.assertAlmostEqual(left.top / 360000, expected_y, places=3)
                self.assertAlmostEqual(left.height / 360000, expected_height, places=3)
                self.assertEqual(left.text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)
                self.assertEqual(right.text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)
                for shape in (left, right):
                    self.assertGreaterEqual(shape.top, int(Cm(3.8)))
                    self.assertLessEqual(shape.top + shape.height, int(Cm(16.8)))
            # Exclude containment (the two text frames are adjacent, never overlapping).
            for index, first in enumerate(shapes):
                for second in shapes[index + 1:]:
                    self.assertFalse(
                        first.left < second.left + second.width
                        and first.left + first.width > second.left
                        and first.top < second.top + second.height
                        and first.top + first.height > second.top
                    )
            self.assertFalse(warnings)

    def test_compare_geometry_and_bullet_content(self):
        block = {"kind": "compare", "content": ["### Paper", "- Low cost", "### Digital", "- Easy search"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 3)
        headers = [s for s in shapes if s.height == int(Cm(1.1))]
        text = [s.text for s in shapes if getattr(s, "has_text_frame", False)]
        self.assertEqual(len(headers), 2)
        self.assertEqual((headers[0].left, headers[0].top, headers[0].width, headers[0].height),
                         (int(Cm(2)), int(Cm(3.8)), int(Cm(14.05)), int(Cm(1.1))))
        self.assertIn("• Low cost", text)
        self.assertIn("• Easy search", text)
        header_text = next(s for s in shapes if getattr(s, "has_text_frame", False) and s.text == "Paper")
        header_run = header_text.text_frame.paragraphs[0].runs[0]
        self.assertEqual((header_run.font.size.pt, header_run.font.bold, header_run.font.color.rgb),
                         (20, True, RGBColor(255, 255, 255)))

    def test_compare_short_bullets_do_not_warn_and_large_content_does(self):
        short = {"kind": "compare", "content": [
            "### Left", "- first item ten", "- second item", "- third item",
            "### Right", "- first item ten", "- second item", "- third item",
        ]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, short, self.accent, warnings, 3)
        self.assertFalse(any("compare" in warning and "超える見込み" in warning for warning in warnings))
        content_boxes = [shape for shape in shapes if getattr(shape, "has_text_frame", False)
                         and shape.text.startswith("• first item ten")]
        self.assertEqual(len(content_boxes), 2)
        self.assertTrue(all(shape.top >= int(Cm(3.8)) and shape.top + shape.height <= int(Cm(16.8))
                            for shape in content_boxes))

        long_bullets = ["- " + ("長い内容" * 16) for _ in range(80)]
        overflow = {"kind": "compare", "content": ["### Left", *long_bullets, "### Right", "- B"]}
        warnings = []
        m7_generate._draw_block(self.slide, overflow, self.accent, warnings, 3)
        self.assertTrue(any("compare" in warning and "カード内テキスト" in warning for warning in warnings))

    def test_band_fixed_bottom_geometry(self):
        block = {"kind": "band", "content": ["Conclusion"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        band = shapes[0]
        self.assertEqual((band.left, band.top, band.width, band.height),
                         (int(Cm(2)), int(Cm(15.2)), int(Cm(29.6)), int(Cm(1.6))))

    def test_master_band_color_and_theme_fallback(self):
        master = self.presentation.slide_masters[0]
        band = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(0), Cm(0), Cm(30), Cm(.4))
        band.fill.solid(); band.fill.fore_color.rgb = self.accent
        master._element.spTree.insert_element_before(deepcopy(band._element), "p:extLst")
        self.assertEqual(m7_generate._accent_color(self.presentation), self.accent)
        with patch.object(m7_generate, "_theme_rgb", return_value=RGBColor(40, 90, 150)):
            self.assertEqual(m7_generate._accent_color(Presentation()), RGBColor(40, 90, 150))

    def test_master_band_theme_accent_two_is_read_before_accent_one(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        master = presentation.slide_masters[0]
        for existing in master.shapes:
            if existing.height and existing.width / existing.height >= 5:
                existing.fill.background()
        band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(0), Cm(0), Cm(30), Cm(.4))
        band.fill.solid()
        band.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_2
        master._element.spTree.insert_element_before(deepcopy(band._element), "p:extLst")
        expected = m7_generate._theme_rgb(presentation, "accent2")
        self.assertIsNotNone(expected)
        self.assertNotEqual(expected, m7_generate._theme_rgb(presentation, "accent1"))
        self.assertEqual(m7_generate._accent_color(presentation), expected)

    def test_parser_ignores_retained_unknown_div_and_only_selects_prepare_removed_blocks(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            qmd = root / "deck.qmd"
            style = root / "style.css"
            style.write_text("frame { margin-left: 0cm; }\nflowv.bar { w: 1cm; h: 1cm; }\n", encoding="utf-8")
            qmd.write_text("## One\n::: {.future}\n- left to Pandoc\n:::\n::: {.flowv}\n- A | B\n:::\n", encoding="utf-8")
            blocks = m7_generate._parse_qmd_blocks(qmd, style)
        self.assertEqual([block["kind"] for block in blocks], ["flowv"])

    def test_generate_reports_sparse_and_overlapping_band_content(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            style_path = root / "style.css"
            style_path.write_text(
                "frame { margin-left: 0cm; }\nflowv.bar { w: 1cm; h: 1cm; }\nband.band { w: 1cm; h: 1cm; }\n",
                encoding="utf-8",
            )
            qmd_path.write_text(
                "## One\n::: {.flowv}\n" + "\n".join(f"- L{i} | B{i}" for i in range(5))
                + "\n:::\n::: {.band}\nConclusion\n:::\n",
                encoding="utf-8",
            )
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
        self.assertTrue(any("M7-WARNING" not in warning and "スライド1・band" in warning and "重なります" in warning for warning in warnings))

    def test_image_free_sparse_content_emits_density_warning(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            style_path = root / "style.css"
            style_path.write_text("frame { margin-left: 0cm; }\nflowv.bar { w: 1cm; h: 1cm; }\n", encoding="utf-8")
            qmd_path.write_text("## One\n::: {.flowv}\n- A | B\n:::\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
        self.assertTrue(any("本文エリアの40%未満" in warning and "この空白は画像スロットの配置候補です" in warning
                            for warning in warnings))

    def test_sparse_warning_is_suppressed_when_slide_has_image(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            image = root / "tiny.png"
            Image.new("RGB", (4, 4), "red").save(image)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            style_path = root / "style.css"
            style_path.write_text("frame { margin-left: 0cm; }\nflowv.bar { w: 1cm; h: 1cm; }\n", encoding="utf-8")
            qmd_path.write_text("## One\n::: {.flowv}\n- A | B\n:::\n", encoding="utf-8")
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            slide.shapes.add_picture(str(image), Cm(2), Cm(3.8), width=Cm(1), height=Cm(1))
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
        self.assertFalse(any("40%未満" in warning for warning in warnings))

    def test_density_warnings_cover_card_text_and_out_of_area_content(self):
        warnings = []
        long_text = "内容" * 160
        m7_generate._draw_block(
            self.slide, {"kind": "flowv", "content": [f"- Label | {long_text}"]}, self.accent, warnings, 6
        )
        self.assertTrue(any("flowv" in warning and "カード内テキスト" in warning for warning in warnings))
        warnings.clear()
        m7_generate._draw_block(
            self.slide, {"kind": "cols3v", "content": [f"- L{i} | B{i}" for i in range(8)]}, self.accent, warnings, 7
        )
        self.assertTrue(any("スライド7・cols3v" in warning and "本文エリアを超過" in warning for warning in warnings))

    def test_unknown_class_payload_fallback_preserves_paragraph_and_list_with_warning(self):
        block = {"kind": "future-block", "content": ["A paragraph", "- A bullet", "- Another bullet"]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 4)
        self.assertEqual([s.text_frame.text for s in shapes], ["A paragraph", "• A bullet", "• Another bullet"])
        self.assertTrue(any("future-block" in warning and "フォールバック" in warning for warning in warnings))

    def test_malformed_known_block_payload_uses_fallback_and_warns(self):
        block = {"kind": "compare", "content": ["A paragraph", "- A bullet"]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 5)
        self.assertEqual([s.text_frame.text for s in shapes], ["A paragraph", "• A bullet"])
        self.assertTrue(any("compare" in warning and "フォールバック" in warning for warning in warnings))

    def test_compare_introductory_paragraph_falls_back_without_losing_content(self):
        block = {"kind": "compare", "content": ["Intro", "### Left", "- A", "### Right", "- B"]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 5)
        self.assertEqual([shape.text_frame.text for shape in shapes], ["Intro", "### Left", "• A", "### Right", "• B"])
        self.assertTrue(any("compare" in warning and "フォールバック" in warning for warning in warnings))

    def test_compare_long_bullets_emit_density_warning(self):
        long_bullets = "\n".join(f"- {'内容' * 120}" for _ in range(45))
        block = {"kind": "compare", "content": ["### Left", *long_bullets.splitlines(), "### Right", "- B"]}
        warnings = []
        m7_generate._draw_block(self.slide, block, self.accent, warnings, 6)
        self.assertTrue(any("compare" in warning and "カード内テキスト" in warning for warning in warnings))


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
