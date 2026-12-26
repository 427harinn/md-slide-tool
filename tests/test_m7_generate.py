from copy import deepcopy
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
import m6_style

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


class M7NormalPatternDispatchTests(unittest.TestCase):
    def test_company_blue_flowh_card_image_is_rendered(self):
        style_path = ROOT / "mcp" / "templates" / "company_blue" / "style.css"
        style = m6_style.parse_style(style_path.read_text(encoding="utf-8"))
        self.assertTrue(m6_style.part_is_usable(style, "flowh"))

        with tempfile.TemporaryDirectory() as temp:
            deck_dir = Path(temp)
            (deck_dir / "images").mkdir()
            Image.new("RGB", (120, 80), "navy").save(deck_dir / "images" / "sample-sea.png")
            qmd_path = deck_dir / "deck.qmd"
            qmd_path.write_text(
                "## イメージ\n"
                "::: {.flowh variant=cards}\n"
                "- 海 | サンプル画像です | img:images/sample-sea.png 海のサンプル画像\n"
                "- 説明 | カード画像の確認です\n"
                "- 次 | 手動で動かしてみる\n"
                ":::\n"
                "::: {.flowh}\n"
                "- Plain | M6-part card still renders\n"
                "- Another | second card\n"
                ":::\n",
                encoding="utf-8",
            )
            pptx_path = deck_dir / "deck.pptx"
            presentation = Presentation()
            presentation.slide_width = Cm(33.87)
            presentation.slide_height = Cm(19.05)
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(pptx_path)

            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
            rendered = Presentation(pptx_path)
            pictures = [shape for shape in rendered.slides[0].shapes if shape.shape_type == 13]

        self.assertEqual(len(pictures), 1)
        self.assertTrue(any(shape.has_text_frame and "M6-part card still renders" in shape.text
                            for shape in rendered.slides[0].shapes))
        self.assertFalse(any("sample-sea.png" in warning or "画像" in warning for warning in warnings))

    def test_plain_pipe_flowh_uses_style_driven_cards_text_and_block_arrows(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            template = ROOT / "mcp" / "templates" / "waves_blue" / "template.pptx"
            style = ROOT / "mcp" / "templates" / "waves_blue" / "style.css"
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            import shutil
            shutil.copy2(template, pptx_path)
            qmd_path.write_text(
                "---\ntitle: Test\n---\n\n## Steps\n\n"
                "::: {.flowh}\n知る | 生成AIが得意な作業\n"
                "試す | 条件を添えて頼む\n確かめる | 内容を確認する\n:::\n",
                encoding="utf-8",
            )

            warnings = m7_generate.generate(pptx_path, qmd_path, style)
            slide = Presentation(str(pptx_path)).slides[1]
            generated = [shape for shape in slide.shapes if shape.name.startswith("ms6:flowh:")]
            cards = [shape for shape in generated if shape.name.endswith(":card")]
            arrows = [shape for shape in generated if shape.name.endswith(":arrow")]
            body_text = " ".join(shape.text for shape in generated if shape.has_text_frame)

        self.assertEqual(len(cards), 3)
        self.assertEqual(len(arrows), 2)
        self.assertTrue(all(shape.auto_shape_type == MSO_SHAPE.RIGHT_ARROW for shape in arrows))
        self.assertTrue(all(shape.fill.fore_color.rgb == RGBColor(0x25, 0x63, 0xEB) for shape in arrows))
        self.assertTrue(all(shape.line.color.rgb == RGBColor(0x25, 0x63, 0xEB) for shape in cards))
        self.assertIn("知る", body_text)
        self.assertIn("確かめる", body_text)
        self.assertFalse(any("フォールバック" in warning for warning in warnings))


class M7BlockRenderingTests(unittest.TestCase):
    def setUp(self):
        self.presentation = Presentation()
        self.slide = self.presentation.slides.add_slide(self.presentation.slide_layouts[6])
        self.accent = RGBColor(20, 80, 140)

    def test_deck_image_resolution_accepts_both_src_forms_and_jpeg(self):
        with tempfile.TemporaryDirectory() as temporary:
            deck = Path(temporary)
            images = deck / "images"
            images.mkdir()
            photo = images / "photo.jpeg"
            Image.new("RGB", (20, 10), "blue").save(photo, format="JPEG")
            self.assertEqual(m7_generate._find_deck_image(deck, "photo.jpeg"), photo.resolve())
            self.assertEqual(m7_generate._find_deck_image(deck, "images/photo.jpeg"), photo.resolve())
            self.assertIsNone(m7_generate._find_deck_image(deck, "../photo.jpeg"))
            self.assertIsNone(m7_generate._find_deck_image(deck, "images/photo.svg"))

    def test_jpeg_card_image_renders_from_images_prefixed_source(self):
        with tempfile.TemporaryDirectory() as temporary:
            deck = Path(temporary)
            (deck / "images").mkdir()
            Image.new("RGB", (40, 20), "green").save(deck / "images" / "photo.jpg", format="JPEG")
            warnings = []
            shapes = m7_generate._draw_block(
                self.slide,
                {"kind": "flowh", "attrs": {"variant": "cards", "size": "fill"},
                 "content": ["- A | body | img:images/photo.jpg Caption", "- B | other"]},
                self.accent, warnings, 1, deck_dir=deck,
            )
            pictures = [shape for shape in shapes if shape.shape_type == 13]
            self.assertEqual(len(pictures), 1)
            self.assertEqual(pictures[0].image.ext, "jpg")
            self.assertEqual(warnings, [])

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
        self.assertEqual((arrows[0].left, arrows[0].width), (int(Cm(15.8)), int(Cm(2.0))))
        self.assertAlmostEqual(arrows[0].height / 360000, .9, places=3)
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
        self.assertAlmostEqual(cards[0].top / 360000, 8.6, places=3)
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
        self.assertAlmostEqual(cards[0].height / 360000, (14.6 - .5 * 5) / 6, places=3)
        self.assertEqual(len(arrows), 5)
        self.assertTrue(all(arrow.height == int(Cm(.5)) and arrow.width == int(Cm(2.0)) for arrow in arrows))
        self.assertLessEqual(cards[-1].top + cards[-1].height, int(Cm(17.0)))
        self.assertFalse(any("カード高さが下限" in warning for warning in warnings))

    def test_flowv_warns_below_minimum_card_height_without_dropping_content(self):
        block = {"kind": "flowv", "content": [f"- L{i} | body" for i in range(8)]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 2)
        cards = [shape for shape in shapes if shape.shape_type == 1 and shape.width == int(Cm(29.6))]
        self.assertEqual(len(cards), 8)
        self.assertAlmostEqual(cards[0].height / 360000, (14.6 - .5 * 7) / 8, places=3)
        self.assertFalse(any("カード高さが下限を下回ります" in warning for warning in warnings))
        crowded = {"kind": "flowv", "content": [f"- L{i} | body" for i in range(12)]}
        warnings = []
        crowded_shapes = m7_generate._draw_block(self.slide, crowded, self.accent, warnings, 2)
        self.assertEqual(len([shape for shape in crowded_shapes if shape.width == int(Cm(29.6))]), 12)
        self.assertTrue(any("カード高さが下限を下回ります" in warning and "variant=text" in warning
                            for warning in warnings))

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
        block = {"kind": "flowh", "attrs": {"size": "fill"}, "content": ["- A | a", "- B | b", "- C | c"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.height == int(Cm(7.2))]
        arrows = [s for s in shapes if s.shape_type == 1 and s.auto_shape_type == MSO_SHAPE.RIGHT_ARROW]
        self.assertEqual(len(cards), 3)
        self.assertEqual((cards[0].left, cards[0].width, cards[0].height),
                         (int(Cm(2)), int(Cm((29.6 - 2.4) / 3)), int(Cm(7.2))))
        self.assertAlmostEqual(cards[0].top / 360000, 6.1, places=3)
        self.assertAlmostEqual(arrows[0].left / 360000, cards[0].left / 360000 + cards[0].width / 360000 + .1, places=3)
        self.assertAlmostEqual(arrows[0].top / 360000, 8.8, places=3)
        self.assertEqual((arrows[0].width, arrows[0].height), (int(Cm(1.0)), int(Cm(1.8))))

    def test_flowh_non_three_count_evenly_divides_width(self):
        block = {"kind": "flowh", "attrs": {"size": "fill"}, "content": ["- A | a", "- B | b"]}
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
                         (int(Cm(2)), int(Cm(2.4)), int(Cm(14.05)), int(Cm(5.9))))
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
        block = {"kind": "cols3h", "attrs": {"size": "fill"}, "content": ["- A | alpha", "- B | beta", "- C | gamma"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        cards = [s for s in shapes if s.shape_type == 1 and s.height == int(Cm(9.0))]
        self.assertEqual(len(cards), 3)
        self.assertEqual((cards[0].left, cards[0].width, cards[0].height),
                         (int(Cm(2)), int(Cm(9.3)), int(Cm(9))))
        self.assertAlmostEqual(cards[0].top / 360000, 5.2, places=3)
        self.assertEqual(cards[2].left, int(Cm(22.3)))

    def test_cols3v_geometry_without_cards_or_rules(self):
        block = {"kind": "cols3v", "content": ["- Label | Body"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        self.assertEqual(len(shapes), 2)
        self.assertEqual((shapes[0].left, shapes[0].top, shapes[0].width, shapes[0].height),
                         (int(Cm(2)), int(Cm(2.85)), int(Cm(7.8)), int(Cm(13.7))))
        self.assertEqual((shapes[1].left, shapes[1].width), (int(Cm(9.8)), int(Cm(21.2))))
        self.assertEqual(shapes[0].text_frame.paragraphs[0].runs[0].font.size.pt, 20)
        self.assertEqual(shapes[1].text_frame.paragraphs[0].runs[0].font.size.pt, 17)
        self.assertEqual(shapes[0].text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)
        self.assertEqual(shapes[1].text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)

    def test_cols3v_four_and_five_rows_are_centered_and_do_not_overlap(self):
        for count, expected_pitch, expected_height in ((4, 3.65, 2.75), (5, 2.92, 2.02)):
            slide = self.presentation.slides.add_slide(self.presentation.slide_layouts[6])
            block = {"kind": "cols3v", "content": [f"- L{i} | B{i}" for i in range(count)]}
            warnings = []
            shapes = m7_generate._draw_block(slide, block, self.accent, warnings, 1)
            self.assertEqual(len(shapes), count * 2)
            for row in range(count):
                left, right = shapes[row * 2:row * 2 + 2]
                expected_y = 2.4 + row * expected_pitch + (expected_pitch - expected_height) / 2
                self.assertAlmostEqual(left.top / 360000, expected_y, places=3)
                self.assertAlmostEqual(left.height / 360000, expected_height, places=3)
                self.assertEqual(left.text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)
                self.assertEqual(right.text_frame.vertical_anchor, MSO_ANCHOR.MIDDLE)
                for shape in (left, right):
                    self.assertGreaterEqual(shape.top, int(Cm(2.4)))
                    self.assertLessEqual(shape.top + shape.height, int(Cm(17.0)))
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
                         (int(Cm(2)), int(Cm(2.4)), int(Cm(14.05)), int(Cm(1.1))))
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
        self.assertTrue(all(shape.top >= int(Cm(2.4)) and shape.top + shape.height <= int(Cm(17.0))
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
                         (int(Cm(2)), int(Cm(15.4)), int(Cm(29.6)), int(Cm(1.6))))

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

    def test_sparse_warning_is_not_suppressed_by_existing_pptx_image(self):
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
            slide.shapes.add_picture(str(image), Cm(2), Cm(2.4), width=Cm(1), height=Cm(1))
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
        self.assertTrue(any("40%" in warning for warning in warnings))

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

    def test_flowv_text_has_one_textbox_no_cards_or_shape_arrows(self):
        block = {"kind": "flowv", "attrs": {"variant": "text"},
                 "content": ["- First | Alpha", "- Second | Beta"]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 1)
        self.assertEqual(len(shapes), 1)
        self.assertTrue(shapes[0].has_text_frame)
        self.assertEqual(shapes[0].text_frame.text, "First\nAlpha\n↓\nSecond\nBeta")
        self.assertEqual(shapes[0].left, int(Cm(m7_generate.BODY_X)))
        self.assertEqual(shapes[0].width, int(Cm(m7_generate.BODY_W)))
        self.assertFalse(any(shape.shape_type == 1 for shape in shapes))
        label = shapes[0].text_frame.paragraphs[0].runs[0]
        self.assertEqual((label.font.bold, label.font.color.rgb), (True, self.accent))
        self.assertEqual(warnings, [])

    def test_flowv_text_separator_override_and_empty_separator(self):
        for sep, expected in (("::", "A\none\n::\nB\ntwo"), ("", "A\none\nB\ntwo")):
            with self.subTest(sep=sep):
                block = {"kind": "flowv", "attrs": {"variant": "text", "sep": sep},
                         "content": ["- A | one", "- B | two"]}
                shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
                self.assertEqual(shapes[0].text_frame.text, expected)

    def test_flowh_text_uses_plain_columns_and_text_separators(self):
        for sep, expected_count, expected_sep in (("→", 5, "→"), ("Next", 5, "Next"), ("", 3, None)):
            with self.subTest(sep=sep):
                block = {"kind": "flowh", "attrs": {"variant": "text", "sep": sep},
                         "content": ["- A | alpha", "- B | beta", "- C | gamma"]}
                shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
                self.assertEqual(len(shapes), expected_count)
                self.assertFalse(any(shape.shape_type == 1 for shape in shapes))
                separators = [shape for shape in shapes if shape.text_frame.text == expected_sep] if expected_sep else []
                self.assertEqual(len(separators), 2 if expected_sep else 0)
                item_shapes = shapes[::2] if sep else shapes
                self.assertEqual([shape.text_frame.text for shape in item_shapes],
                                 ["A\nalpha", "B\nbeta", "C\ngamma"])
                self.assertTrue(all(shape.top == shapes[0].top and shape.height == shapes[0].height
                                    for shape in shapes))

    def test_unknown_variant_warns_and_uses_cards(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide, {"kind": "flowh", "attrs": {"variant": "poster"}, "content": ["- A | short"]},
            self.accent, warnings, 1,
        )
        self.assertTrue(any("variant=poster" in warning for warning in warnings))
        self.assertTrue(any(shape.shape_type == 1 for shape in shapes))

    def test_variant_text_on_other_block_warns_and_keeps_normal_drawing(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide, {"kind": "cols3h", "attrs": {"variant": "text", "size": "fill"},
                         "content": ["- A | alpha", "- B | beta", "- C | gamma"]},
            self.accent, warnings, 1,
        )
        self.assertTrue(any("variant=text は flowv / flowh のみ" in warning for warning in warnings))
        self.assertTrue(any(shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
                            for shape in shapes))

    def test_size_auto_clamps_and_centers_flowh_cards(self):
        short = {"kind": "flowh", "attrs": {"size": "auto"}, "content": ["- A | brief", "- B | brief"]}
        shapes = m7_generate._draw_block(self.slide, short, self.accent, [], 1)
        cards = [shape for shape in shapes if shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
        self.assertEqual(len(cards), 2)
        self.assertGreaterEqual(cards[0].height, int(Cm(3.4)))
        self.assertLess(cards[0].height, int(Cm(7.2)))
        self.assertAlmostEqual(cards[0].top / 360000,
                               m7_generate.BODY_Y + (m7_generate.BODY_H - cards[0].height / 360000) / 2, places=3)
        long = {"kind": "flowh", "attrs": {"size": "auto"}, "content": ["- A | " + "長文" * 150, "- B | brief"]}
        long_shapes = m7_generate._draw_block(self.slide, long, self.accent, [], 1)
        long_cards = [shape for shape in long_shapes if shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
        self.assertEqual(long_cards[0].height, int(Cm(7.2)))

    def test_size_auto_uses_rendered_font_for_body_only_items(self):
        flowh = {"kind": "flowh", "attrs": {"size": "auto"}, "content": ["- " + "body text " * 25, "- brief"]}
        flowh_shapes = m7_generate._draw_block(self.slide, flowh, self.accent, [], 1)
        flowh_card = next(shape for shape in flowh_shapes if shape.shape_type == 1
                          and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE)
        flowh_width = (m7_generate.BODY_W - 1.2) / 2 - .3
        expected_flowh = min(7.2, max(3.4,
            m7_generate._estimate_text_height("body text " * 25, flowh_width, 20) + .24))
        self.assertAlmostEqual(flowh_card.height / 360000, expected_flowh, places=3)

        cols3h = {"kind": "cols3h", "attrs": {"size": "auto"},
                  "content": ["- " + "body text " * 22, "- brief", "- brief"]}
        cols_shapes = m7_generate._draw_block(self.slide, cols3h, self.accent, [], 1)
        cols_card = next(shape for shape in cols_shapes if shape.shape_type == 1
                         and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE)
        expected_cols = min(9.0, max(4.2,
            m7_generate._estimate_text_height("body text " * 22, 9.3 - .4, 22) + .3))
        self.assertAlmostEqual(cols_card.height / 360000, expected_cols, places=3)

    def test_text_variants_warn_when_estimate_exceeds_body_area(self):
        for kind, content in (
            ("flowv", ["- A | " + "長文" * 1000, "- B | short"]),
            ("flowh", ["- A | " + "長文" * 1000, "- B | short"]),
        ):
            with self.subTest(kind=kind):
                warnings = []
                m7_generate._draw_block(
                    self.slide, {"kind": kind, "attrs": {"variant": "text"}, "content": content},
                    self.accent, warnings, 1,
                )
                self.assertTrue(any("文字フローが本文エリアを超える見込み" in warning for warning in warnings))

    def test_size_auto_clamps_and_fill_preserves_cols3h_height(self):
        short = {"kind": "cols3h", "attrs": {"size": "auto"},
                 "content": ["- A | brief", "- B | brief", "- C | brief"]}
        shapes = m7_generate._draw_block(self.slide, short, self.accent, [], 1)
        cards = [shape for shape in shapes if shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
        self.assertTrue(all(int(Cm(4.2)) <= card.height < int(Cm(9.0)) for card in cards))
        long = {"kind": "cols3h", "attrs": {"size": "auto"},
                "content": ["- A | " + "長文" * 200, "- B | brief", "- C | brief"]}
        long_shapes = m7_generate._draw_block(self.slide, long, self.accent, [], 1)
        long_cards = [shape for shape in long_shapes if shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
        self.assertTrue(all(card.height == int(Cm(9.0)) for card in long_cards))
        fill = {"kind": "cols3h", "attrs": {"size": "fill"}, "content": ["- A | brief", "- B | brief", "- C | brief"]}
        fill_shapes = m7_generate._draw_block(self.slide, fill, self.accent, [], 1)
        fill_cards = [shape for shape in fill_shapes if shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
        self.assertTrue(all(card.height == int(Cm(9.0)) for card in fill_cards))

    def test_size_defaults_to_fill_for_flowh_and_cols3h(self):
        cases = (
            ("flowh", ["- A | brief", "- B | brief"], 7.2),
            ("cols3h", ["- A | brief", "- B | brief", "- C | brief"], 9.0),
        )
        for kind, content, expected_height in cases:
            with self.subTest(kind=kind):
                shapes = m7_generate._draw_block(
                    self.slide, {"kind": kind, "content": content}, self.accent, [], 1,
                )
                cards = [shape for shape in shapes if shape.shape_type == 1
                         and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
                self.assertTrue(cards)
                self.assertTrue(all(card.height == int(Cm(expected_height)) for card in cards))

    def test_unsupported_size_warns_and_is_ignored(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide, {"kind": "grid", "attrs": {"size": "fill"}, "content": ["- A | brief"]},
            self.accent, warnings, 1,
        )
        self.assertTrue(any("size は flowh / cols3h のみ" in warning for warning in warnings))
        self.assertTrue(any(shape.shape_type == 1 for shape in shapes))

    def test_slot_geometry_and_label(self):
        block = {"kind": "slot", "attrs": {"name": "diagram.png", "x": "4.5", "y": "5", "w": "8", "h": "6"},
                 "content": ["System overview", "For the opening section"]}
        shapes = m7_generate._draw_block(self.slide, block, self.accent, [], 1)
        slot, label = shapes
        self.assertEqual((slot.left, slot.top, slot.width, slot.height),
                         (int(Cm(4.5)), int(Cm(5)), int(Cm(8)), int(Cm(6))))
        self.assertEqual(slot.line.width, Pt(2.25))
        self.assertEqual(slot.line.color.rgb, self.accent)
        self.assertEqual(label.text_frame.paragraphs[0].text, "画像スロット：diagram.png")
        self.assertEqual(label.text_frame.paragraphs[1].text, "System overview")
        self.assertEqual(label.text_frame.paragraphs[2].text, "For the opening section")
        self.assertTrue(label.text_frame.paragraphs[0].runs[0].font.bold)

    def test_slot_missing_attributes_falls_back_with_content_and_warning(self):
        block = {"kind": "slot", "attrs": {"x": "nope", "y": "1", "w": "2", "h": "3"},
                 "content": ["Keep this description"]}
        warnings = []
        shapes = m7_generate._draw_block(self.slide, block, self.accent, warnings, 1)
        self.assertEqual([shape.text_frame.text for shape in shapes], ["Keep this description"])
        self.assertFalse(any(shape.shape_type == 1 for shape in shapes))
        self.assertTrue(any("数値の x/y/w/h" in warning for warning in warnings))

    def test_slot_without_name_falls_back_and_preserves_description(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide, {"kind": "slot", "attrs": {"x": "1", "y": "2", "w": "3", "h": "4"},
                         "content": ["Missing name must not lose this text"]},
            self.accent, warnings, 1,
        )
        self.assertEqual(shapes[0].text_frame.text, "Missing name must not lose this text")
        self.assertTrue(any("name と数値" in warning for warning in warnings))

    def test_slot_is_parsed_without_style_and_slot_overlap_and_bounds_warn(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            qmd = root / "deck.qmd"
            style = root / "style.css"
            qmd.write_text(
                "## One\n::: {.slot name=\"a.png\" x=\"30\" y=\"16\" w=\"5\" h=\"4\"}\nA\n:::\n"
                "::: {.slot name=\"b.png\" x=\"31\" y=\"16.5\" w=\"2\" h=\"2\"}\nB\n:::\n",
                encoding="utf-8",
            )
            blocks = m7_generate._parse_qmd_blocks(qmd, style)
            pptx = root / "deck.pptx"
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx))
            warnings = m7_generate.generate(pptx, qmd, style)
        self.assertEqual([block["kind"] for block in blocks], ["slot", "slot"])
        self.assertTrue(any("スライド範囲" in warning for warning in warnings))
        self.assertTrue(any("slot が slot の図形と重なります" in warning for warning in warnings))

    def test_slot_src_embeds_deck_relative_image_and_keeps_geometry(self):
        from PIL import Image

        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            image_dir = root / "images"
            image_dir.mkdir()
            Image.new("RGB", (400, 200), "red").save(image_dir / "project.png")
            warnings = []
            shapes = m7_generate._draw_block(
                self.slide,
                {"kind": "slot", "attrs": {"name": "project.png", "src": "images/project.png",
                                             "x": "2", "y": "3", "w": "4", "h": "4"}},
                self.accent, warnings, 1, deck_dir=root,
            )

        self.assertEqual(len(shapes), 1)
        picture = shapes[0]
        self.assertEqual(picture.shape_type, 13)
        self.assertEqual((picture.left, picture.top, picture.width, picture.height),
                         (Cm(2), Cm(3), Cm(4), Cm(4)))
        self.assertAlmostEqual(picture.crop_left, picture.crop_right)
        self.assertGreater(picture.crop_left, 0)
        self.assertEqual(warnings, [])

    def test_slot_src_missing_file_keeps_placeholder_and_warns_with_source(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            warnings = []
            shapes = m7_generate._draw_block(
                self.slide,
                {"kind": "slot", "attrs": {"name": "project.png", "src": "images/project.png",
                                             "x": "2", "y": "3", "w": "8", "h": "4"}},
                self.accent, warnings, 1, deck_dir=root,
            )

        self.assertEqual(len(shapes), 2)
        self.assertTrue(any("images/project.png" in warning for warning in warnings))
        self.assertTrue(any("画像スロット：project.png" in shape.text_frame.text
                            for shape in shapes if shape.has_text_frame))

    def test_slot_src_cannot_escape_the_deck_directory(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            deck_dir = root / "deck"
            deck_dir.mkdir()
            (root / "outside.png").write_bytes(b"outside the deck")
            warnings = []
            shapes = m7_generate._draw_block(
                self.slide,
                {"kind": "slot", "attrs": {"name": "outside.png", "src": "../outside.png",
                                             "x": "2", "y": "3", "w": "8", "h": "4"}},
                self.accent, warnings, 1, deck_dir=deck_dir,
            )
        self.assertEqual(len(shapes), 2)
        self.assertFalse(any(shape.shape_type == 13 for shape in shapes))
        self.assertTrue(any("../outside.png" in warning for warning in warnings))

    def test_slot_overlapping_block_warns_and_large_slot_counts_for_density(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            qmd = root / "deck.qmd"
            style = root / "style.css"
            style.write_text("frame { margin-left: 0cm; }\ncols3v.card { w: 7.8cm; h: 1cm; }\n", encoding="utf-8")
            qmd.write_text(
                "## One\n::: {.slot name=\"layout.png\" x=\"2\" y=\"2.4\" w=\"8\" h=\"6.2\"}\nLayout\n:::\n"
                "::: {.cols3v}\n- Title | Body\n:::\n", encoding="utf-8",
            )
            pptx = root / "deck.pptx"
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx))
            warnings = m7_generate.generate(pptx, qmd, style)
        self.assertTrue(any("slot が cols3v の図形と重なります" in warning for warning in warnings))
        self.assertFalse(any("本文エリアの40%未満" in warning for warning in warnings))

    def test_body_area_constants_match_expanded_bounds(self):
        self.assertEqual((m7_generate.BODY_X, m7_generate.BODY_Y, m7_generate.BODY_W, m7_generate.BODY_H),
                         (2.0, 2.4, 29.6, 14.6))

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


class M7CardImageTests(unittest.TestCase):
    def setUp(self):
        self.presentation = Presentation()
        self.slide = self.presentation.slides.add_slide(self.presentation.slide_layouts[6])
        self.accent = RGBColor(20, 80, 140)

    @staticmethod
    def image_slots(shapes):
        return [shape for shape in shapes
                if shape.shape_type == 1 and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
                and shape.line.width == Pt(1.5)]

    def test_flowh_and_cols3h_draw_requested_image_only_inside_its_card(self):
        for kind, size, content in (
            ("flowh", "fill", ["- A | first body | img:folder.png Shared folder | Meeting prep",
                                "- B | second body"]),
            ("cols3h", "auto", ["- A | first body | img:folder.png Shared folder | Meeting prep",
                                  "- B | second body", "- C | third body"]),
        ):
            with self.subTest(kind=kind, size=size):
                warnings = []
                shapes = m7_generate._draw_block(
                    self.slide, {"kind": kind, "attrs": {"size": size}, "content": content},
                    self.accent, warnings, 1,
                )
                cards = [shape for shape in shapes if shape.shape_type == 1
                         and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
                         and shape.line.width == Pt(2.25)]
                slots = self.image_slots(shapes)
                label = next(shape for shape in shapes if shape.shape_type == 17
                             and "folder.png" in shape.text_frame.text)
                self.assertEqual(len(cards), len(content))
                self.assertEqual(len(slots), 1)
                self.assertIn("Shared folder | Meeting prep", label.text_frame.text)
                self.assertEqual(label.text_frame.paragraphs[0].text, "folder.png")
                self.assertEqual(warnings, [])
                card = cards[0]
                slot = slots[0]
                self.assertGreaterEqual(slot.left, card.left)
                self.assertGreaterEqual(slot.top, card.top)
                self.assertLessEqual(slot.left + slot.width, card.left + card.width)
                self.assertLessEqual(slot.top + slot.height, card.top + card.height)
                for text_box in (shape for shape in shapes if shape.shape_type == 17 and shape is not label):
                    self.assertFalse(
                        text_box.left < slot.left + slot.width
                        and text_box.left + text_box.width > slot.left
                        and text_box.top < slot.top + slot.height
                        and text_box.top + text_box.height > slot.top,
                        f"text overlaps image slot for {kind}/{size}",
                    )

    def test_flowh_and_cols3h_embed_images_from_images_directory(self):
        from PIL import Image

        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            image_dir = root / "images"
            image_dir.mkdir()
            Image.new("RGB", (300, 200), "blue").save(image_dir / "diagram.png")
            for kind, items in (
                ("flowh", ["- A | body | img:diagram.png Diagram", "- B | other"]),
                ("cols3h", ["- A | body | img:diagram.png Diagram", "- B | other", "- C | last"]),
            ):
                with self.subTest(kind=kind):
                    slide = self.presentation.slides.add_slide(self.presentation.slide_layouts[6])
                    warnings = []
                    shapes = m7_generate._draw_block(
                        slide, {"kind": kind, "content": items}, self.accent, warnings, 1,
                        deck_dir=root,
                    )
                    pictures = [shape for shape in shapes if shape.shape_type == 13]
                    self.assertEqual(len(pictures), 1)
                    self.assertFalse(any(shape.shape_type == 17 and "diagram.png" in shape.text_frame.text
                                         for shape in shapes))
                    self.assertEqual(warnings, [])

    def test_card_image_missing_file_keeps_placeholder_and_warns(self):
        with tempfile.TemporaryDirectory() as temp:
            warnings = []
            shapes = m7_generate._draw_block(
                self.slide,
                {"kind": "flowh", "content": ["- A | body | img:missing.png Diagram", "- B | other"]},
                self.accent, warnings, 1, deck_dir=Path(temp),
            )
        self.assertEqual(len(self.image_slots(shapes)), 1)
        self.assertTrue(any("images/missing.png" in warning for warning in warnings))

    def test_card_image_lookup_rejects_paths_outside_images_directory(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp) / "deck"
            root.mkdir()
            (root.parent / "outside.png").write_bytes(b"outside the images directory")
            warnings = []
            shapes = m7_generate._draw_block(
                self.slide,
                {"kind": "flowh", "content": ["- A | body | img:../outside.png Diagram", "- B | other"]},
                self.accent, warnings, 1, deck_dir=root,
            )
        self.assertEqual(len(self.image_slots(shapes)), 1)
        self.assertFalse(any(shape.shape_type == 13 for shape in shapes))
        self.assertTrue(any("images/../outside.png" in warning for warning in warnings))

    def test_generate_twice_rebuilds_slot_and_card_images_from_qmd(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            image_dir = root / "images"
            image_dir.mkdir()
            Image.new("RGB", (240, 160), "green").save(image_dir / "slot.png")
            Image.new("RGB", (160, 240), "orange").save(image_dir / "card.png")
            qmd_path = root / "deck.qmd"
            qmd_path.write_text(
                '## Slot\n::: {.slot name="slot.png" src="images/slot.png" x="2" y="3" w="5" h="4"}\n:::\n'
                '## Cards\n::: {.flowh}\n- A | Body | img:card.png Diagram\n- B | Other\n:::\n',
                encoding="utf-8",
            )
            style_path = root / "style.css"
            style_path.write_text("frame { margin-left: 0cm; }\nflowh.card { w: 1cm; h: 1cm; }\n",
                                  encoding="utf-8")
            base_path = root / "base.pptx"
            base = Presentation()
            base.slides.add_slide(base.slide_layouts[6])
            base.slides.add_slide(base.slide_layouts[6])
            base.save(str(base_path))

            for run in range(2):
                pptx_path = root / f"deck-{run}.pptx"
                pptx_path.write_bytes(base_path.read_bytes())
                warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
                rendered = Presentation(str(pptx_path))
                self.assertEqual(sum(shape.shape_type == 13 for shape in rendered.slides[0].shapes), 1)
                self.assertEqual(sum(shape.shape_type == 13 for shape in rendered.slides[1].shapes), 1)
                self.assertFalse(any("slot.png" in shape.text_frame.text
                                     for shape in rendered.slides[0].shapes if shape.has_text_frame))
                self.assertFalse(any("card.png" in shape.text_frame.text
                                     for shape in rendered.slides[1].shapes if shape.has_text_frame))
                self.assertFalse(any("images/" in warning and "見つからない" in warning
                                     for warning in warnings))

    def test_fill_and_auto_keep_text_and_image_separate(self):
        for kind in ("flowh", "cols3h"):
            for size in ("fill", "auto"):
                with self.subTest(kind=kind, size=size):
                    items = ["- A | body that remains readable | img:one.png Diagram"]
                    if kind == "flowh":
                        items.append("- B | other body")
                    else:
                        items.extend(("- B | other body", "- C | last body"))
                    shapes = m7_generate._draw_block(
                        self.slide, {"kind": kind, "attrs": {"size": size}, "content": items},
                        self.accent, [], 1,
                    )
                    self.assertEqual(len(self.image_slots(shapes)), 1)
                    slot = self.image_slots(shapes)[0]
                    item_text = next(shape for shape in shapes if shape.shape_type == 17
                                     and "body that remains readable" in shape.text_frame.text)
                    self.assertTrue(item_text.text_frame.text.startswith("A"))
                    self.assertLessEqual(item_text.top + item_text.height, slot.top)

    def test_optional_description_malformed_filename_and_pipe_body(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "flowh", "content": [
                "- A | keep A | img:only-name.png",
                "- B | body before|body after",
                "- C | keep C | img:",
            ]},
            self.accent, warnings, 1,
        )
        boxes = [shape for shape in shapes if shape.shape_type == 17]
        self.assertTrue(any(box.text_frame.text.startswith("A\nkeep A") for box in boxes))
        self.assertTrue(any("B\nbody before|body after" == box.text_frame.text for box in boxes))
        self.assertTrue(any("C\nkeep C" == box.text_frame.text for box in boxes))
        labels = [shape.text_frame.text for shape in boxes if "only-name.png" in shape.text_frame.text]
        self.assertEqual(labels, ["only-name.png"])
        self.assertEqual(len(self.image_slots(shapes)), 1)
        self.assertTrue(any("img: にファイル名がありません" in warning for warning in warnings))
        self.assertFalse(any("img:" in box.text_frame.text for box in boxes))

    def test_text_variant_and_other_blocks_warn_and_ignore_image(self):
        text_warnings = []
        text_shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "flowh", "attrs": {"variant": "text"},
             "content": ["- A | keep text | img:skip.png Picture", "- B | also keep"]},
            self.accent, text_warnings, 1,
        )
        self.assertTrue(any("img 指定は flowh / cols3h の variant=cards" in w for w in text_warnings))
        self.assertEqual(self.image_slots(text_shapes), [])
        self.assertTrue(any("keep text" in shape.text_frame.text for shape in text_shapes))

        other_warnings = []
        other_shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "grid", "attrs": {"cols": "1"},
             "content": ["- A | keep body | img:skip.png Picture"]},
            self.accent, other_warnings, 1,
        )
        self.assertTrue(any("img 指定は flowh / cols3h の variant=cards" in w for w in other_warnings))
        self.assertEqual(self.image_slots(other_shapes), [])
        self.assertTrue(any("keep body" in shape.text_frame.text for shape in other_shapes))
        self.assertFalse(any("skip.png" in shape.text_frame.text for shape in other_shapes))

    def test_mixed_flowh_content_and_slot_block_warn_when_ignoring_image(self):
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "flowh", "content": ["- A | keep body | img:skip.png Picture", "intro text"]},
            self.accent, warnings, 1,
        )
        self.assertTrue(any("img" in w and "flowh / cols3h" in w for w in warnings))
        self.assertEqual(self.image_slots(shapes), [])
        self.assertTrue(any("keep body" in shape.text_frame.text for shape in shapes))
        self.assertTrue(any("intro text" in shape.text_frame.text for shape in shapes))
        self.assertFalse(any("skip.png" in shape.text_frame.text for shape in shapes))

        slot_warnings = []
        slot_shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "slot", "attrs": {"name": "existing.png", "x": "1", "y": "1", "w": "8", "h": "4"},
             "content": ["- A | keep slot body | img:ignored.png Picture"]},
            self.accent, slot_warnings, 1,
        )
        self.assertTrue(any("img" in w and "flowh / cols3h" in w for w in slot_warnings))
        self.assertTrue(any("keep slot body" in shape.text_frame.text for shape in slot_shapes))
        self.assertFalse(any("ignored.png" in shape.text_frame.text for shape in slot_shapes))

    def test_long_image_description_stays_inside_its_slot(self):
        description = "Detailed image description " * 8
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "flowh", "attrs": {"size": "auto"},
             "content": [f"- A | body | img:diagram.png {description}", "- B | other body"]},
            self.accent, warnings, 1,
        )
        slot = self.image_slots(shapes)[0]
        label = next(shape for shape in shapes if shape.shape_type == 17 and "diagram.png" in shape.text_frame.text)
        self.assertIn(description.strip(), label.text_frame.text)
        self.assertGreaterEqual(label.height / 360000 + .001,
                                m7_generate._card_image_label_height("diagram.png", description, label.width / 360000))
        self.assertLessEqual(label.left, slot.left + slot.width)
        self.assertLessEqual(label.top + label.height, slot.top + slot.height)

    def test_generate_preserves_powerpoint_speaker_notes(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path, qmd_path, style_path = root / "deck.pptx", root / "deck.qmd", root / "style.css"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            slide.notes_slide.notes_text_frame.text = "Presenter notes stay intact"
            presentation.save(str(pptx_path))
            qmd_path.write_text(
                "## One\n::: {.flowh}\n- A | body | img:diagram.png Diagram\n- B | other\n:::\n",
                encoding="utf-8",
            )
            style_path.write_text(
                "frame { margin-left: 0cm; }\nflowh.card { w: 1cm; h: 1cm; }\n", encoding="utf-8"
            )
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
            rendered = Presentation(str(pptx_path))
        self.assertFalse(any("img ??" in warning for warning in warnings))
        self.assertEqual(rendered.slides[0].notes_slide.notes_text_frame.text, "Presenter notes stay intact")

    def test_auto_card_with_insufficient_room_warns_and_keeps_long_text(self):
        body = "long content " * 250
        warnings = []
        shapes = m7_generate._draw_block(
            self.slide,
            {"kind": "cols3h", "attrs": {"size": "auto"},
             "content": [f"- A | {body} | img:diagram.png Long text diagram", "- B | brief", "- C | brief"]},
            self.accent, warnings, 1,
        )
        self.assertEqual(self.image_slots(shapes), [])
        self.assertTrue(any("必要な高さの空きがありません" in warning for warning in warnings))
        self.assertTrue(any(body.strip() in shape.text_frame.text for shape in shapes if shape.shape_type == 17))
        self.assertTrue(any(shape.shape_type == 1 and shape.line.width == Pt(2.25)
                            for shape in shapes))


class M7WarningTests(unittest.TestCase):
    def test_notes_heading_does_not_shift_following_slide_body_assignment(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path, qmd_path = root / "deck.pptx", root / "deck.qmd"
            style_path = root / "style.css"
            style_path.write_text("frame { margin-left: 0cm; }\ngrid.card { w: 1cm; h: 1cm; }\n", encoding="utf-8")
            qmd_path.write_text(
                "## First\n::: {.grid}\n- A | first\n:::\n"
                "## Second\n::: {.notes}\n## Hidden notes heading\nSpeaker notes\n:::\n"
                "Ordinary body\n::: {.grid}\n- B | second\n:::\n", encoding="utf-8"
            )
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            m7_generate.generate(pptx_path, qmd_path, style_path)
            rendered = Presentation(str(pptx_path))
            second_slide_card = next(shape for shape in rendered.slides[1].shapes if shape.shape_type == 1)
        self.assertGreaterEqual(second_slide_card.top / 360000, 3.8)

    def test_fenced_code_outside_div_counts_as_ordinary_body_lines(self):
        with tempfile.TemporaryDirectory() as temp:
            qmd_path = Path(temp) / "deck.qmd"
            qmd_path.write_text(
                "## One\n```{python}\nprint('one')\nprint('two')\n```\n"
                "::: {.notes}\nSpeaker notes\n:::\n::: {.grid}\n- A | one\n:::\n",
                encoding="utf-8",
            )
            counts = m7_generate._ordinary_body_line_counts(qmd_path)
        # The opening fence, both source lines, and closing fence are non-empty
        # top-level QMD lines. Notes and generated-block div contents are excluded.
        self.assertEqual(counts, {0: 4})

    def test_compare_intro_fallback_uses_effective_body_top(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        warnings = []
        shapes = m7_generate._draw_block(
            slide,
            {"kind": "compare", "content": ["Intro", "### Left", "- A", "### Right", "- B"]},
            RGBColor(10, 20, 30), warnings, 1, 3.8, 13.2,
        )
        self.assertAlmostEqual(shapes[0].top / 360000, 3.8, places=3)

    def test_ordinary_note_moves_grid_to_reserved_body_area(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path, qmd_path = root / "deck.pptx", root / "deck.qmd"
            style_path = root / "style.css"
            style_path.write_text("frame { margin-left: 0cm; }\ngrid.card { w: 1cm; h: 1cm; }\n", encoding="utf-8")
            qmd_path.write_text(
                "## One\nNote: ordinary content\n::: {.grid}\n- A | one\n- B | two\n:::\n", encoding="utf-8"
            )
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
            rendered = Presentation(str(pptx_path))
            card = next(shape for shape in rendered.slides[0].shapes if shape.shape_type == 1)
        self.assertGreaterEqual(card.top / 360000, 3.8)
        self.assertFalse(any("通常本文が多く" in warning for warning in warnings))

    def test_three_ordinary_lines_warn_about_block_overlap(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path, qmd_path = root / "deck.pptx", root / "deck.qmd"
            style_path = root / "style.css"
            style_path.write_text("frame { margin-left: 0cm; }\ngrid.card { w: 1cm; h: 1cm; }\n", encoding="utf-8")
            qmd_path.write_text(
                "## One\nNote one\nNote two\n| A | B |\n"
                "::: {.grid}\n- A | one\n- B | two\n:::\n", encoding="utf-8"
            )
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, style_path)
        self.assertTrue(any("通常本文が多く、ブロックと重なるおそれがあります" in warning
                            for warning in warnings))

    def test_blocks_and_notes_only_keep_default_body_top(self):
        for prefix in ("", "::: {.notes}\nSpeaker notes\n:::\n"):
            with self.subTest(prefix=prefix), tempfile.TemporaryDirectory() as temp:
                root = Path(temp)
                pptx_path, qmd_path = root / "deck.pptx", root / "deck.qmd"
                style_path = root / "style.css"
                style_path.write_text("frame { margin-left: 0cm; }\ngrid.card { w: 1cm; h: 1cm; }\n", encoding="utf-8")
                qmd_path.write_text(
                    "## One\n" + prefix + "::: {.grid}\n- A | one\n- B | two\n:::\n", encoding="utf-8"
                )
                presentation = Presentation()
                presentation.slides.add_slide(presentation.slide_layouts[6])
                presentation.save(str(pptx_path))
                m7_generate.generate(pptx_path, qmd_path, style_path)
                rendered = Presentation(str(pptx_path))
                card = next(shape for shape in rendered.slides[0].shapes if shape.shape_type == 1)
                self.assertAlmostEqual(card.top / 360000, 2.4, places=3)

    def test_slot_coordinates_remain_slide_relative_with_ordinary_body(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path, qmd_path = root / "deck.pptx", root / "deck.qmd"
            qmd_path.write_text(
                '## One\nOrdinary note\n::: {.slot name="diagram.png" x="2" y="2.4" w="8" h="6"}\n'
                "Diagram\n:::\n", encoding="utf-8"
            )
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            m7_generate.generate(pptx_path, qmd_path, root / "style.css")
            rendered = Presentation(str(pptx_path))
            slot = next(shape for shape in rendered.slides[0].shapes if shape.shape_type == 1)
        self.assertEqual((slot.left / 360000, slot.top / 360000), (2.0, 2.4))

    def test_qmd_image_row_warns_with_path_even_when_file_exists(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            image = root / "photo.png"
            Image.new("RGB", (4, 4), "red").save(image)
            qmd_path.write_text("## One\n\nBody text stays here.\n\n![Photo](photo.png)\n![Remote](https://example.test/photo.png)\n", encoding="utf-8")
            presentation = Presentation()
            presentation.slides.add_slide(presentation.slide_layouts[6])
            presentation.save(str(pptx_path))
            warnings = m7_generate.generate(pptx_path, qmd_path, root / "style.css")

        self.assertIn(f"{m7_generate.UNSUPPORTED_IMAGE_WARNING}: photo.png", warnings)
        self.assertIn(f"{m7_generate.UNSUPPORTED_IMAGE_WARNING}: https://example.test/photo.png", warnings)


if __name__ == "__main__":
    unittest.main()
