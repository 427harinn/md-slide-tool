import base64
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Cm, Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from m6_extract import extract_style
from m6_style import write_style


# A valid one-pixel PNG, embedded so the fixture has no external binary files.
PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf7sAAAAASUVORK5CYII="
)


class M6ExtractTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.deck_path = Path(self.temp.name) / "synthetic.pptx"
        self._make_deck()

    def tearDown(self):
        self.temp.cleanup()

    def _set_text_style(self, shape, text, color=(0x11, 0x22, 0x33)):
        shape.text = ""
        paragraph = shape.text_frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        run = paragraph.add_run()
        run.text = text
        run.font.name = "Aptos"
        run.font.size = Pt(18.3)
        run.font.bold = True
        if color == "theme":
            run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        else:
            run.font.color.rgb = RGBColor(*color)

    def _make_deck(self):
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)

        # Slide 1: repeated named cards, inferred title/body/icon roles, a
        # name-over-inference arrow, a title placeholder, and an unassigned shape.
        grid = prs.slides.add_slide(prs.slide_layouts[5])  # title-only layout
        placeholder = grid.shapes.title
        placeholder.left, placeholder.top = Cm(0.2), Cm(0.2)
        placeholder.width, placeholder.height = Cm(5), Cm(0.8)
        self._set_text_style(placeholder, "タイトル placeholder")

        for x, y in [(2, 2), (8, 2), (2, 7), (8, 7)]:
            card = grid.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                Cm(x), Cm(y), Cm(4), Cm(3),
            )
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor(0xAB, 0xCD, 0xEF)
            card.line.color.rgb = RGBColor(0x12, 0x34, 0x56)
            card.line.width = Pt(1.5)
            card.adjustments[0] = 0.2

        named_arrow = grid.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.DOWN_ARROW, Cm(3), Cm(3), Cm(1), Cm(1)
        )
        named_arrow.name = "grid.body"

        title = grid.shapes.add_textbox(Cm(3), Cm(3.5), Cm(2), Cm(0.5))
        self._set_text_style(title, "タイトル A")

        grid.shapes.add_picture(io.BytesIO(PNG), Cm(4), Cm(4), Cm(1), Cm(1))

        unknown = grid.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.OVAL, Cm(20), Cm(15), Cm(1), Cm(1)
        )
        unknown.name = "mystery-widget"
        unknown.fill.background()
        unknown.line.fill.background()

        # Slide 2: an unnamed Arrow AutoShape should infer flowv.arrow.
        flow = prs.slides.add_slide(prs.slide_layouts[6])
        arrow = flow.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW, Cm(5), Cm(5), Cm(1.5), Cm(0.7)
        )
        arrow.name = "free-arrow"

        # Slide 3: a large picture in a part with an image role; a theme-color
        # fill that must be omitted and reported.
        toc = prs.slides.add_slide(prs.slide_layouts[6])
        picture = toc.shapes.add_picture(io.BytesIO(PNG), Cm(3), Cm(4), Cm(5), Cm(3))
        picture.name = "photo"

        band = prs.slides.add_slide(prs.slide_layouts[6])
        themed = band.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(2), Cm(2), Cm(3), Cm(0.3)
        )
        themed.name = "band.band"
        themed.fill.solid()
        themed.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
        themed.line.fill.background()

        text = band.shapes.add_textbox(Cm(3), Cm(3), Cm(4), Cm(1))
        text.name = "band.text"
        self._set_text_style(text, "band text", color="theme")

        prs.save(self.deck_path)

    def _new_deck(self):
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)
        return prs

    def _add_named_text(self, slide, name, x, y, width, height, text, font_size=18):
        shape = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(width), Cm(height))
        shape.name = name
        self._set_text_style(shape, text)
        shape.text_frame.paragraphs[0].runs[0].font.size = Pt(font_size)
        return shape

    def test_title_placeholder_is_excluded_and_three_card_text_roles_aggregate(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        placeholder = slide.shapes.title
        placeholder.name = "layout-title"
        self._set_text_style(placeholder, "layout title")
        placeholder.text_frame.paragraphs[0].runs[0].font.size = Pt(42)
        body_placeholder = next(shape for shape in slide.placeholders if shape is not placeholder)
        body_placeholder.name = "layout-body"
        self._set_text_style(body_placeholder, "文章 placeholder")

        # Shapes are intentionally added in an order different from their
        # reading order so role aggregation cannot depend on insertion order.
        cards = [(7, 5), (2, 5), (2, 1)]
        for index, (x, y) in enumerate(cards, start=1):
            card = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x), Cm(y), Cm(4), Cm(3)
            )
            card.name = "grid.card"
            title = self._add_named_text(
                slide, "grid.title", x + 0.2, y + 0.2, 3.6, 0.5, f"Card {index}"
            )
            body = self._add_named_text(
                slide, "grid.body", x + 0.2, y + 1, 3.6, 1.5, f"Body {index}"
            )

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "grid"})

        self.assertIn("grid.card", style)
        self.assertIn("grid.title", style)
        self.assertIn("grid.body", style)
        self.assertIn("title=3", report)
        self.assertIn("body=3", report)
        self.assertIn("card=3", report)
        self.assertEqual(style["grid.title"]["font-size"], 18)
        self.assertNotEqual(style["grid.title"]["font-size"], 42)
        self.assertNotIn("layout-title", report)
        self.assertNotIn("layout-body", report)

    def test_cover_title_placeholder_remains_a_title_role(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        self._set_text_style(slide.shapes.title, "Cover title")

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "cover"})

        self.assertIn("cover.title", style)
        self.assertIn("title=1", report)

    def test_toc_blank_rectangle_is_not_positionally_inferred_as_image(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        placeholder = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(2), Cm(2), Cm(4), Cm(3)
        )
        placeholder.name = "toc-blank-image-placeholder"
        placeholder.fill.background()
        placeholder.line.fill.background()
        named_placeholder = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(7), Cm(2), Cm(2), Cm(2)
        )
        named_placeholder.name = "toc.image"
        named_placeholder.fill.background()
        named_placeholder.line.fill.background()
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "toc"})

        self.assertNotIn("toc.image", style)
        self.assertIn("スライド 1: toc-blank-image-placeholder", report)
        self.assertIn("スライド 1: toc.image", report)
        self.assertIn("位置推定で image に割り当て:\n  なし", report)

    def test_grid_card_placements_produce_expected_gaps(self):
        prs = self._new_deck()
        prs.slide_width = Cm(33.87)
        prs.slide_height = Cm(19.05)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for x, y in [(0.62, 2.62), (17.20, 2.62), (0.62, 9.87), (17.20, 9.87)]:
            card = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x), Cm(y), Cm(15.79), Cm(6.54)
            )
            card.name = "grid.card"

        prs.save(self.deck_path)
        style, _ = extract_style(self.deck_path, {"1": "grid"})

        self.assertEqual(style["grid"]["gap-x"], 0.79)
        self.assertEqual(style["grid"]["gap-y"], 0.71)

    def test_gap_pair_threshold_and_inconsistent_values_use_minimum_with_warning(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        # Adjacent y differences are <= 0.5cm although their total span exceeds
        # 0.5cm, so each qualifying neighbor pair must still be evaluated.
        for x, y, width in [(1, 1, 2), (4, 1.4, 2), (7.1, 1.8, 2)]:
            card = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x), Cm(y), Cm(width), Cm(1)
            )
            card.name = "grid.card"

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "grid"})

        self.assertEqual(style["grid"]["gap-x"], 1.0)
        self.assertIn("gap-x", report)
        self.assertIn("最小値を採用", report)

    def test_diagonal_instances_do_not_create_row_or_column_gaps(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for x, y in [(1, 1), (5, 5)]:
            self._add_named_text(slide, "grid.body", x, y, 2, 1, "Body")

        prs.save(self.deck_path)
        style, _ = extract_style(self.deck_path, {"1": "grid"})

        self.assertNotIn("gap-x", style["grid"])
        self.assertNotIn("gap-y", style["grid"])

    def test_frame_uses_only_fully_in_bounds_assigned_shapes_and_reports_exclusions(self):
        prs = self._new_deck()
        cover = prs.slides.add_slide(prs.slide_layouts[6])
        self._add_named_text(cover, "cover.title", 1, 1, 2, 1, "Cover")
        overhang = self._add_named_text(cover, "cover.body", 9, 2, 2, 1, "Overhang")
        outside = cover.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(-2), Cm(2), Cm(1), Cm(1)
        )
        outside.name = "outside-left"

        prs.slide_width = Cm(33.87)
        prs.slide_height = Cm(19.05)
        part_slide = prs.slides.add_slide(prs.slide_layouts[6])
        card = part_slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(0.62), Cm(2.62), Cm(15.79), Cm(6.54)
        )
        card.name = "grid.card"
        right_card = part_slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(17.20), Cm(2.62), Cm(15.79), Cm(6.54)
        )
        right_card.name = "grid.card"
        self._add_named_text(part_slide, "grid.body", 34, 2, 2, 1, "Part overhang")

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "cover", "2": "grid"})

        self.assertEqual(style["frame"]["margin-left"], 0.62)
        self.assertEqual(style["frame"]["margin-right"], 0.88)
        self.assertEqual(style["frame"]["margin-top"], 2.62)
        self.assertEqual(style["frame"]["margin-bottom"], 9.89)
        self.assertTrue(all(value >= 0 for value in style["frame"].values()))
        self.assertNotIn("grid.body", report)
        self.assertIn("outside-left", report)

    def test_english_title_marker_is_inferred_case_insensitively(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        self._add_named_text(slide, "free-title", 2, 2, 4, 1, "Title of this card")
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "grid"})

        self.assertEqual(style["grid.title"]["x"], 2)
        self.assertIn("title=1", report)

    def test_unmarked_text_inside_card_uses_topmost_as_title(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for x in (1, 11):
            card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x), Cm(1), Cm(8), Cm(6))
            card.name = "grid.card"
            self._add_named_text(slide, "top-copy", x + 0.5, 1.5, 7, 0.8, "First line")
            self._add_named_text(slide, "lower-copy", x + 0.5, 3, 7, 2, "More detail")
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "grid"})

        self.assertIn("grid.title", style)
        self.assertIn("grid.body", style)
        self.assertIn("title=2", report)
        self.assertIn("body=2", report)

    def test_compare_text_below_each_heading_is_inferred_as_body(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        self._add_named_text(slide, "compare.heading", 1, 1, 4, 0.8, "Option A")
        self._add_named_text(slide, "compare.heading", 6, 1, 4, 0.8, "Option B")
        divider = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(5.5), Cm(1.8), Cm(0.2), Cm(4)
        )
        divider.fill.solid()
        divider.fill.fore_color.rgb = RGBColor(0x44, 0x55, 0x66)
        self._add_named_text(slide, "left-copy", 1, 2, 4, 2, "First option details")
        self._add_named_text(slide, "right-copy", 6, 2, 4, 2, "Second option details")
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "compare"})

        self.assertIn("compare.heading", style)
        self.assertIn("compare.body", style)
        self.assertIn("heading=2", report)
        self.assertIn("body=2", report)

    def test_wide_overhanging_body_does_not_change_frame_margins(self):
        prs = self._new_deck()
        prs.slide_width = Cm(33.87)
        prs.slide_height = Cm(19.05)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        card = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(0.62), Cm(1.85), Cm(32.37), Cm(6.54)
        )
        card.name = "grid.card"
        self._add_named_text(slide, "wide-copy", 0.54, 2.5, 33.0, 2, "内容: Contents wider than card")
        prs.save(self.deck_path)

        style, _ = extract_style(self.deck_path, {"1": "grid"})

        self.assertEqual(style["frame"]["margin-left"], 0.62)
        self.assertEqual(style["frame"]["margin-right"], 0.88)
        self.assertEqual(style["frame"]["margin-top"], 1.85)

    def test_unbordered_wide_filled_rectangle_is_inferred_as_band(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        band = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(1), Cm(1), Cm(15), Cm(0.5)
        )
        band.name = "wide-fill"
        band.fill.solid()
        band.fill.fore_color.rgb = RGBColor(0x44, 0x55, 0x66)
        band.line.fill.background()

        prs.save(self.deck_path)
        style, _ = extract_style(self.deck_path, {"1": "band"})

        self.assertEqual(style["band.band"]["w"], 15.0)

    def test_cols3h_picture_inside_bar_is_aggregated_as_image(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for x in (1, 11, 21):
            bar = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x), Cm(1), Cm(8), Cm(5)
            )
            bar.name = "cols3h.bar"
            bar.fill.solid()
            picture = slide.shapes.add_picture(io.BytesIO(PNG), Cm(x + 1), Cm(2), Cm(2), Cm(2))
            picture.name = f"product-picture-{x}"

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "cols3h"})

        self.assertIn("cols3h.image", style)
        self.assertEqual(style["cols3h.image"]["w"], 2.0)
        self.assertIn("image=3", report)

    def test_cols3h_blank_rectangle_inside_bar_is_inferred_as_image(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for x in (1, 9, 17):
            bar = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x), Cm(1), Cm(8), Cm(5)
            )
            bar.name = "cols3h.bar"
            bar.fill.background()
            bar.line.fill.background()
            placeholder = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(x + 0.3), Cm(1.4), Cm(3.68), Cm(3.01)
            )
            placeholder.name = f"photo-placeholder-{x}"
            placeholder.fill.background()
            placeholder.line.fill.background()

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "cols3h"})

        self.assertIn("cols3h.image", style)
        self.assertEqual((style["cols3h.image"]["w"], style["cols3h.image"]["h"]), (3.68, 3.01))
        self.assertIn("image=3", report)
        self.assertIn("位置推定で image に割り当て:", report)
        for x in (1, 9, 17):
            self.assertIn(f"photo-placeholder-{x}", report)

    def test_cols3h_picture_image_prevents_rectangle_inference_in_same_bar(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bar = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(1), Cm(1), Cm(8), Cm(5)
        )
        bar.name = "cols3h.bar"
        bar.fill.background()
        bar.line.fill.background()
        picture = slide.shapes.add_picture(io.BytesIO(PNG), Cm(1.3), Cm(1.4), Cm(2), Cm(2))
        picture.name = "confirmed-picture"
        placeholder = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(4), Cm(1.4), Cm(3), Cm(3)
        )
        placeholder.name = "extra-placeholder"
        placeholder.fill.background()
        placeholder.line.fill.background()

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "cols3h"})

        self.assertEqual(style["cols3h.image"]["w"], 2.0)
        self.assertIn("image=1", report)
        self.assertNotIn("位置推定で image に割り当て:\n  extra-placeholder", report)
        self.assertIn("スライド 1: extra-placeholder", report)

    def test_representative_role_instance_uses_minimum_y_then_minimum_x(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        # Add in reverse visual order, with distinct font sizes to identify the
        # selected representative unambiguously.
        self._add_named_text(slide, "grid.title", 5, 4, 2, 1, "Later", 30)
        self._add_named_text(slide, "grid.title", 7, 2, 2, 1, "Same row", 20)
        self._add_named_text(slide, "grid.title", 3, 2, 2, 1, "First", 10)

        prs.save(self.deck_path)
        style, _ = extract_style(self.deck_path, {"1": "grid"})

        self.assertEqual(style["grid.title"]["y"], 2.0)
        self.assertEqual(style["grid.title"]["x"], 3.0)
        self.assertEqual(style["grid.title"]["font-size"], 10.0)

    def test_representative_values_are_selected_from_one_card_group_despite_jitter(self):
        prs = self._new_deck()
        prs.slide_width = Cm(33.87)
        prs.slide_height = Cm(19.05)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        # Shapes deliberately use the measured three-card layout, including
        # small y jitter and different image dimensions. The second card has
        # the topmost image, while title/body/card representatives must still
        # come from the first card in reading order.
        cards = [(1.61, 1.86), (12.12, 1.84), (22.69, 1.86)]
        title_positions = [(3.51, 2.72), (14.02, 2.73), (24.60, 2.73)]
        image_positions = [
            (2.45, 5.36, 2.0, 2.0),
            (12.74, 6.52, 3.4, 2.8),
            (24.60, 5.14, 1.2, 1.1),
        ]
        body_positions = [(0.54, 13.36), (11.04, 13.67), (21.62, 13.88)]
        for index, (x, y) in enumerate(cards, start=1):
            card = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                Cm(x), Cm(y), Cm(9.64), Cm(13.0),
            )
            card.name = "cols3v.card"
            title_x, title_y = title_positions[index - 1]
            title = self._add_named_text(
                slide, "cols3v.title", title_x, title_y, 4.0, 0.6,
                f"Title {index}", font_size=12 + index,
            )
            title.text_frame.paragraphs[0].runs[0].font.size = Pt(12 + index)
            image_x, image_y, image_w, image_h = image_positions[index - 1]
            picture = slide.shapes.add_picture(
                io.BytesIO(PNG), Cm(image_x), Cm(image_y), Cm(image_w), Cm(image_h)
            )
            picture.name = f"photo-{index}"
            body_x, body_y = body_positions[index - 1]
            body = self._add_named_text(
                slide, "cols3v.body", body_x, body_y,
                11.78, 1.2, f"Body {index}", font_size=10 + index,
            )
            body.text_frame.paragraphs[0].runs[0].font.size = Pt(10 + index)

        prs.save(self.deck_path)
        style, report = extract_style(self.deck_path, {"1": "cols3v"})

        self.assertEqual(style["cols3v.card"]["x"], 1.61)
        self.assertEqual(style["cols3v.title"]["x"], 3.51)
        self.assertEqual(style["cols3v.title"]["font-size"], 13.0)
        self.assertEqual(style["cols3v.image"]["x"], 2.45)
        self.assertEqual((style["cols3v.image"]["w"], style["cols3v.image"]["h"]), (2.0, 2.0))
        self.assertEqual(style["cols3v.body"]["x"], 0.54)
        self.assertEqual(style["cols3v.body"]["font-size"], 11.0)
        title_offset = style["cols3v.title"]["x"] - style["cols3v.card"]["x"]
        self.assertGreaterEqual(title_offset, 0)
        self.assertLessEqual(title_offset, style["cols3v.card"]["w"])

    def test_theme_colors_and_brightness_are_preserved_in_extracted_style(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        band = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(1), Cm(1), Cm(20), Cm(1)
        )
        band.name = "band.band"
        band.fill.solid()
        band.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_3
        band.fill.fore_color.brightness = 0.6
        band.line.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        band.line.color.brightness = -0.4
        text = self._add_named_text(slide, "band.text", 2, 1, 10, 0.8, "Takeaway")
        text.text_frame.paragraphs[0].runs[0].font.color.theme_color = MSO_THEME_COLOR.ACCENT_2
        text.text_frame.paragraphs[0].runs[0].font.color.brightness = 0.2
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "band"})

        self.assertEqual(style["band.band"]["fill"], "theme:accent3@0.60")
        self.assertEqual(style["band.band"]["border-color"], "theme:accent1@-0.40")
        self.assertEqual(style["band.text"]["font-color"], "theme:accent2@0.20")
        self.assertNotIn("テーマ色のため省略", report)

    def test_unsupported_theme_modifier_keeps_scheme_and_reports_brightness_omission(self):
        from pptx.oxml.xmlchemy import OxmlElement

        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        band = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(1), Cm(1), Cm(20), Cm(1))
        band.name = "band.band"
        band.fill.solid()
        band.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_3
        alpha = OxmlElement("a:alpha")
        alpha.set("val", "50000")
        band.fill.fore_color._color._xClr.append(alpha)
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "band"})

        self.assertEqual(style["band.band"]["fill"], "theme:accent3")
        self.assertIn("明度調整を省略", report)

    def test_band_text_representative_comes_from_first_band_element(self):
        prs = self._new_deck()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for index, (y, title) in enumerate(((2, "First"), (8, "Second")), 1):
            band = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(1), Cm(y), Cm(20), Cm(2))
            band.name = "band.band"
            band.fill.solid()
            title_box = self._add_named_text(slide, "band.text", 2, y + 0.2, 18, 1, title, 18)
        prs.save(self.deck_path)

        style, _ = extract_style(self.deck_path, {"1": "band"})

        self.assertEqual(style["band.band"]["y"], 2.0)
        self.assertEqual(style["band.text"]["y"], 2.2)
        self.assertEqual(style["band.text"]["font-size"], 18.0)

    def test_extracts_geometry_style_gaps_frame_and_font_values(self):
        style, report = extract_style(self.deck_path, {"1": "grid"})

        card = style["grid.card"]
        self.assertEqual((card["w"], card["h"]), (4.0, 3.0))
        self.assertEqual(card["border-color"], "#123456")
        self.assertEqual(card["border-width"], 1.5)
        self.assertEqual(card["fill"], "#ABCDEF")
        self.assertEqual(card["radius"], 0.2)
        self.assertEqual(style["grid"]["gap-x"], 2.0)
        self.assertEqual(style["grid"]["gap-y"], 2.0)

        frame = style["frame"]
        self.assertEqual(frame["margin-left"], 2.0)
        self.assertEqual(frame["margin-right"], 13.4)
        self.assertEqual(frame["margin-top"], 2.0)
        self.assertEqual(frame["margin-bottom"], 9.05)

        title = style["grid.title"]
        self.assertEqual(title["font-name"], "Aptos")
        self.assertEqual(title["font-size"], 18.3)
        self.assertIn("font-size: 18.5pt;", write_style(style))
        self.assertTrue(title["font-bold"])
        self.assertEqual(title["font-color"], "#112233")
        self.assertEqual(title["align"], "center")
        self.assertEqual(title["w"], 2.0)  # the title placeholder is not a role instance

        # The explicitly named arrow is body even though the shape type would
        # otherwise infer arrow. Geometry therefore comes from that arrow.
        self.assertEqual(style["grid.body"]["x"], 3.0)
        self.assertEqual(style["grid.body"]["w"], 1.0)
        self.assertNotIn("grid.arrow", style)
        self.assertIn("grid.icon", style)  # small pictures use icon when the part has that role
        self.assertIn("mystery-widget", report)
        self.assertIn("1", report)

    def test_extracts_inferred_arrow_and_image_roles_and_reports_theme_colors(self):
        style, report = extract_style(
            self.deck_path,
            {"2": "flowv", "3": "toc", "4": "band", "1": "grid"},
        )

        self.assertEqual(style["flowv.arrow"]["w"], 1.5)
        self.assertEqual(style["toc.image"]["w"], 5.0)
        self.assertEqual(style["band.band"]["w"], 3.0)
        self.assertEqual(style["band.band"]["fill"], "theme:accent1")
        self.assertEqual(style["band.text"]["font-color"], "theme:accent1")
        self.assertNotIn("テーマ色のため省略", report)

    def test_missing_mapped_slide_is_skipped_and_unknown_part_fails(self):
        style, report = extract_style(self.deck_path, {"1": "grid"})
        self.assertIn("grid.card", style)
        for slide_number in ("2", "3", "4"):
            self.assertIn(slide_number, report)

        with self.assertRaises(ValueError):
            extract_style(self.deck_path, {"1": "not-a-part"})

    def test_inferred_repeated_frames_report_dimension_mismatch(self):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for x, width in [(2, 4), (8, 5)]:
            card = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                Cm(x), Cm(2), Cm(width), Cm(3),
            )
            card.fill.solid()
            card.line.color.rgb = RGBColor(0x12, 0x34, 0x56)
        prs.save(self.deck_path)

        style, report = extract_style(self.deck_path, {"1": "grid"})

        self.assertEqual(style["grid.card"]["w"], 4.0)
        self.assertIn("寸法不一致", report)

    def test_cli_forwards_map_and_output_and_propagates_failure(self):
        map_path = Path(self.temp.name) / "map.json"
        output_path = Path(self.temp.name) / "style.css"
        map_path.write_text(json.dumps({"2": "flowv"}), encoding="utf-8")
        command = [
            "node", str(ROOT / "cli" / "slidegen.js"), "template", "extract",
            str(self.deck_path), "--map", str(map_path), "--out", str(output_path),
        ]
        process_env = dict(__import__("os").environ, PYTHONIOENCODING="utf-8")
        success = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", env=process_env, check=False)
        self.assertEqual(success.returncode, 0, success.stderr)
        self.assertIn("flowv.arrow", output_path.read_text(encoding="utf-8"))

        map_path.write_text(json.dumps({"2": "unknown-part"}), encoding="utf-8")
        failure = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", env=process_env, check=False)
        self.assertEqual(failure.returncode, 1)


if __name__ == "__main__":
    unittest.main()
