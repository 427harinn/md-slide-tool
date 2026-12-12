import contextlib
import io
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.util import Cm

from scripts.m6_generate import clamp_box, generate, parse_qmd
from scripts.m6_style import parse_style


STYLE = """frame {
  margin-left: 2cm;
  margin-right: 2cm;
  margin-top: 2cm;
  margin-bottom: 2cm;
  gap-y: 0.5cm;
}
grid { gap-x: 0.5cm; gap-y: 0.5cm; }
grid.card { x: 0cm; y: 0cm; w: 8cm; h: 6cm; border-color: #336699; border-width: 1pt; fill: #FFFFFF; }
grid.title { x: 0.4cm; y: 0.4cm; w: 7cm; h: 0.8cm; font-name: "Arial"; font-size: 20pt; font-bold: true; font-color: #112233; align: center; }
grid.body { x: 0.4cm; y: 1.4cm; w: 7cm; h: 4cm; }
grid.icon { x: 0.5cm; y: 0.5cm; w: 1cm; h: 1cm; }
cols3v { gap-x: 0.5cm; }
cols3v.card { x: 0cm; y: 0cm; w: 8cm; h: 8cm; border-color: #555555; border-width: 1pt; }
cols3v.title { x: 0.4cm; y: 0.4cm; w: 7cm; h: 0.8cm; font-size: 21pt; font-bold: true; }
cols3v.image { x: 0.5cm; y: 1.5cm; w: 2cm; h: 2cm; }
cols3v.body { x: 0.4cm; y: 4cm; w: 7cm; h: 3cm; font-size: 16pt; }
flowv { gap-x: 0.4cm; }
flowv.bar { x: 0cm; y: 0cm; w: 5cm; h: 4cm; fill: #EEEEEE; border-width: 0pt; }
flowv.title { x: 0.3cm; y: 0.3cm; w: 4cm; h: 0.8cm; }
flowv.body { x: 0.3cm; y: 1.2cm; w: 4cm; h: 2.5cm; }
flowv.arrow { x: 2cm; y: 3.7cm; w: 1cm; h: 0.4cm; fill: #222222; }
compare { gap-x: 0.6cm; }
compare.heading { x: 0cm; y: 0cm; w: 8cm; h: 0.8cm; font-size: 24pt; font-bold: true; }
compare.underline { x: 0cm; y: 0.9cm; w: 8cm; h: 0.15cm; fill: #336699; }
compare.body { x: 0cm; y: 1.2cm; w: 8cm; h: 4cm; }
compare.image { x: 0cm; y: 5.3cm; w: 3cm; h: 2cm; }
compare.divider { x: 8.3cm; y: 0cm; w: 0.1cm; h: 7.3cm; fill: #404040; }
band { gap-x: 0.8cm; }
band.band { x: 0cm; y: 0cm; w: 25cm; h: 1cm; fill: #FFCC00; }
band.text { x: 0.4cm; y: 0cm; w: 24cm; h: 0.9cm; font-size: 18pt; }
"""


class M6GenerateTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.pptx = self.root / "deck.pptx"
        self.qmd = self.root / "deck.qmd"
        self.style = self.root / "style.css"
        self.style.write_text(STYLE, encoding="utf-8")
        prs = Presentation()
        prs.slide_width = Cm(33.87)
        prs.slide_height = Cm(19.05)
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(self.pptx)

    def tearDown(self):
        self.tmp.cleanup()

    def render(self, content, style_text=None):
        self.qmd.write_text(content, encoding="utf-8")
        if style_text is not None:
            self.style.write_text(style_text, encoding="utf-8")
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            generate(self.pptx, self.qmd, self.style)
        return output.getvalue(), Presentation(str(self.pptx)).slides[0]

    def qmd_text(self, body, heading="## Sample"):
        return f"{heading}\n\n{body}\n"

    def named(self, slide):
        return {shape.name: shape for shape in slide.shapes}

    def test_grid_four_and_six_use_expected_card_grid_geometry(self):
        for count, expected_cols, expected_rows in ((4, 2, 2), (6, 3, 2)):
            with self.subTest(count=count):
                self.pptx.unlink()
                prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
                rows = "\n".join(f"- Title {i} | Body {i}" for i in range(count))
                _, slide = self.render(self.qmd_text(f"::: {{.grid}}\n{rows}\n:::"))
                cards = [s for s in slide.shapes if s.name.endswith(":card") and s.name.startswith("ms6:grid:")]
                self.assertEqual(len(cards), count)
                x_positions = sorted({round(s.left / 360000) for s in cards})
                y_positions = sorted({round(s.top / 360000) for s in cards})
                self.assertEqual(len(x_positions), expected_cols)
                self.assertEqual(len(y_positions), expected_rows)

    def test_generated_shape_coordinates_warn_when_outside_slide_bounds(self):
        overflowing_style = STYLE.replace("margin-left: 2cm;", "margin-left: -1cm;")
        output, _slide = self.render(
            self.qmd_text("::: {.grid}\n- Title | Body\n:::\n"),
            style_text=overflowing_style,
        )
        self.assertIn("extends beyond 33.87 × 19.05 cm slide bounds", output)

    def test_all_grid_default_column_counts(self):
        for count, expected_cols in ((2, 2), (3, 3), (5, 3), (7, 4), (9, 3), (10, 4)):
            with self.subTest(count=count):
                self.pptx.unlink()
                prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
                rows = "\n".join(f"- Title {i} | Body {i}" for i in range(count))
                _, slide = self.render(self.qmd_text(f"::: {{.grid}}\n{rows}\n:::"))
                cards = [s for s in slide.shapes if s.name.startswith("ms6:grid:") and s.name.endswith(":card")]
                self.assertEqual(len({round(s.left / 360000) for s in cards}), expected_cols)

    def test_cols3v_draws_cards_images_text_and_applies_font(self):
        image = self.root / "pic.png"
        from PIL import Image
        Image.new("RGB", (20, 20), "red").save(image)
        rows = "\n".join(f"- ![pic](pic.png) | Title {i} | Body {i}" for i in range(3))
        _, slide = self.render(self.qmd_text(f"::: {{.cols3v}}\n{rows}\n:::"))
        shapes = self.named(slide)
        self.assertIn("ms6:cols3v:2:card", shapes)
        self.assertIn("ms6:cols3v:2:image", shapes)
        self.assertIn("ms6:cols3v:2:title", shapes)
        title_run = shapes["ms6:cols3v:2:title"].text_frame.paragraphs[0].runs[0]
        self.assertEqual(title_run.font.size.pt, 21)
        self.assertTrue(title_run.font.bold)

    def test_flowv_has_n_minus_one_native_arrows(self):
        rows = "\n".join(f"- Step {i} | Details" for i in range(4))
        _, slide = self.render(self.qmd_text(f"::: {{.flowv}}\n{rows}\n:::"))
        arrows = [s for s in slide.shapes if s.name.endswith(":arrow")]
        self.assertEqual(len(arrows), 3)
        for count, expected_cards, should_warn in ((1, 1, True), (7, 6, True)):
            self.pptx.unlink()
            prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
            rows = "\n".join(f"- Step {i} | Details" for i in range(count))
            output, slide = self.render(self.qmd_text(f"::: {{.flowv}}\n{rows}\n:::"))
            self.assertEqual(sum(s.name.endswith(":bar") for s in slide.shapes), expected_cards)
            self.assertEqual("flowv accepts 2 to 6 elements" in output, should_warn)

    def test_horizontal_flow_arrows_are_between_cards_and_cols3h_slash_splits(self):
        style = STYLE + """
cols3h { gap-x: 0.8cm; }
cols3h.bar { x: 0cm; y: 0cm; w: 5cm; h: 4cm; }
cols3h.title { x: 0.2cm; y: 0.2cm; w: 4cm; h: 0.5cm; }
cols3h.body { x: 0.2cm; y: 1cm; w: 4cm; h: 2cm; }
cols3h.image { x: 0.2cm; y: 0.8cm; w: 1cm; h: 1cm; }
flowh { gap-x: 0.8cm; }
flowh.card { x: 0cm; y: 0cm; w: 5cm; h: 4cm; }
flowh.title { x: 0.2cm; y: 0.2cm; w: 4cm; h: 0.5cm; }
flowh.body { x: 0.2cm; y: 1cm; w: 4cm; h: 2cm; }
flowh.arrow { x: 2cm; y: 1cm; w: 0.8cm; h: 0.5cm; fill: #222222; }
"""
        rows = "- One | First / Second\n- Two | Body\n- Three | Body"
        _, slide = self.render(self.qmd_text(f"::: {{.cols3h}}\n{rows}\n:::"), style)
        body = self.named(slide)["ms6:cols3h:1:body"]
        self.assertEqual(len(body.text_frame.paragraphs), 2)
        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        _, slide = self.render(self.qmd_text("::: {.flowh}\n- One | Body\n- Two | Body\n- Three | Body\n:::"), style)
        shapes = self.named(slide)
        self.assertEqual(sum(s.name.endswith(":arrow") for s in slide.shapes), 2)
        arrow = shapes["ms6:flowh:1:arrow"]
        first = shapes["ms6:flowh:1:card"]
        self.assertEqual(arrow.left, first.left + first.width)

    def test_cols3h_uses_three_full_width_stacked_bars_with_left_images(self):
        from PIL import Image
        Image.new("RGB", (20, 20), "red").save(self.root / "bar-image.png")
        style = STYLE + """
cols3h { gap-y: 0.4cm; }
cols3h.bar { x: 0cm; y: 0cm; w: 20cm; h: 3cm; fill: #EEEEEE; }
cols3h.image { x: 0.5cm; y: 0.5cm; w: 2cm; h: 2cm; }
cols3h.title { x: 3cm; y: 0.4cm; w: 8cm; h: 0.6cm; }
cols3h.body { x: 3cm; y: 1.2cm; w: 15cm; h: 1.5cm; }
"""
        rows = "\n".join(
            f"- ![photo](bar-image.png) | Title {i} | Body {i}" for i in range(3)
        )
        _, slide = self.render(self.qmd_text(f"::: {{.cols3h}}\n{rows}\n:::"), style)
        shapes = self.named(slide)
        bars = [shapes[f"ms6:cols3h:{i}:bar"] for i in range(1, 4)]
        self.assertEqual(len({bar.left for bar in bars}), 1)
        self.assertTrue(bars[0].top < bars[1].top < bars[2].top)
        self.assertTrue(all(bar.width == Cm(33.87 - 2 - 2) for bar in bars))
        for index in range(1, 4):
            self.assertLess(
                shapes[f"ms6:cols3h:{index}:image"].left,
                shapes[f"ms6:cols3h:{index}:title"].left,
            )

    def test_triangle_uses_three_corner_layout_and_three_cycle_arrows(self):
        style = STYLE + """
triangle { gap-x: 0.8cm; }
triangle.card { x: 0cm; y: 0cm; w: 5cm; h: 4cm; }
triangle.title { x: 0.2cm; y: 0.2cm; w: 4cm; h: 0.5cm; }
triangle.body { x: 0.2cm; y: 1cm; w: 4cm; h: 2cm; }
triangle.arrow { x: 2cm; y: 1cm; w: 0.8cm; h: 0.5cm; fill: #222222; }
"""
        qmd = self.qmd_text("::: {.triangle}\n- One | A\n- Two | B\n- Three | C\n:::")
        _, slide = self.render(qmd, style)
        shapes = self.named(slide)
        cards = [shapes[f"ms6:triangle:{i}:card"] for i in range(1, 4)]
        self.assertEqual(len(cards), 3)
        centers = [
            (card.left + card.width / 2, card.top + card.height / 2)
            for card in cards
        ]
        self.assertLess(cards[0].top, cards[1].top)
        self.assertLess(cards[0].top, cards[2].top)
        self.assertAlmostEqual(centers[0][0], (centers[1][0] + centers[2][0]) / 2, delta=Cm(1))
        self.assertLess(centers[1][0], centers[2][0])
        self.assertEqual(sum(s.name.endswith(":arrow") for s in slide.shapes), 3)
        for index, (start_index, end_index) in enumerate(((0, 1), (1, 2), (2, 0)), start=1):
            arrow = shapes[f"ms6:triangle:{index}:arrow"]
            midpoint = (
                (centers[start_index][0] + centers[end_index][0]) / 2,
                (centers[start_index][1] + centers[end_index][1]) / 2,
            )
            arrow_center = (arrow.left + arrow.width / 2, arrow.top + arrow.height / 2)
            self.assertAlmostEqual(arrow_center[0], midpoint[0], delta=Cm(0.5))
            self.assertAlmostEqual(arrow_center[1], midpoint[1], delta=Cm(0.5))
            expected_angle = math.degrees(math.atan2(
                centers[end_index][1] - centers[start_index][1],
                centers[end_index][0] - centers[start_index][0],
            )) % 360
            self.assertAlmostEqual(arrow.rotation % 360, expected_angle, delta=2)

    def test_triangle_inner_role_negative_xy_is_clamped_to_card(self):
        style = STYLE + """
triangle { gap-x: 0.8cm; }
triangle.card { x: 0cm; y: 0cm; w: 5cm; h: 4cm; }
triangle.title { x: -0.5cm; y: -0.2cm; w: 4cm; h: 1cm; }
triangle.body { x: 0.2cm; y: 1cm; w: 4cm; h: 2cm; }
triangle.arrow { x: 2cm; y: 1cm; w: 0.8cm; h: 0.5cm; fill: #222222; }
"""
        output, slide = self.render(self.qmd_text(
            "::: {.triangle}\n- One | A\n- Two | B\n- Three | C\n:::"), style)
        shapes = self.named(slide)
        card = shapes["ms6:triangle:1:card"]
        title = shapes["ms6:triangle:1:title"]
        self.assertGreaterEqual(title.left, card.left)
        self.assertGreaterEqual(title.top, card.top)
        self.assertLessEqual(title.left + title.width, card.left + card.width)
        self.assertLessEqual(title.top + title.height, card.top + card.height)
        self.assertIn("title role clipped to fit its frame", output)

    def test_fixed_count_warning_and_missing_inner_role_warning(self):
        qmd = self.qmd_text("::: {.cols3v}\n- One | A\n- Two | B\n:::")
        output, slide = self.render(qmd)
        self.assertIn("expected 3 elements", output)
        self.assertEqual(sum(s.name.endswith(":card") for s in slide.shapes), 2)
        minimal = STYLE.replace("grid.icon { x: 0.5cm; y: 0.5cm; w: 1cm; h: 1cm; }\n", "")
        output, slide = self.render(self.qmd_text("::: {.grid}\n- ![icon](missing.png) | Title | Body\n- B | C\n:::"), minimal)
        self.assertIn("role icon lacks x/y/w/h; role omitted", output)
        self.assertNotIn("ms6:grid:1:icon", self.named(slide))

    def test_compare_has_divider_and_both_headings(self):
        from PIL import Image
        Image.new("RGB", (20, 20), "blue").save(self.root / "compare.png")
        content = "::: {.compare}\n### Left\n- One\n![visual](compare.png)\n### Right\n- Two\n![visual](compare.png)\n:::\n"
        _, slide = self.render(self.qmd_text(content))
        shapes = self.named(slide)
        self.assertIn("ms6:compare:divider", shapes)
        self.assertIn("ms6:compare:1:body", shapes)
        self.assertIn("ms6:compare:1:image", shapes)
        self.assertIn("ms6:compare:2:image", shapes)
        self.assertEqual(shapes["ms6:compare:1:body"].text, "One")
        divider = shapes["ms6:compare:divider"]
        self.assertAlmostEqual(divider.left / 360000, 16.9, delta=0.2)
        self.assertLess(shapes["ms6:compare:1:image"].left + shapes["ms6:compare:1:image"].width, divider.left)
        self.assertGreater(shapes["ms6:compare:2:image"].left, divider.left + divider.width)
        default_heading_style = STYLE.replace(
            "font-size: 24pt; font-bold: true;", ""
        )
        _, slide = self.render(self.qmd_text(content), default_heading_style)
        heading = self.named(slide)["ms6:compare:1:heading"].text_frame.paragraphs[0].runs[0]
        self.assertEqual(heading.font.size.pt, 24)
        self.assertTrue(heading.font.bold)
        texts = [s.text for s in slide.shapes if s.has_text_frame]
        self.assertIn("Left", texts)
        self.assertIn("Right", texts)

    def test_automatic_band_requires_band_text_and_respects_suppression(self):
        part = "::: {.grid}\n- A | B\n- C | D\n:::\n"
        _, slide = self.render(self.qmd_text(part))
        self.assertNotIn("ms6:band:band", self.named(slide))
        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        _, slide = self.render(self.qmd_text(part, '## Sample {band-text="Key point"}'))
        shapes = self.named(slide)
        self.assertIn("ms6:band:band", shapes)
        self.assertEqual(shapes["ms6:band:text"].text, "Key point")
        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        _, slide = self.render(self.qmd_text(part, '## Sample {band-text="Key point" band=false}'))
        self.assertNotIn("ms6:band:band", self.named(slide))

    def test_band_text_and_explicit_band_use_aggregate_names(self):
        qmd = self.qmd_text("::: {.grid}\n- A | B\n- C | D\n:::", '## Sample {band-text="Takeaway"}')
        _, slide = self.render(qmd)
        shapes = self.named(slide)
        self.assertIn("ms6:band:band", shapes)
        self.assertIn("ms6:band:text", shapes)
        self.assertEqual(shapes["ms6:band:text"].text, "Takeaway")
        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        _, slide = self.render(self.qmd_text("Ordinary slide text.", '## Sample {band-text="Ordinary takeaway"}'))
        shapes = self.named(slide)
        self.assertIn("ms6:band:band", shapes)
        self.assertEqual(shapes["ms6:band:text"].text, "Ordinary takeaway")
        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        _, slide = self.render(self.qmd_text("::: {.band}\nSummary\n:::\n"))
        self.assertIn("ms6:band:band", self.named(slide))
        self.assertIn("ms6:band:text", self.named(slide))

    def test_role_selector_only_compare_and_band_are_usable_with_frame(self):
        compare_style = """frame { margin-left: 1cm; }
compare.divider { x: 16cm; y: 0cm; w: 0.1cm; h: 8cm; }
"""
        compare_qmd = self.qmd_text("::: {.compare}\n### Left\n- A\n### Right\n- B\n:::")
        _, slide = self.render(compare_qmd, compare_style)
        self.assertIn("ms6:compare:divider", self.named(slide))
        self.style.write_text(compare_style, encoding="utf-8")
        self.qmd.write_text(compare_qmd, encoding="utf-8")
        prepared_qmd = self.root / "prepared.qmd"
        subprocess.run(
            [sys.executable, "scripts/prepare-qmd-for-pptx.py", "--input", str(self.qmd),
             "--output", str(prepared_qmd)],
            check=True, capture_output=True,
        )
        self.assertNotIn("### Left", prepared_qmd.read_text(encoding="utf-8"))

        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        band_style = """frame { margin-left: 1cm; }
band.band { x: 1cm; y: 1cm; w: 20cm; h: 1cm; fill: #FFCC00; }
"""
        band_qmd = self.qmd_text("::: {.band}\nSummary\n:::")
        _, slide = self.render(band_qmd, band_style)
        self.assertIn("ms6:band:band", self.named(slide))
        self.style.write_text(band_style, encoding="utf-8")
        self.qmd.write_text(band_qmd, encoding="utf-8")
        subprocess.run(
            [sys.executable, "scripts/prepare-qmd-for-pptx.py", "--input", str(self.qmd),
             "--output", str(prepared_qmd)],
            check=True, capture_output=True,
        )
        self.assertNotIn("Summary", prepared_qmd.read_text(encoding="utf-8"))

        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        output, slide = self.render(compare_qmd, "frame { margin-left: 1cm; }\n")
        self.assertNotIn("ms6:compare:divider", self.named(slide))
        self.assertIn("compare", output)

    def test_theme_fill_applies_theme_color_and_brightness(self):
        style = STYLE + """
band.band { x: 0cm; y: 0cm; w: 25cm; h: 1cm; fill: theme:accent3@0.60; }
"""
        _, slide = self.render(self.qmd_text("::: {.band}\nSummary\n:::"), style)
        band = self.named(slide)["ms6:band:band"]
        self.assertEqual(band.fill.fore_color.theme_color, MSO_THEME_COLOR.ACCENT_3)
        self.assertAlmostEqual(band.fill.fore_color.brightness, 0.60, places=2)

    def test_wrapped_title_pushes_body_below_estimated_title_height(self):
        style = STYLE.replace(
            "grid.title { x: 0.4cm; y: 0.4cm; w: 7cm; h: 0.8cm;",
            "grid.title { x: 0.4cm; y: 0.4cm; w: 2cm; h: 0.5cm;",
        ).replace("font-size: 20pt;", "font-size: 10pt;")
        short_qmd = self.qmd_text("::: {.grid}\n- OK | Body\n- Other | Body\n:::")
        _, short_slide = self.render(short_qmd, style)
        short_body_y = self.named(short_slide)["ms6:grid:1:body"].top

        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        long_title = "A" * 44
        long_qmd = self.qmd_text(f"::: {{.grid}}\n- {long_title} | Body\n- Other | Body\n:::")
        _, long_slide = self.render(long_qmd, style)
        shapes = self.named(long_slide)
        title = shapes["ms6:grid:1:title"]
        body = shapes["ms6:grid:1:body"]
        self.assertGreater(body.top, short_body_y)

        font_cm = Cm(10 / 72 * 2.54)
        text_width = len(long_title) * font_cm * 0.5
        estimated_lines = (text_width + Cm(2) - 1) // Cm(2)
        line_height = font_cm * 1.2
        self.assertGreater(estimated_lines, 1)
        self.assertGreaterEqual(body.top, title.top + estimated_lines * line_height)

    def test_lower_role_shift_past_frame_is_clipped_and_omitted(self):
        style = STYLE.replace(
            "grid.title { x: 0.4cm; y: 0.4cm; w: 7cm; h: 0.8cm;",
            "grid.title { x: 0.4cm; y: 0.4cm; w: 0.5cm; h: 0.2cm;",
        )
        qmd = self.qmd_text(f"::: {{.grid}}\n- {'A' * 300} | Body\n- Other | Body\n:::")
        output, slide = self.render(qmd, style)

        self.assertNotIn("ms6:grid:1:body", self.named(slide))
        self.assertIn("body shifted below its frame and was clipped", output)

    def test_two_parts_are_stacked_in_baseline_height_ratio(self):
        body = "::: {.grid}\n- A | B\n- C | D\n:::\n\n::: {.cols3v}\n- A | T | B\n- B | T | B\n- C | T | B\n:::"
        _, slide = self.render(self.qmd_text(body))
        shapes = self.named(slide)
        first = shapes["ms6:grid:1:card"]
        second = shapes["ms6:cols3v:1:card"]
        self.assertLess(first.top, second.top)
        self.assertAlmostEqual(first.height / second.height, 6 / 8, delta=0.15)

    def test_unknown_pattern_warns_and_stays_in_intermediate_content(self):
        parsed = parse_qmd(self.qmd_text("::: {.nope}\nhello\n:::"))
        self.assertEqual(parsed[0].patterns[0].part, "nope")
        output, _ = self.render(self.qmd_text("::: {.nope}\nhello\n:::"))
        self.assertIn("slide 1 nope", output)

    def test_missing_image_warns_and_continues(self):
        output, slide = self.render(self.qmd_text("::: {.cols3v}\n- ![x](missing.png) | T | B\n- ![x](missing.png) | T | B\n- ![x](missing.png) | T | B\n:::"))
        self.assertIn("image not found: missing.png", output)
        self.assertIn("ms6:cols3v:1:card", self.named(slide))

    def test_missing_frame_part_and_role_dimensions_follow_fallback_rules(self):
        qmd = self.qmd_text("::: {.grid}\n- A | B\n- C | D\n:::")
        output, _ = self.render(qmd, "grid { gap-x: 0.8cm; }\ngrid.card { x: 0cm; y: 0cm; h: 5cm; }\n")
        self.assertIn("frame selector is missing", output)
        output, _ = self.render(qmd, "frame { margin-left: 1cm; }\n")
        self.assertIn("selector", output)
        broken = "frame { margin-left: 1cm; }\ngrid { gap-x: 0.8cm; }\ngrid.card { x: 0cm; y: 0cm; h: 5cm; }\n"
        output, _ = self.render(qmd, broken)
        self.assertIn("frame geometry is missing", output)
        no_frame = "grid { gap-x: 0.8cm; }\ngrid.card { x: 0cm; y: 0cm; w: 8cm; h: 6cm; }\nband { gap-x: 0.8cm; }\nband.band { x: 0cm; y: 0cm; w: 25cm; h: 1cm; fill: #FFCC00; }\n"
        output, slide = self.render(qmd, no_frame)
        self.assertIn("frame selector is missing", output)
        self.assertNotIn("ms6:band:band", self.named(slide))

    def test_missing_properties_use_defaults(self):
        qmd = self.qmd_text("::: {.grid}\n- A | B\n- C | D\n:::")
        minimal = """frame { margin-left: 1cm; }
grid { gap-x: 0.8cm; }
grid.card { x: 0cm; y: 0cm; w: 8cm; h: 6cm; }
grid.title { x: 0cm; y: 0cm; w: 7cm; h: 1cm; }
grid.body { x: 0cm; y: 1cm; w: 7cm; h: 4cm; }
"""
        _, slide = self.render(qmd, minimal)
        card = self.named(slide)["ms6:grid:1:card"]
        self.assertNotEqual(card.fill.type, 1)  # MSO_FILL.SOLID
        title = self.named(slide)["ms6:grid:1:title"].text_frame.paragraphs[0].runs[0]
        self.assertEqual(title.font.size.pt, 28)
        self.assertTrue(title.font.bold)
        self.assertIsNone(title.font.name)
        self.assertIsNone(title.font.color.type)
        self.assertEqual(title._parent.alignment, 1)  # PP_ALIGN.LEFT
        card = self.named(slide)["ms6:grid:1:card"]
        self.assertNotEqual(card.line.fill.type, 1)  # no solid line without border-width
        self.assertEqual(card.auto_shape_type, MSO_AUTO_SHAPE_TYPE.RECTANGLE)  # radius defaults to zero
        body = self.named(slide)["ms6:grid:1:body"].text_frame.paragraphs[0].runs[0]
        self.assertEqual(body.font.size.pt, 18)
        self.assertFalse(body.font.bold)
        card_data = minimal + "grid.card { x: 0cm; y: 0cm; w: 8cm; h: 6cm; border-width: 1pt; }\n"
        _, bordered_slide = self.render(qmd, card_data)
        card = self.named(bordered_slide)["ms6:grid:1:card"]
        self.assertEqual(str(card.line.color.rgb), "404040")

    def test_generated_shapes_keep_template_theme_and_master(self):
        with zipfile.ZipFile(self.pptx) as archive:
            theme_before = archive.read("ppt/theme/theme1.xml")
        _, slide = self.render(self.qmd_text("::: {.grid}\n- A | B\n- C | D\n:::"))
        self.assertEqual(len(Presentation(self.pptx).slide_masters), 1)
        with zipfile.ZipFile(self.pptx) as archive:
            self.assertEqual(archive.read("ppt/theme/theme1.xml"), theme_before)
        before = self.pptx.read_bytes()
        self.qmd.write_text(self.qmd_text("Ordinary paragraph."), encoding="utf-8")
        generate(self.pptx, self.qmd, self.style)
        self.assertEqual(self.pptx.read_bytes(), before)

    def test_postprocess_pipeline_reconnects_m6_pattern_generation(self):
        slide_id = "slide-00000000-0000-4000-8000-000000000001"
        document_id = "document-00000000-0000-4000-8000-000000000001"
        self.root.joinpath("deck.qmd").write_text(
            f'## Sample {{slide-id="{slide_id}"}}\n\n::: {{.grid}}\n- A | B\n- C | D\n:::\n',
            encoding="utf-8",
        )
        assets = self.root / "deck.assets.json"
        assets.write_text(json.dumps({"schemaVersion": 2, "documentId": document_id, "slideSize": None, "elements": []}), encoding="utf-8")
        subprocess.run([sys.executable, "scripts/postprocess-pptx.py", "--pptx", str(self.pptx),
                        "--assets", str(assets), "--qmd", str(self.root / "deck.qmd")],
                       check=True, capture_output=True)
        processed = Presentation(str(self.pptx)).slides[0]
        named = self.named(processed)
        self.assertIn("ms6:grid:1:card", named)
        self.assertIn("A", " ".join(shape.text for shape in processed.shapes if shape.has_text_frame))

    def test_slidegen_new_copies_template_siblings(self):
        templates = Path("templates/pptx").resolve()
        projects = Path("projects").resolve()
        project_name = f"m6b-copy-test-{uuid.uuid4().hex}"
        project_dir = projects / project_name
        shim_dir = self.root / "commands"
        shim_dir.mkdir()
        if os.name == "nt":
            (shim_dir / "code.cmd").write_text("@echo off\r\n", encoding="ascii")
        else:
            code = shim_dir / "code"
            code.write_text("#!/bin/sh\nexit 0\n", encoding="ascii")
            code.chmod(0o755)
        env = os.environ.copy()
        env["PATH"] = str(shim_dir) + os.pathsep + env.get("PATH", "")
        try:
            with tempfile.TemporaryDirectory(prefix=".m6b-template-", dir=templates) as temp_template:
                template_dir = Path(temp_template)
                (template_dir / "sample.qmd").write_text("---\ntitle: {{TITLE}}\n---\n", encoding="utf-8")
                (template_dir / "style.css").write_text("frame { margin-left: 1cm; }\n", encoding="utf-8")
                (template_dir / "deck.pptx").write_bytes(b"template-deck")
                subprocess.run(["node", "cli/slidegen.js", "new", project_name, "--type", "pptx",
                                "--template", template_dir.name], cwd=Path.cwd(), env=env,
                               check=True, capture_output=True)
                self.assertTrue((project_dir / "style.css").is_file())
                self.assertEqual((project_dir / "deck.pptx").read_bytes(), b"template-deck")
                self.assertTrue((project_dir / f"{project_name}_pptx.qmd").is_file())
                (template_dir / "style.css").write_text("frame { margin-left: 9cm; }\n", encoding="utf-8")
                (template_dir / "deck.pptx").write_bytes(b"updated-template")
                repeated = subprocess.run(["node", "cli/slidegen.js", "new", project_name, "--type", "pptx",
                                           "--template", template_dir.name], cwd=Path.cwd(), env=env,
                                          check=False, capture_output=True)
                self.assertNotEqual(repeated.returncode, 0)
                self.assertEqual((project_dir / "style.css").read_text(encoding="utf-8"), "frame { margin-left: 1cm; }\n")
                self.assertEqual((project_dir / "deck.pptx").read_bytes(), b"template-deck")
        finally:
            resolved = project_dir.resolve()
            if resolved.parent == projects and project_name.startswith("m6b-copy-test-") and project_dir.exists():
                shutil.rmtree(project_dir)

    def test_inner_role_offset_is_preserved_and_size_is_clipped(self):
        style = STYLE.replace(
            "grid.title { x: 0.4cm; y: 0.4cm; w: 7cm; h: 0.8cm;",
            "grid.title { x: 6cm; y: 4cm; w: 7cm; h: 3cm;",
        )
        rows = "\n".join(f"- T{i} | B{i}" for i in range(4))
        output, slide = self.render(self.qmd_text(f"::: {{.grid cols=4}}\n{rows}\n:::"), style)
        shapes = self.named(slide)
        card = shapes["ms6:grid:1:card"]
        title = shapes["ms6:grid:1:title"]
        self.assertEqual(title.left, card.left + Cm(6))
        self.assertEqual(title.top, card.top + Cm(4))
        self.assertEqual(title.left + title.width, card.left + card.width)
        self.assertIn("title role clipped", output)

    def test_negative_inner_role_offset_is_clamped_on_left_and_remains_inside_card(self):
        style = STYLE.replace(
            "cols3v.body { x: 0.4cm; y: 4cm; w: 7cm; h: 3cm;",
            "cols3v.body { x: -1.07cm; y: 4cm; w: 7cm; h: 3cm;",
        )
        rows = "\n".join(f"- T{i} | Body" for i in range(3))
        output, slide = self.render(self.qmd_text(f"::: {{.cols3v}}\n{rows}\n:::"), style)
        shapes = self.named(slide)
        card = shapes["ms6:cols3v:1:card"]
        body = shapes["ms6:cols3v:1:body"]
        self.assertGreaterEqual(body.left, card.left)
        self.assertLessEqual(body.left + body.width, card.left + card.width)
        self.assertIn("body role clipped to fit its frame", output)

    def test_box_clamp_intersects_each_edge_and_rejects_disjoint_boxes(self):
        bounds = (10, 10, 100, 100)
        self.assertEqual(clamp_box((5, 20, 20, 10), bounds), (10, 20, 15, 10))
        self.assertEqual(clamp_box((20, 5, 10, 20), bounds), (20, 10, 10, 15))
        self.assertEqual(clamp_box((105, 20, 20, 10), bounds), (105, 20, 5, 10))
        self.assertEqual(clamp_box((20, 105, 10, 20), bounds), (20, 105, 10, 5))
        self.assertIsNone(clamp_box((200, 200, 10, 10), bounds))

    def test_generated_textboxes_use_top_anchor_without_sp_autofit(self):
        _, slide = self.render(self.qmd_text("::: {.grid}\n- Title | Body\n- Second | More body\n:::"))
        textboxes = [shape for shape in slide.shapes if shape.name.endswith((":title", ":heading", ":body", ":text"))]
        self.assertTrue(textboxes)
        for shape in textboxes:
            body_pr = shape._element.txBody.bodyPr
            self.assertEqual(body_pr.get("anchor"), "t")
            self.assertNotIn("spAutoFit", body_pr.xml)

    def test_compare_image_is_clipped_to_stacked_part_allocation_after_body_wrap(self):
        from PIL import Image

        Image.new("RGB", (20, 20), "blue").save(self.root / "compare.png")
        long_body = "A" * 200
        body = (
            f"::: {{.compare}}\n### Left\n- {long_body}\n![visual](compare.png)\n"
            "### Right\n- Short\n![visual](compare.png)\n:::\n\n"
            "::: {.grid}\n- A | B\n- C | D\n:::\n"
        )
        output, slide = self.render(self.qmd_text(body))
        shapes = self.named(slide)
        divider = shapes["ms6:compare:divider"]
        image = shapes["ms6:compare:1:image"]
        self.assertLessEqual(image.top, divider.top + divider.height)
        self.assertLessEqual(image.top + image.height, divider.top + divider.height)
        self.assertIn("image role clipped to fit its column", output)

    def test_gap_defaults_to_point_eight_and_missing_style_preserves_qmd(self):
        no_gaps = STYLE.replace("gap-y: 0.5cm;", "")
        self.assertEqual(parse_style(no_gaps)["grid"].get("gap-y", 0.8), 0.8)
        no_grid_gap = STYLE.replace("grid { gap-x: 0.5cm; gap-y: 0.5cm; }", "grid { radius: 0; }")
        four = "- A | B\n- C | D\n- E | F\n- G | H"
        _, gap_slide = self.render(self.qmd_text(f"::: {{.grid}}\n{four}\n:::"), no_grid_gap)
        gap_cards = sorted((s for s in gap_slide.shapes if s.name.startswith("ms6:grid:") and s.name.endswith(":card")), key=lambda s: (s.top, s.left))
        self.assertEqual(gap_cards[1].left - (gap_cards[0].left + gap_cards[0].width), Cm(0.8))
        lower = min(s.top for s in gap_cards if s.top > min(card.top for card in gap_cards))
        upper = max(s.top for s in gap_cards if s.top < lower)
        upper_card = next(s for s in gap_cards if s.top == upper)
        self.assertEqual(lower - (upper_card.top + upper_card.height), Cm(0.8))
        self.pptx.unlink()
        prs = Presentation(); prs.slide_width = Cm(33.87); prs.slide_height = Cm(19.05); prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.pptx)
        self.style.unlink()
        source = self.qmd_text("::: {.compare}\n### Left\n![chart](img/chart.png)\n### Right\n- Value\n:::")
        output, slide = self.render(source)
        self.assertIn("frame selector is missing", output)
        self.assertEqual(len(slide.shapes), 0)
        rendered = self.root / "render.qmd"
        subprocess.run([sys.executable, "scripts/prepare-qmd-for-pptx.py", "--input", str(self.qmd),
                        "--output", str(rendered)], check=True, capture_output=True)
        self.assertIn("![chart](img/chart.png)", rendered.read_text(encoding="utf-8"))
        self.qmd.write_text(self.qmd_text("::: {.grid}\n- ![chart](img/chart.png) | Title | Body\n:::\n"), encoding="utf-8")
        self.style.write_text("frame { margin-left: 1cm; }\ngrid.card { x: 0cm; y: 0cm; w: 8cm; h: 6cm; }\n", encoding="utf-8")
        subprocess.run([sys.executable, "scripts/prepare-qmd-for-pptx.py", "--input", str(self.qmd),
                        "--output", str(rendered)], check=True, capture_output=True)
        self.assertNotIn("- ![chart](img/chart.png) | Title | Body", rendered.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
