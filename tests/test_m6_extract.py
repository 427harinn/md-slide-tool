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
        self.assertEqual(title["w"], 5.0)  # title placeholder is the first instance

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
        self.assertNotIn("fill", style["band.band"])
        self.assertNotIn("font-color", style["band.text"])
        self.assertIn("テーマ色のため省略", report)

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
