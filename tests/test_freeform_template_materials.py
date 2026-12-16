import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

ROOT = Path(__file__).parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import freeform_pptx


class FreeformTemplateMaterialTests(unittest.TestCase):
    def _render(self, directory: Path, qmd_elements: str) -> Presentation:
        template = ROOT / "mcp" / "templates" / "company_blue" / "template.pptx"
        qmd = directory / "deck.qmd"
        qmd.write_text(
            "---\nmd-slide-tool-format: freeform-v1\nreference-doc: " + str(template).replace("\\", "/") +
            "\ntemplate-id: company_blue\n---\n\n## Slide\n\n```slide-elements\n" + qmd_elements + "\n```\n",
            encoding="utf-8",
        )
        output = directory / "deck.pptx"
        freeform_pptx.generate(output, qmd)
        return Presentation(str(output))

    def test_company_blue_card_and_arrow_defaults_match_template_materials(self):
        with tempfile.TemporaryDirectory() as temp:
            prs = self._render(Path(temp), """- id: card
  type: shape
  shape: round_rect
  x: 2
  y: 4
  w: 10
  h: 5
- id: arrow
  type: arrow
  x: 12
  y: 6
  w: 4
  h: 0
""")
            shapes = {shape.name: shape for shape in prs.slides[0].shapes if shape.name.startswith("mdst-freeform-")}
            card = shapes["mdst-freeform-card"]
            arrow = shapes["mdst-freeform-arrow"]
            self.assertEqual(card.fill.fore_color.rgb, RGBColor(255, 255, 255))
            self.assertEqual(card.line.color.rgb, RGBColor(0, 102, 255))
            self.assertAlmostEqual(card.line.width.pt, 4.5)
            self.assertEqual(arrow.auto_shape_type, MSO_SHAPE.RIGHT_ARROW)
            self.assertEqual(arrow.fill.fore_color.rgb, RGBColor(0, 102, 255))

    def test_explicit_card_and_arrow_styles_override_material_defaults(self):
        with tempfile.TemporaryDirectory() as temp:
            prs = self._render(Path(temp), """- id: card
  type: shape
  shape: round_rect
  x: 2
  y: 4
  w: 10
  h: 5
  fill: '#FF0000'
  line_color: '#00FF00'
  line_width: 2
- id: arrow
  type: arrow
  x: 12
  y: 6
  w: 4
  h: 0
  arrow_style: line
  color: '#FF0000'
""")
            shapes = {shape.name: shape for shape in prs.slides[0].shapes if shape.name.startswith("mdst-freeform-")}
            card = shapes["mdst-freeform-card"]
            arrow = shapes["mdst-freeform-arrow"]
            self.assertEqual(card.fill.fore_color.rgb, RGBColor(255, 0, 0))
            self.assertEqual(card.line.color.rgb, RGBColor(0, 255, 0))
            self.assertAlmostEqual(card.line.width.pt, 2)
            self.assertEqual(arrow.shape_type, 9)  # connector, not block auto-shape
            self.assertEqual(arrow.line.color.rgb, RGBColor(255, 0, 0))


if __name__ == "__main__":
    unittest.main()
