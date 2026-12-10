import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "prepare-qmd-for-pptx.py"
SPEC = importlib.util.spec_from_file_location("prepare_qmd_for_pptx", SCRIPT)
PREPARE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(PREPARE)


class PrepareQmdEscapeTests(unittest.TestCase):
    def test_image_row_is_omitted_from_render_input_without_losing_body(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            qmd = root / "deck.qmd"
            render_qmd = root / ".deck.render.qmd"
            source = (
                "---\ntitle: Deck\n---\n\n"
                '## Edited \\*title\\* {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\n'
                "Body before the image.\n"
                "![caption](images/picture.png) {place=right}\n"
                "Body after the image.\n"
            )
            qmd.write_text(source, encoding="utf-8")

            with patch.object(sys, "argv", [str(SCRIPT), "--input", str(qmd), "--output", str(render_qmd)]):
                self.assertEqual(PREPARE.main(), 0)

            rendered = render_qmd.read_text(encoding="utf-8")
            self.assertEqual(qmd.read_text(encoding="utf-8"), source)
            self.assertIn("Body before the image.", rendered)
            self.assertIn("Body after the image.", rendered)
            self.assertNotIn("![caption]", rendered)
            self.assertNotIn("images/picture.png", rendered)

    def test_slot_is_removed_even_when_style_does_not_define_it(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            qmd = root / "deck.qmd"
            render_qmd = root / ".deck.render.qmd"
            source = "## One\n::: {.slot name=\"diagram.png\" x=\"2\" y=\"3\" w=\"5\" h=\"4\"}\nDiagram description\n:::\n"
            qmd.write_text(source, encoding="utf-8")

            with patch.object(sys, "argv", [str(SCRIPT), "--input", str(qmd), "--output", str(render_qmd)]):
                self.assertEqual(PREPARE.main(), 0)

            updated_source = qmd.read_text(encoding="utf-8")
            self.assertIn("slide-id=", updated_source)
            self.assertIn(".slot name=\"diagram.png\"", updated_source)
            self.assertIn("Diagram description", updated_source)
            self.assertNotIn(".slot", render_qmd.read_text(encoding="utf-8"))
            self.assertNotIn("Diagram description", render_qmd.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
