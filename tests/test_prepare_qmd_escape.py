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


if __name__ == "__main__":
    unittest.main()
