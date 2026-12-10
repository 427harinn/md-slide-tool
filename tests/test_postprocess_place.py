import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
SPEC = importlib.util.spec_from_file_location("postprocess_pptx", SCRIPTS / "postprocess-pptx.py")
POSTPROCESS = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(POSTPROCESS)
DOC = "document-123e4567-e89b-42d3-a456-426614174000"
SID = "slide-123e4567-e89b-42d3-a456-426614174001"
EID = "element-123e4567-e89b-42d3-a456-426614174002"


class LegacyImageAssetsTests(unittest.TestCase):
    def test_pipeline_ignores_saved_image_layouts_and_warns_for_qmd_image(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx = root / "deck.pptx"
            qmd = root / "deck.qmd"
            assets = root / "deck.assets.json"
            qmd.write_text(
                f'## Normal {{slide-id="{SID}"}}\n\nBody text stays.\n\n![Photo](missing.png) {{place=right}}\n',
                encoding="utf-8",
            )
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = "Normal"
            prs.save(pptx)
            assets.write_text(json.dumps({
                "schemaVersion": 2,
                "documentId": DOC,
                "slideSize": {"width": int(prs.slide_width), "height": int(prs.slide_height), "unit": "emu"},
                "elements": [{"slideId": SID, "elementId": EID, "type": "image", "path": "legacy.png",
                              "x": 100, "y": 100, "width": 200, "height": 200}],
            }), encoding="utf-8")

            with patch.object(sys, "argv", [str(SCRIPTS / "postprocess-pptx.py"),
                                             "--pptx", str(pptx), "--qmd", str(qmd), "--assets", str(assets)]), \
                    patch("builtins.print") as output:
                self.assertEqual(POSTPROCESS.main(), 0)
            messages = "\n".join(str(call.args[0]) for call in output.call_args_list)

            final_assets = json.loads(assets.read_text(encoding="utf-8"))
            self.assertEqual(final_assets["elements"], [])
            self.assertIn("画像記法は未対応です。画像はスロットで指定してください", messages)
            self.assertIn("missing.png", messages)
            self.assertEqual(Presentation(str(pptx)).slides[0].name, SID)
            self.assertIn("Body text stays.", qmd.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
