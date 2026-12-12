import hashlib
import re
import subprocess
import unittest
import uuid
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
CLI = ROOT / "cli" / "slidegen.js"
TEMPLATE_ROOT = ROOT / "mcp" / "templates"


class TemplateNewCommandTests(unittest.TestCase):
    def setUp(self):
        self.template_id = f"test_distribution_{uuid.uuid4().hex[:12]}"
        self.destination = TEMPLATE_ROOT / self.template_id
        self.assertFalse(self.destination.exists())

    def tearDown(self):
        if self.destination.exists():
            import shutil
            shutil.rmtree(self.destination)

    def run_cli(self, *arguments):
        return subprocess.run(
            ["node", str(CLI), *arguments],
            cwd=ROOT,
            text=True,
            capture_output=True,
            check=False,
        )

    def test_new_copies_four_slide_reference_and_refuses_overwrite(self):
        created = self.run_cli("template", "new", self.template_id)
        self.assertEqual(created.returncode, 0, created.stderr)

        source = TEMPLATE_ROOT / "waves_blue"
        deck = self.destination / "template.pptx"
        style = self.destination / "style.css"
        self.assertEqual(deck.read_bytes(), (source / "sample_template.pptx").read_bytes())
        self.assertEqual(style.read_bytes(), (source / "style.css").read_bytes())
        with zipfile.ZipFile(deck) as archive:
            slides = [name for name in archive.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)]
        self.assertEqual(len(slides), 4)

        before = {
            "deck": hashlib.sha256(deck.read_bytes()).hexdigest(),
            "style": hashlib.sha256(style.read_bytes()).hexdigest(),
        }
        duplicate = self.run_cli("template", "new", self.template_id)
        self.assertNotEqual(duplicate.returncode, 0)
        self.assertEqual(before["deck"], hashlib.sha256(deck.read_bytes()).hexdigest())
        self.assertEqual(before["style"], hashlib.sha256(style.read_bytes()).hexdigest())

    def test_new_rejects_invalid_or_traversal_ids(self):
        for template_id in ("../unsafe", "Uppercase", "9starts-with-digit"):
            with self.subTest(template_id=template_id):
                result = self.run_cli("template", "new", template_id)
                self.assertNotEqual(result.returncode, 0)
        self.assertFalse((ROOT / "mcp" / "unsafe").exists())


if __name__ == "__main__":
    unittest.main()
