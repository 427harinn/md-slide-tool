from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
PREPARE = ROOT / "scripts" / "prepare-qmd-for-pptx.py"
POSTPROCESS = ROOT / "scripts" / "postprocess-pptx.py"


def run_prepare(qmd: Path, work: Path):
    return subprocess.run(
        [sys.executable, str(PREPARE), "--input", str(qmd), "--output", str(work / "render.qmd")],
        text=True, capture_output=True,
    )


class StableIdsAssetsTests(unittest.TestCase):
    def test_slide_ids_are_added_and_stay_stable_while_image_rows_are_preserved_only_in_source(self):
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            qmd = work / "deck.qmd"
            source = (
                "---\ntitle: Deck\n---\n\n## Keep this title\n\nBody exactly as written.\n\n"
                "```md\n## Example heading\n![Example](example.png){element-id=not-a-real-id}\n```\n\n"
                "![Alt caption](images/diagram.png){place=right}\n"
            )
            qmd.write_text(source, encoding="utf-8")
            first = run_prepare(qmd, work)
            self.assertEqual(first.returncode, 0, first.stderr)
            updated = qmd.read_text(encoding="utf-8")
            render_output = (work / "render.qmd").read_text(encoding="utf-8")
            self.assertIn("## Keep this title {slide-id=\"slide-", updated)
            self.assertIn("![Alt caption](images/diagram.png){place=right}", updated)
            self.assertIn("## Keep this title {slide-id=\"slide-", render_output)
            self.assertNotIn("images/diagram.png", render_output)
            self.assertIn("Body exactly as written.", updated)
            self.assertIn("![Example](example.png){element-id=not-a-real-id}", updated)
            slide_id = updated.split("slide-id=\"")[1].split("\"")[0]
            second = run_prepare(qmd, work)
            self.assertEqual(second.returncode, 0, second.stderr + second.stdout)
            self.assertIn(f'slide-id="{slide_id}"', qmd.read_text(encoding="utf-8"))

    def test_duplicate_slide_ids_fail_without_repair(self):
        duplicate = (
            '## A {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n'
            '## B {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n'
        )
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            qmd = work / "deck.qmd"
            qmd.write_text(duplicate, encoding="utf-8")
            result = run_prepare(qmd, work)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("duplicate", result.stderr)
            self.assertEqual(qmd.read_text(encoding="utf-8"), duplicate)

    def test_failed_pptx_processing_does_not_modify_existing_assets(self):
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            pptx = work / "broken.pptx"
            pptx.write_text("not a pptx", encoding="utf-8")
            qmd = work / "deck.qmd"
            qmd.write_text("## Slide {slide-id=\"slide-123e4567-e89b-42d3-a456-426614174000\"}\n", encoding="utf-8")
            assets = work / "deck.assets.json"
            original = '{"schemaVersion":1,"slideSize":{"width":1,"height":1,"unit":"emu"},"elements":[]}\n'
            assets.write_text(original, encoding="utf-8")
            result = subprocess.run(
                [sys.executable, str(POSTPROCESS), "--pptx", str(pptx), "--assets", str(assets), "--qmd", str(qmd)],
                text=True, capture_output=True,
            )
            self.assertNotEqual(result.returncode, 0)
            self.assertEqual(assets.read_text(encoding="utf-8"), original)


if __name__ == "__main__":
    unittest.main()
