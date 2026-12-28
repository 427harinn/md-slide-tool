import re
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

    def test_human_readable_slide_ids_are_replaced_warned_and_stable(self):
        source = (
            '## Cover {slide-id="cover" custom="keep"}\n\nBody\n\n'
            '## Goals {slide-id="slide-01"}\n\n'
            '## Keep {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}\n\n'
            '## Again {slide-id="cover"}\n'
        )
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            qmd = work / "deck.qmd"
            qmd.write_text(source, encoding="utf-8")
            first = run_prepare(qmd, work)
            self.assertEqual(first.returncode, 0, first.stderr)
            self.assertIn('slide 1 (\'Cover\') slide-id "cover" -> "slide-', first.stdout)
            self.assertIn('slide 2 (\'Goals\') slide-id "slide-01" -> "slide-', first.stdout)
            self.assertIn("slide-idは省略してください（自動付与されます）", first.stdout)
            updated = qmd.read_text(encoding="utf-8")
            ids = re.findall(r'slide-id="([^"]+)"', updated)
            self.assertEqual(len(ids), 4)
            self.assertEqual(len(set(ids)), 4)
            for slide_id in ids:
                self.assertRegex(
                    slide_id,
                    r"^slide-[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$")
            self.assertIn('slide-id="slide-123e4567-e89b-42d3-a456-426614174000"', updated)
            self.assertIn('custom="keep"', updated)
            self.assertNotIn('slide-id="cover"', updated)
            second = run_prepare(qmd, work)
            self.assertEqual(second.returncode, 0, second.stderr)
            self.assertNotIn("M7-WARNING", second.stdout)
            self.assertEqual(qmd.read_text(encoding="utf-8"), updated)

    def test_legacy_replaces_only_real_slide_id_and_adds_missing_id_after_custom_value(self):
        source = (
            '## Cover {custom="example slide-id=cover" slide-id="cover"}\n\n'
            '## Goals {custom="example slide-id=cover"}\n'
        )
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            qmd = work / "deck.qmd"
            qmd.write_text(source, encoding="utf-8")
            first = run_prepare(qmd, work)
            self.assertEqual(first.returncode, 0, first.stderr)
            self.assertIn('slide 1 (\'Cover\') slide-id "cover" -> "slide-', first.stdout)
            updated = qmd.read_text(encoding="utf-8")
            self.assertIn('custom="example slide-id=cover"', updated)
            self.assertNotIn('slide-id="cover"', updated)
            ids = re.findall(r'slide-id="(slide-[0-9a-f-]{36})"', updated)
            self.assertEqual(len(ids), 2)
            self.assertEqual(len(set(ids)), 2)
            second = run_prepare(qmd, work)
            self.assertEqual(second.returncode, 0, second.stderr + second.stdout)
            self.assertNotIn("M7-WARNING", second.stdout)
            self.assertEqual(qmd.read_text(encoding="utf-8"), updated)

    def test_invalid_heading_attribute_and_duplicate_slide_id_fail_without_rewrite(self):
        cases = (
            '## A {slide-id="cover" slide-id="goals"}\n',
            '## A {slide-id= }\n',
            '## A {slide-id="cover"\n',
        )
        for source in cases:
            with self.subTest(source=source), tempfile.TemporaryDirectory() as directory:
                work = Path(directory)
                qmd = work / "deck.qmd"
                qmd.write_text(source, encoding="utf-8")
                result = run_prepare(qmd, work)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn("slide-id", result.stderr)
                self.assertEqual(qmd.read_text(encoding="utf-8"), source)

    def test_warning_ignores_heading_examples_in_code_and_body(self):
        source = (
            '## Actual\n\n'
            'Text {slide-id="cover"}\n\n'
            '```markdown\n## Example {slide-id="goals"}\n```\n'
        )
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            qmd = work / "deck.qmd"
            qmd.write_text(source, encoding="utf-8")
            result = run_prepare(qmd, work)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertNotIn("cover", result.stdout)
            self.assertNotIn("goals", result.stdout)
            self.assertEqual(result.stdout.count("M7-WARNING"), 0)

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
            self.assertIn("slide 1 (A)", result.stderr)
            self.assertIn("slide 2 (B)", result.stderr)
            self.assertIn("slide-idは省略してください（自動付与されます）", result.stderr)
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
