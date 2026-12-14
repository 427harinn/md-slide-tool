import hashlib
import json
import re
import shutil
import subprocess
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
CLI = ROOT / "cli" / "slidegen.js"
TEMPLATE_ROOT = ROOT / "mcp" / "templates"
SAMPLE_ROOT = TEMPLATE_ROOT / "_sample"


class TemplateNewCommandTests(unittest.TestCase):
    def setUp(self):
        self.template_id = f"test_distribution_{uuid.uuid4().hex[:12]}"
        self.destination = TEMPLATE_ROOT / self.template_id
        self.assertFalse(self.destination.exists())

    def tearDown(self):
        if self.destination.exists():
            shutil.rmtree(self.destination)

    def run_cli(self, *arguments, cli=CLI, cwd=ROOT):
        return subprocess.run(
            ["node", str(cli), *arguments],
            cwd=cwd,
            text=True,
            capture_output=True,
            check=False,
        )

    def test_vscode_task_uses_builtin_shell_and_existing_cli(self):
        tasks = json.loads((ROOT / ".vscode" / "tasks.json").read_text(encoding="utf-8"))
        task = next(task for task in tasks["tasks"] if task["label"] == "Slidegen Template New")

        self.assertEqual(task["type"], "shell")
        self.assertNotEqual(task["type"], "mdSlideToolTemplate")
        self.assertEqual(task["command"], "powershell.exe")
        self.assertTrue(any("scripts/new-template-open.ps1" in argument for argument in task["args"]))
        self.assertEqual(task["args"][-1], "${input:templateId}")

        helper = (ROOT / "scripts" / "new-template-open.ps1").read_text(encoding="utf-8")
        self.assertIn('"template" "new" $TemplateId', helper)
        self.assertIn("if ($CliExitCode -ne 0)", helper)
        self.assertIn('if (-not (Test-Path -LiteralPath $PptxPath -PathType Leaf))', helper)
        self.assertIn("Start-Process -FilePath $PowerPointPath", helper)

        project_task = next(task for task in tasks["tasks"] if task["label"] == "Slidegen New")
        self.assertEqual(project_task["command"], "node")
        self.assertEqual(project_task["args"][:2], ["${workspaceFolder}/cli/slidegen.js", "new"])
        inputs = {item["id"]: item for item in tasks["inputs"]}
        self.assertEqual(inputs["projectType"]["type"], "pickString")
        self.assertEqual(inputs["projectTemplate"]["type"], "promptString")

    def test_vscode_tasks_are_local_and_build_current_qmd_in_docker(self):
        tasks = json.loads((ROOT / ".vscode" / "tasks.json").read_text(encoding="utf-8"))
        task = next(task for task in tasks["tasks"] if task["label"] == "Build and Open PowerPoint")
        self.assertEqual(task["type"], "shell")
        self.assertEqual(task["command"], "powershell.exe")
        self.assertEqual(task["args"][-1], "${file}")
        self.assertTrue(any("render-qmd-open.ps1" in argument for argument in task["args"]))

        task_text = json.dumps(tasks)
        for forbidden in ("/work", "shellCommand.execute", "mdSlideToolTemplate", "bash scripts/render-current.sh"):
            self.assertNotIn(forbidden, task_text)

        helper = (ROOT / "scripts" / "render-qmd-open.ps1").read_text(encoding="utf-8")
        self.assertIn("StartsWith($RepositoryPrefix, [System.StringComparison]::OrdinalIgnoreCase)", helper)
        self.assertNotIn("Path]::GetRelativePath", helper)
        self.assertIn("docker.exe", helper)
        self.assertIn("docker engine is not running", helper.lower())
        self.assertIn("build --tag $Image", helper)
        self.assertIn("python3 /work/scripts/m3_entry.py render $ContainerQmdPath", helper)
        self.assertIn("if ($LASTEXITCODE -ne 0)", helper)
        self.assertIn("Start-Process -FilePath $PowerPointPath", helper)

    def test_sample_deck_is_a_four_slide_material_reference(self):
        source = Presentation(str(SAMPLE_ROOT / "template.pptx"))
        self.assertEqual(len(source.slides), 4)

        titles = []
        for slide in source.slides:
            texts = [shape.text.strip() for shape in slide.shapes if getattr(shape, "has_text_frame", False)]
            self.assertTrue(texts, "each sample slide should explain its replaceable material")
            titles.append(texts[0])
            self.assertTrue(
                any("変更" in text or "差し替え" in text for text in texts),
                f"slide is missing replacement guidance: {texts!r}",
            )

        self.assertEqual(titles, ["表紙", "本文", "図形と色", "共通ルール"])
        all_text = "\n".join(
            shape.text for slide in source.slides for shape in slide.shapes
            if getattr(shape, "has_text_frame", False)
        )
        self.assertIn("置いたものだけ", all_text)
        self.assertIn("AI", all_text)

    def test_new_copies_sample_and_refuses_overwrite(self):
        created = self.run_cli("template", "new", self.template_id)
        self.assertEqual(created.returncode, 0, created.stderr)

        deck = self.destination / "template.pptx"
        style = self.destination / "style.css"
        self.assertEqual(deck.read_bytes(), (SAMPLE_ROOT / "template.pptx").read_bytes())
        self.assertEqual(style.read_bytes(), (SAMPLE_ROOT / "style.css").read_bytes())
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

    def test_new_works_when_waves_blue_is_absent(self):
        """Run the CLI from a minimal staged root with only the private sample source."""
        with tempfile.TemporaryDirectory() as temporary:
            staged_root = Path(temporary)
            (staged_root / "cli").mkdir()
            (staged_root / "mcp" / "templates" / "_sample").mkdir(parents=True)
            (staged_root / "package.json").write_text('{"type":"module"}\n', encoding="utf-8")
            shutil.copy2(CLI, staged_root / "cli" / "slidegen.js")
            shutil.copytree(SAMPLE_ROOT, staged_root / "mcp" / "templates" / "_sample", dirs_exist_ok=True)

            # Node resolves this CLI's Commander import from the temporary root.
            commander = ROOT / "node_modules" / "commander"
            if not commander.is_dir():
                self.skipTest("commander package is not installed in the active Node runtime")
            shutil.copytree(commander, staged_root / "node_modules" / "commander")

            result = self.run_cli("template", "new", "created_without_waves", cli=staged_root / "cli" / "slidegen.js", cwd=staged_root)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertFalse((staged_root / "mcp" / "templates" / "waves_blue").exists())
            self.assertTrue((staged_root / "mcp" / "templates" / "created_without_waves" / "template.pptx").is_file())

    def test_new_rejects_invalid_or_traversal_ids(self):
        for template_id in ("../unsafe", "Uppercase", "9starts-with-digit"):
            with self.subTest(template_id=template_id):
                result = self.run_cli("template", "new", template_id)
                self.assertNotEqual(result.returncode, 0)
        self.assertFalse((ROOT / "mcp" / "unsafe").exists())


if __name__ == "__main__":
    unittest.main()
