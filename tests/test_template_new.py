import hashlib
import importlib.util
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
from pptx.enum.shapes import MSO_SHAPE_TYPE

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
            encoding="utf-8",
            capture_output=True,
            check=False,
        )

    def load_server(self):
        server_path = ROOT / "mcp" / "server.py"
        spec = importlib.util.spec_from_file_location("template_new_test_server", server_path)
        server = importlib.util.module_from_spec(spec)
        try:
            spec.loader.exec_module(server)
        except ModuleNotFoundError as error:
            if error.name == "mcp.server.fastmcp":
                self.skipTest("FastMCP SDK is not installed in the active Python environment")
            raise
        return server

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

    def test_sample_deck_is_editable_six_slide_starter_with_named_guidance(self):
        source = Presentation(str(SAMPLE_ROOT / "template.pptx"))
        self.assertEqual((source.slide_width, source.slide_height), (12191695, 6858000))
        self.assertEqual(len(source.slides), 6)
        self.assertGreaterEqual(len(source.slide_masters), 1)
        self.assertTrue(any(shape.is_placeholder for shape in source.slides[1].shapes))
        self.assertTrue(any(shape.is_placeholder for shape in source.slides[1].shapes if getattr(shape, "has_text_frame", False)))

        expected_titles = [
            "テンプレートの作り方（このページは最後に削除）",
            "タイトルと本文の見た目",
            "図形と色の素材",
            "ページ案A　流れ",
            "ページ案B　比較・イラスト",
            "共通ルール",
        ]
        slide_text = []
        for slide in source.slides:
            texts = [shape.text.strip() for shape in slide.shapes if getattr(shape, "has_text_frame", False)]
            slide_text.append("\n".join(texts))
        actual_titles = [texts.splitlines()[0] for texts in slide_text]
        actual_titles[0] = re.sub(r"^\d+ / 6\s+", "", actual_titles[0])
        self.assertEqual(actual_titles, expected_titles)

        # Page roles and user-facing copy are fixed; visual values remain editable.
        self.assertIn("1　素材とページ案を直す", slide_text[0])
        self.assertIn("2　任意：マスターでそろえる", slide_text[0])
        self.assertIn("3　見た目を確認する", slide_text[0])
        self.assertIn("4　付箋を消して保存", slide_text[0])
        self.assertIn("説明付箋と1枚目の案内ページを削除", slide_text[0])
        self.assertIn("マスターを使わない場合は、参考にしてほしい見た目のページを残してください", slide_text[1])
        self.assertIn("この確認ページは、完成時に削除して大丈夫です。", slide_text[1])
        self.assertIn("色見本は役割を示すものです。", slide_text[2])
        self.assertIn("AIは素材の使い方と雰囲気を学び、構図は内容に合わせて変えます。", slide_text[3])
        self.assertIn("イラストの入れ方、区切り方、ポイントの置き方を伝えるための例です。", slide_text[4])
        self.assertIn("AIにいつも守ってほしいこと（任意）", slide_text[5])

        sticky_names = []
        for slide_index, slide in enumerate(source.slides, 1):
            named = [shape for shape in slide.shapes if shape.name.startswith("mdst-sticky-note-")]
            sticky_names.extend(shape.name for shape in named)
            names_on_slide = [shape.name for shape in slide.shapes]
            self.assertEqual(len(names_on_slide), len(set(names_on_slide)))
            self.assertEqual(len(named), 4 if slide_index == 1 else 1)
            self.assertTrue(all(shape.has_text_frame for shape in named))
        self.assertEqual(sticky_names, [f"mdst-sticky-note-{index:02d}" for index in range(1, 10)])
        self.assertEqual(len(sticky_names), len(set(sticky_names)))

        # Each material is an independent editable shape/text item, not a flattened slide image.
        shape_names = {shape.name for slide in source.slides for shape in slide.shapes}
        self.assertTrue({"カード（素材）", "ポイント矩形（素材）", "矢印（素材）", "区切り線（素材）"} <= shape_names)
        self.assertTrue({"色見本：主色（素材）", "色見本：補助色（素材）", "色見本：淡色（素材）", "色見本：本文色（素材）"} <= shape_names)
        self.assertIn("画像枠（素材・任意）", shape_names)
        self.assertIn("共通ルール（素材・書き換える）", shape_names)
        editable_materials = [shape for slide in source.slides for shape in slide.shapes if shape.name.endswith("（素材）")]
        self.assertTrue(editable_materials)
        self.assertTrue(all(shape.shape_type != MSO_SHAPE_TYPE.PICTURE for shape in editable_materials))
        self.assertTrue(all(shape.has_text_frame for shape in editable_materials if shape.name not in {"矢印（素材）", "区切り線（素材）", "色見本：主色（素材）", "色見本：補助色（素材）", "色見本：淡色（素材）", "色見本：本文色（素材）"}))

    def test_deck_workflow_requires_selected_real_template_materials(self):
        workflow = (ROOT / "docs" / "AI_DECK_WORKFLOW.md").read_text(encoding="utf-8")
        sequence = workflow.index("get_creation_guide → templates_list → template_info")
        handoff = workflow.index("設計・学習担当はリポジトリにある制作ガイド")
        measured_facts = workflow.index("template_info の facts には実測したスライド寸法")
        self.assertLess(sequence, handoff)
        self.assertLess(handoff, measured_facts)
        for phrase in (
            "完成済み template.pptx", "未知テンプレート", "sample_deck_path", "roles が null",
            "説明付箋と案内文はデザイン材料や本文に転用せず", "選択した実ファイルを確認できなければ",
            "別のテンプレートや _sample で補わず", "独立確認者も同じ実資料を確認する",
        ):
            self.assertIn(phrase, workflow)
        self.assertNotIn("ai-playbook", workflow)

    def test_created_folder_is_discovered_and_unknown_template_keeps_measured_facts(self):
        created = self.run_cli("template", "new", self.template_id)
        self.assertEqual(created.returncode, 0, created.stderr)

        server = self.load_server()
        listed = {item["id"] for item in server.templates_list()["templates"]}
        self.assertIn(self.template_id, listed)
        info = server._template_info(self.template_id)
        self.assertEqual(info["facts"]["slide_size_cm"], {"width": 33.87, "height": 19.05})
        self.assertTrue(info["facts"]["masters"])
        self.assertTrue(all(master["layouts"] for master in info["facts"]["masters"]))
        self.assertIsNone(info["roles"]["semantic_styles"])
        self.assertIsNone(info["roles"]["standard_card_outline"])
        self.assertIsNone(info["roles"]["materials"])
        self.assertIsNotNone(info["roles"]["reason"])
        for template_id in ("company_blue", "garden_green", "waves_blue"):
            self.assertIsNotNone(server._template_info(template_id)["roles"])

    def test_new_copies_sample_and_refuses_overwrite(self):
        created = self.run_cli("template", "new", self.template_id)
        self.assertEqual(created.returncode, 0, created.stderr)

        deck = self.destination / "template.pptx"
        style = self.destination / "style.css"
        self.assertEqual(deck.read_bytes(), (SAMPLE_ROOT / "template.pptx").read_bytes())
        self.assertEqual(style.read_bytes(), (SAMPLE_ROOT / "style.css").read_bytes())
        with zipfile.ZipFile(deck) as archive:
            slides = [name for name in archive.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)]
        self.assertEqual(len(slides), 6)

        before = {
            "deck": hashlib.sha256(deck.read_bytes()).hexdigest(),
            "style": hashlib.sha256(style.read_bytes()).hexdigest(),
        }
        duplicate = self.run_cli("template", "new", self.template_id)
        self.assertNotEqual(duplicate.returncode, 0)
        self.assertEqual(before["deck"], hashlib.sha256(deck.read_bytes()).hexdigest())
        self.assertEqual(before["style"], hashlib.sha256(style.read_bytes()).hexdigest())

        help_result = self.run_cli("template", "new", "--help")
        self.assertNotIn("4-slide", help_result.stdout + help_result.stderr)
        self.assertNotIn("4枚", help_result.stdout + help_result.stderr)
        self.assertNotIn("4-slide", created.stdout + created.stderr)
        self.assertNotIn("4枚", created.stdout + created.stderr)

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
