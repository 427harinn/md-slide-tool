import json
import importlib.util
import ctypes
import tempfile
import unittest
import subprocess
import sys
import types
from pathlib import Path
from unittest.mock import patch

SERVER_PATH = Path(__file__).parents[1] / "mcp" / "server.py"
EXPORT_PATH = Path(__file__).parents[1] / "mcp" / "export_powerpoint.py"
SPEC = importlib.util.spec_from_file_location("slide_mcp_server", SERVER_PATH)
server = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(server)


class McpServerUnitTests(unittest.TestCase):
    def _load_exporter(self):
        pythoncom = types.ModuleType("pythoncom")
        pythoncom.CoInitialize = lambda: None
        pythoncom.CoUninitialize = lambda: None
        win32com = types.ModuleType("win32com")
        client = types.ModuleType("win32com.client")
        win32com.client = client
        with patch.dict(sys.modules, {"pythoncom": pythoncom, "win32com": win32com, "win32com.client": client}):
            spec = importlib.util.spec_from_file_location("test_export_powerpoint", EXPORT_PATH)
            exporter = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(exporter)
        return exporter

    def test_powerpoint_pid_uses_hwnd_property(self):
        exporter = self._load_exporter()
        handle = 1234

        class User32:
            @staticmethod
            def GetWindowThreadProcessId(hwnd, pid_pointer):
                self.assertEqual(hwnd, handle)
                ctypes.cast(pid_pointer, ctypes.POINTER(ctypes.c_ulong)).contents.value = 9876

        with patch.object(exporter.ctypes, "windll", types.SimpleNamespace(user32=User32), create=True):
            pid = exporter._powerpoint_pid(types.SimpleNamespace(Hwnd=handle, HWND=lambda: -1))

        self.assertEqual(pid, 9876)

    def test_powerpoint_pid_is_optional_when_hwnd_unavailable(self):
        exporter = self._load_exporter()
        app = types.SimpleNamespace(HWND=lambda: 1234)
        self.assertIsNone(exporter._powerpoint_pid(app))

    def test_export_continues_when_hwnd_is_unavailable(self):
        exporter = self._load_exporter()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = root / "deck.pptx"
            output = root / "images"
            output.mkdir()
            stale_japanese_image = output / "スライド1.PNG"
            stale_japanese_image.write_bytes(b"stale")
            (output / "slide-0001.png").write_bytes(b"stale")
            pid_path = root / ".powerpoint-pid"
            exported = []

            class Slide:
                def __init__(self, index):
                    self.index = index

                def Export(self, destination, image_type, width, height):
                    exported.append((destination, image_type, width, height))
                    Path(destination).write_bytes(f"slide-{self.index}".encode())

            class Slides:
                Count = 3

                @staticmethod
                def Item(index):
                    return Slide(index)

            class Presentation:
                def __init__(self):
                    self.Slides = Slides()

                def Open(self, *_args, **_kwargs):
                    return self

                def Close(self):
                    pass

            class Application:
                def __init__(self):
                    self.Visible = False
                    self.Presentations = Presentation()

                @property
                def Hwnd(self):
                    raise RuntimeError("PowerPoint window handle is unavailable")

                def Quit(self):
                    pass

            exporter.win32com.client.DispatchEx = lambda *_args: Application()
            with patch.object(sys, "argv", [str(EXPORT_PATH), str(pptx), str(output), str(pid_path)]):
                self.assertEqual(exporter.main(), 0)

            self.assertEqual(
                [Path(item[0]).name for item in exported],
                ["slide-0001.png", "slide-0002.png", "slide-0003.png"],
            )
            self.assertTrue(all(item[1:] == ("PNG", 1280, 720) for item in exported))
            self.assertEqual((output / "slide-0001.png").read_bytes(), b"slide-1")
            self.assertFalse(stale_japanese_image.exists())
            self.assertFalse(pid_path.exists())

    def test_template_catalog_includes_palette_outline_and_materials(self):
        info = server._template_info("company_blue")
        self.assertTrue(info["palette"])
        self.assertEqual(info["standard_card_outline"]["width_pt"], 2.25)
        self.assertRegex(info["standard_card_outline"]["color_hex"], r"^#[0-9A-F]{6}$")
        self.assertIn("flowv", info["materials"]["blocks"])
        self.assertIn("auto", info["materials"]["sizes"])

    def test_parse_qmd_preserves_document_id_metadata_and_body(self):
        title, subtitle, body = server._parse_qmd('---\ntitle: "Example"\nsubtitle: "Sub"\nreference-doc: template.pptx\n---\n\nbody\n')
        self.assertEqual((title, subtitle, body), ("Example", "Sub", "body\n"))

    def test_missing_or_invalid_deck_ids_are_rejected(self):
        for deck_id in ("../outside", "0" * 32):
            with self.subTest(deck_id=deck_id), self.assertRaises(server.DeckError):
                server._deck_dir(deck_id)

    def test_missing_deck_is_rejected_by_read_update_and_preview(self):
        with patch.object(server, "DECKS_ROOT", Path(tempfile.gettempdir()) / "mcp-server-test-no-deck"):
            with self.assertRaises(server.DeckError):
                server.deck_get_qmd("0" * 32)
            with self.assertRaises(server.DeckError):
                server.deck_update("0" * 32, "body")
            with self.assertRaises(server.DeckError):
                server.deck_preview("0" * 32)

    def test_render_warnings_are_extracted_as_full_warning_lines(self):
        output = "slide 1\nM7-WARNING: overflow on slide 2\nM7-WARNING: missing image"
        self.assertEqual(server.WARNING_RE.findall(output), ["M7-WARNING: overflow on slide 2", "M7-WARNING: missing image"])

    def test_render_command_uses_m3_entry_render_cli(self):
        with patch.object(server, "_ensure_container", return_value=["docker", "exec", "container-id"]), patch.object(server.subprocess, "run", return_value=type("Result", (), {"returncode": 0, "stdout": "", "stderr": ""})()) as run:
            qmd = server.ROOT / "deck-under-test.qmd"
            try:
                qmd.write_text("---\ntitle: test\n---\n", encoding="utf-8")
                server._render_in_container(qmd)
            finally:
                qmd.unlink(missing_ok=True)
            args = run.call_args.args[0]
        self.assertIn("/work/scripts/m3_entry.py", args)
        self.assertEqual(args[args.index("render") + 1], "/work/deck-under-test.qmd")

    def test_existing_deck_metadata_is_not_reissued_on_update(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            deck = root / ("a" * 32)
            deck.mkdir()
            qmd = deck / "deck.qmd"
            qmd.write_text('---\ntitle: "Old"\nsubtitle: "S"\nreference-doc: template.pptx\n---\n\nold\n', encoding="utf-8")
            metadata = {"deck_id": "a" * 32, "name": "Deck", "title": "Old", "subtitle": "S", "template_id": "company_blue", "created_at": "created", "updated_at": "old"}
            (deck / "deck.json").write_text(json.dumps(metadata), encoding="utf-8")
            with patch.object(server, "DECKS_ROOT", root), patch.object(server, "_run_render", return_value=[]):
                server.deck_update("a" * 32, "new body", "New")
            updated = json.loads((deck / "deck.json").read_text(encoding="utf-8"))
            self.assertEqual(updated["deck_id"], metadata["deck_id"])
            self.assertEqual(updated["created_at"], metadata["created_at"])
            self.assertEqual(server._parse_qmd(qmd.read_text(encoding="utf-8")), ("New", "S", "new body\n"))

    def test_deck_render_creates_first_m3_assets_with_document_uuid(self):
        with tempfile.TemporaryDirectory(prefix=".mcp-test-decks-", dir=server.ROOT) as directory:
            fake_png = Path(directory) / "mock.png"
            fake_png.write_bytes(b"png")

            def run_m3(qmd):
                result = subprocess.run(
                    [sys.executable, "/work/scripts/m3_entry.py", "render", str(qmd)],
                    capture_output=True, text=True, timeout=180,
                )
                if result.returncode:
                    raise RuntimeError(result.stderr[-4000:])
                return (result.stdout or "") + "\n" + (result.stderr or ""), result.returncode

            with patch.object(server, "DECKS_ROOT", Path(directory) / "decks"), \
                 patch.object(server, "_render_in_container", side_effect=run_m3), \
                 patch.object(server, "_powerpoint_export", return_value=[fake_png]):
                response = server.deck_render("company_blue", "Test", "Test title", "Test subtitle", "## One\n\n::: {.flowv}\n- A | B\n:::")

            summary = json.loads(response[0].text)
            deck_dir = Path(directory) / "decks" / summary["deck_id"]
            assets_files = list(deck_dir.glob("*.assets.json"))
            self.assertEqual(len(assets_files), 1)
            assets = json.loads(assets_files[0].read_text(encoding="utf-8"))
            document_id = assets.get("documentId") or assets.get("document-id")
            self.assertRegex(document_id, r"^document-[0-9a-f-]{36}$")
            self.assertTrue(summary["warnings"])
            with patch.object(server, "DECKS_ROOT", Path(directory) / "decks"), \
                 patch.object(server, "_render_in_container", side_effect=run_m3), \
                 patch.object(server, "_powerpoint_export", return_value=[fake_png]):
                update = server.deck_update(summary["deck_id"], "## Updated\n\n::: {.flowv}\n- A | B\n:::", title="Updated title")
            updated_assets = json.loads(assets_files[0].read_text(encoding="utf-8"))
            self.assertEqual(updated_assets.get("documentId") or updated_assets.get("document-id"), document_id)
            self.assertEqual(json.loads(update[0].text)["deck_id"], summary["deck_id"])


if __name__ == "__main__":
    unittest.main()
