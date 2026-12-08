import contextlib
import io
import os
import tempfile
import unittest
from pathlib import Path
import signal
import subprocess

from scripts.watch_supervisor import WatchSupervisor, command_matches_watcher, discover_decks, stop_watcher


class FakeProcess:
    def __init__(self) -> None:
        self.exit_code = None

    def poll(self) -> int | None:
        return self.exit_code


class StopFakeProcess:
    def __init__(self, timeout_count: int = 0) -> None:
        self.exit_code = None
        self.timeout_count = timeout_count
        self.events: list[object] = []

    def poll(self) -> int | None:
        return self.exit_code

    def send_signal(self, signal_number: int) -> None:
        self.events.append(signal_number)

    def terminate(self) -> None:
        self.events.append("terminate")

    def kill(self) -> None:
        self.events.append("kill")
        self.exit_code = -9

    def wait(self, timeout: float | None = None) -> int:
        self.events.append(("wait", timeout))
        if self.timeout_count:
            self.timeout_count -= 1
            raise subprocess.TimeoutExpired("fake", timeout)
        self.exit_code = 0
        return 0


class WatchSupervisorTests(unittest.TestCase):
    def test_discovers_only_matching_direct_projects_decks(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            projects = root / "projects"
            expected = projects / "alpha" / "alpha_pptx.qmd"
            expected.parent.mkdir(parents=True)
            expected.touch()
            expected.with_suffix(".pptx").touch()
            expected.with_name(expected.stem + ".assets.json").touch()
            (projects / "wrong-name").mkdir()
            (projects / "wrong-name" / "other_pptx.qmd").touch()
            (root / "manual-check" / "manual-check_pptx.qmd").parent.mkdir()
            (root / "manual-check" / "manual-check_pptx.qmd").touch()
            self.assertEqual(list(discover_decks(projects).values()), [expected.resolve()])

    def test_does_not_discover_deck_without_assets_json(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            qmd.with_suffix(".pptx").touch()

            self.assertEqual(discover_decks(projects), {})

    def test_early_exit_suppresses_retries_until_qmd_or_assets_changes(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            pptx = qmd.with_suffix(".pptx")
            pptx.touch()
            assets = qmd.with_name(qmd.stem + ".assets.json")
            assets.touch()
            started: list[FakeProcess] = []
            now = [100.0]

            def start(_: Path) -> FakeProcess:
                process = FakeProcess()
                started.append(process)
                return process

            supervisor = WatchSupervisor(
                projects, start, lambda _: None, clock=lambda: now[0],
            )
            stderr = io.StringIO()
            with contextlib.redirect_stderr(stderr):
                supervisor.scan_once()
                now[0] += 5
                changed = qmd.stat().st_mtime_ns + 2_000_000_000
                os.utime(qmd, ns=(changed, changed))
                now[0] += 4.9
                started[0].exit_code = 1
                supervisor.scan_once()
                supervisor.scan_once()
                supervisor.scan_once()
                self.assertEqual(len(started), 1)
                self.assertEqual(stderr.getvalue().count("exited within 10 seconds"), 1)

                changed = assets.stat().st_mtime_ns + 2_000_000_000
                os.utime(assets, ns=(changed, changed))
                supervisor.scan_once()
                self.assertEqual(len(started), 2)

                now[0] += 9.9
                started[1].exit_code = 1
                supervisor.scan_once()
                supervisor.scan_once()
                self.assertEqual(len(started), 2)

                changed = qmd.stat().st_mtime_ns + 2_000_000_000
                os.utime(qmd, ns=(changed, changed))
                supervisor.scan_once()
                self.assertEqual(len(started), 3)
                self.assertEqual(stderr.getvalue().count("exited within 10 seconds"), 2)

    def test_early_exit_does_not_retry_for_older_input_timestamps(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            qmd.with_suffix(".pptx").touch()
            assets = qmd.with_name(qmd.stem + ".assets.json")
            assets.touch()
            old_mtime = 1_700_000_000_000_000_000
            os.utime(qmd, ns=(old_mtime, old_mtime))
            os.utime(assets, ns=(old_mtime, old_mtime))
            started: list[FakeProcess] = []

            def start(_: Path) -> FakeProcess:
                process = FakeProcess()
                started.append(process)
                return process

            supervisor = WatchSupervisor(projects, start, lambda _: None)
            supervisor.scan_once()
            started[0].exit_code = 1
            supervisor.scan_once()

            qmd_mtime = qmd.stat().st_mtime_ns - 1_000_000_000
            os.utime(qmd, ns=(qmd_mtime, qmd_mtime))
            supervisor.scan_once()

            self.assertEqual(len(started), 1)

    def test_exit_at_ten_seconds_is_suppressed(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            qmd.with_suffix(".pptx").touch()
            qmd.with_name(qmd.stem + ".assets.json").touch()
            started: list[FakeProcess] = []
            now = [100.0]

            def start(_: Path) -> FakeProcess:
                process = FakeProcess()
                started.append(process)
                return process

            supervisor = WatchSupervisor(
                projects, start, lambda _: None, clock=lambda: now[0],
            )
            supervisor.scan_once()
            now[0] += 10
            started[0].exit_code = 1
            supervisor.scan_once()
            supervisor.scan_once()

            self.assertEqual(len(started), 1)

    def test_starts_once_and_stops_when_project_folder_disappears(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            qmd.with_suffix(".pptx").touch()
            qmd.with_name(qmd.stem + ".assets.json").touch()
            started: list[Path] = []
            stopped: list[FakeProcess] = []

            def start(qmd_path: Path) -> FakeProcess:
                started.append(qmd_path)
                return FakeProcess()

            supervisor = WatchSupervisor(projects, start, stopped.append)
            supervisor.scan_once()
            supervisor.scan_once()
            self.assertEqual(started, [qmd.resolve()])
            qmd.unlink()
            qmd.with_suffix(".pptx").unlink()
            qmd.with_name(qmd.stem + ".assets.json").unlink()
            deck.rmdir()
            supervisor.scan_once()
            self.assertEqual(len(stopped), 1)
            self.assertEqual(supervisor.running, {})

    def test_restarts_a_watcher_that_exited(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            qmd.with_suffix(".pptx").touch()
            qmd.with_name(qmd.stem + ".assets.json").touch()
            started: list[FakeProcess] = []

            def start(_: Path) -> FakeProcess:
                process = FakeProcess()
                started.append(process)
                return process

            now = [100.0]
            supervisor = WatchSupervisor(projects, start, lambda _: None, clock=lambda: now[0])
            supervisor.scan_once()
            now[0] += 10.1
            started[0].exit_code = 1
            supervisor.scan_once()
            self.assertEqual(len(started), 2)
            self.assertIs(supervisor.running[str(deck.resolve())], started[1])

    def test_does_not_start_when_an_exact_watcher_exists_outside_its_registry(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            projects = Path(temp_dir) / "projects"
            deck = projects / "alpha"
            deck.mkdir(parents=True)
            qmd = deck / "alpha_pptx.qmd"
            qmd.touch()
            qmd.with_suffix(".pptx").touch()
            qmd.with_name(qmd.stem + ".assets.json").touch()
            started: list[Path] = []
            already_running = True
            existing_process = FakeProcess()
            supervisor = WatchSupervisor(
                projects,
                lambda path: started.append(path) or FakeProcess(),
                lambda _: None,
                lambda _: existing_process if already_running else None,
            )
            supervisor.scan_once()
            self.assertEqual(started, [])
            self.assertIs(supervisor.running[str(deck.resolve())], existing_process)
            existing_process.exit_code = 0
            already_running = False
            supervisor.scan_once()
            self.assertEqual(started, [qmd.resolve()])

    def test_existing_process_match_requires_exact_script_deck_and_sync_arguments(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            qmd = root / "alpha_pptx.qmd"
            script = Path(__file__).resolve().parent.parent / "scripts" / "m3_entry.py"
            matching = ["python3", str(script), "watch", str(qmd), "--sync"]
            self.assertTrue(command_matches_watcher(matching, root, qmd))
            self.assertFalse(command_matches_watcher(
                ["python3", str(script), "watch", str(root / "other.qmd"), "--sync"], root, qmd,
            ))
            self.assertFalse(command_matches_watcher(
                ["python3", str(script), "watch", str(qmd)], root, qmd,
            ))

    def test_stopping_a_watcher_uses_sigint_and_only_escalates_after_timeout(self) -> None:
        graceful = StopFakeProcess()
        stop_watcher(graceful)
        self.assertEqual(graceful.events, [signal.SIGINT, ("wait", 10)])

        escalated = StopFakeProcess(timeout_count=2)
        stop_watcher(escalated)
        self.assertEqual(escalated.events, [
            signal.SIGINT, ("wait", 10), "terminate", ("wait", 5), "kill", ("wait", None),
        ])


if __name__ == "__main__":
    unittest.main()
