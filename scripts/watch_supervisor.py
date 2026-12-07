#!/usr/bin/env python3
"""Keep a synchronized watcher running for every projects/<deck> PPTX deck."""

from __future__ import annotations

import argparse
import os
import signal
import subprocess
import time
from pathlib import Path
from typing import Callable, Protocol


class Process(Protocol):
    def poll(self) -> int | None: ...
    def send_signal(self, signal_number: int) -> None: ...
    def terminate(self) -> None: ...
    def kill(self) -> None: ...
    def wait(self, timeout: float | None = None) -> int: ...


class ExistingProcess:
    """Small signal/wait adapter for a matching process found in /proc."""

    def __init__(self, pid: int) -> None:
        self.pid = pid

    def poll(self) -> int | None:
        proc_path = Path("/proc") / str(self.pid)
        try:
            stat = (proc_path / "stat").read_text(encoding="ascii")
            state = stat[stat.rfind(")") + 2]
            return 0 if state == "Z" else None
        except (FileNotFoundError, ProcessLookupError, PermissionError, OSError):
            return 0

    def send_signal(self, signal_number: int) -> None:
        os.kill(self.pid, signal_number)

    def terminate(self) -> None:
        self.send_signal(signal.SIGTERM)

    def kill(self) -> None:
        self.send_signal(signal.SIGKILL)

    def wait(self, timeout: float | None = None) -> int:
        deadline = None if timeout is None else time.monotonic() + timeout
        while self.poll() is None:
            if deadline is not None and time.monotonic() >= deadline:
                raise subprocess.TimeoutExpired(str(self.pid), timeout)
            time.sleep(0.1)
        return 0


def discover_decks(projects_dir: Path) -> dict[str, Path]:
    """Return only correctly named direct project decks; never scan other roots."""
    decks: dict[str, Path] = {}
    if not projects_dir.is_dir():
        return decks
    for project_dir in projects_dir.iterdir():
        if not project_dir.is_dir():
            continue
        name = project_dir.name
        qmd_path = project_dir / f"{name}_pptx.qmd"
        if qmd_path.is_file():
            decks[str(project_dir.resolve())] = qmd_path.resolve()
    return decks


def start_watcher(repository_root: Path, qmd_path: Path) -> subprocess.Popen[bytes]:
    return subprocess.Popen(
        ["python3", str(repository_root / "scripts" / "m3_entry.py"), "watch", str(qmd_path), "--sync"],
        cwd=repository_root,
    )


def command_matches_watcher(arguments: list[str], cwd: Path, qmd_path: Path) -> bool:
    """Match only the exact m3_entry watch invocation for this deck."""
    if not arguments or not Path(arguments[0]).name.lower().startswith("python"):
        return False
    expected_script = (Path(__file__).resolve().parent / "m3_entry.py").resolve()
    expected_qmd = qmd_path.resolve()
    for index, argument in enumerate(arguments[1:], start=1):
        if index + 2 >= len(arguments) or arguments[index + 1] != "watch":
            continue
        try:
            actual_script = (cwd / argument).resolve()
            actual_qmd = (cwd / arguments[index + 2]).resolve()
        except (OSError, RuntimeError):
            continue
        if actual_script == expected_script and actual_qmd == expected_qmd and "--sync" in arguments[index + 3:]:
            return True
    return False


def find_running_watcher(qmd_path: Path) -> ExistingProcess | None:
    """Inspect Linux command lines; only an exact watcher command counts."""
    proc_root = Path("/proc")
    if not proc_root.is_dir():
        return None
    for entry in proc_root.iterdir():
        if not entry.name.isdecimal():
            continue
        try:
            arguments = [part.decode(errors="replace") for part in (entry / "cmdline").read_bytes().split(b"\0") if part]
            cwd = Path(os.readlink(entry / "cwd"))
        except (FileNotFoundError, PermissionError, ProcessLookupError, OSError):
            continue
        if command_matches_watcher(arguments, cwd, qmd_path):
            return ExistingProcess(int(entry.name))
    return None


def stop_watcher(process: Process) -> None:
    if process.poll() is not None:
        return
    try:
        process.send_signal(signal.SIGINT)
    except ProcessLookupError:
        return
    try:
        process.wait(timeout=10)  # type: ignore[attr-defined]
        return
    except subprocess.TimeoutExpired:
        try:
            process.terminate()
        except ProcessLookupError:
            return
    try:
        process.wait(timeout=5)  # type: ignore[attr-defined]
    except subprocess.TimeoutExpired:
        try:
            process.kill()
        except ProcessLookupError:
            return
        process.wait()  # type: ignore[attr-defined]


class WatchSupervisor:
    def __init__(
        self,
        projects_dir: Path,
        start: Callable[[Path], Process],
        stop: Callable[[Process], None],
        find_running: Callable[[Path], Process | None] = find_running_watcher,
    ) -> None:
        self.projects_dir = projects_dir
        self.start = start
        self.stop = stop
        self.find_running = find_running
        self.running: dict[str, Process] = {}

    def scan_once(self) -> None:
        decks = discover_decks(self.projects_dir)
        for project_key, process in list(self.running.items()):
            if project_key not in decks or process.poll() is not None:
                if project_key not in decks:
                    self.stop(process)
                del self.running[project_key]
        for project_key, qmd_path in decks.items():
            if project_key not in self.running:
                existing = self.find_running(qmd_path)
                if existing is not None:
                    self.running[project_key] = existing
                    continue
                self.running[project_key] = self.start(qmd_path)

    def stop_all(self) -> None:
        for process in list(self.running.values()):
            self.stop(process)
        self.running.clear()


def run(repository_root: Path, interval_seconds: float = 2.0) -> None:
    supervisor = WatchSupervisor(
        repository_root / "projects",
        lambda qmd: start_watcher(repository_root, qmd),
        stop_watcher,
    )
    try:
        while True:
            supervisor.scan_once()
            time.sleep(interval_seconds)
    except KeyboardInterrupt:
        pass
    finally:
        supervisor.stop_all()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--interval-seconds", type=float, default=2.0)
    args = parser.parse_args()
    run(Path(__file__).resolve().parent.parent, args.interval_seconds)


if __name__ == "__main__":
    main()
