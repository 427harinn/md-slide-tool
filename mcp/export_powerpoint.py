"""Export a presentation to 1280x720 PNG files using an isolated PowerPoint COM instance."""

import ctypes
import sys
from pathlib import Path

import pythoncom
import win32com.client


def _powerpoint_pid(app) -> int | None:
    """Return this COM instance's process ID when its window handle is available."""
    try:
        hwnd = int(app.Hwnd)
        if not hwnd:
            return None
        pid = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        return int(pid.value) or None
    except Exception:
        # Export does not depend on this handle; it only lets the caller clean up
        # this isolated PowerPoint instance if the export times out.
        return None


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):
            pass
    pptx = Path(sys.argv[1]).resolve()
    output = Path(sys.argv[2]).resolve()
    pid_path = Path(sys.argv[3]).resolve()
    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        output.mkdir(parents=True, exist_ok=True)
        for path in output.iterdir():
            if path.is_file() and path.suffix.lower() == ".png":
                path.unlink()

        app = win32com.client.DispatchEx("PowerPoint.Application")
        pid = _powerpoint_pid(app)
        if pid is not None:
            pid_path.write_text(str(pid), encoding="ascii")
        app.Visible = True
        presentation = app.Presentations.Open(str(pptx), WithWindow=False, ReadOnly=True)
        for index in range(1, presentation.Slides.Count + 1):
            destination = output / f"slide-{index:04d}.png"
            presentation.Slides.Item(index).Export(str(destination), "PNG", 1280, 720)
        return 0
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pid_path.unlink(missing_ok=True)
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
