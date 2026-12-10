"""Export a presentation to 1280x720 PNG files using an isolated PowerPoint COM instance."""

import ctypes
import sys
from pathlib import Path

import pythoncom
import win32com.client


def main() -> int:
    pptx = Path(sys.argv[1]).resolve()
    output = Path(sys.argv[2]).resolve()
    pid_path = Path(sys.argv[3]).resolve()
    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        hwnd = int(app.HWND)
        pid = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        pid_path.write_text(str(pid.value), encoding="ascii")
        app.Visible = True
        presentation = app.Presentations.Open(str(pptx), WithWindow=False, ReadOnly=True)
        presentation.Export(str(output), "PNG", 1280, 720)
        generated = sorted(output.glob("Slide*.PNG"), key=lambda path: path.name.lower())
        if not generated:
            generated = sorted(output.glob("slide*.png"), key=lambda path: path.name.lower())
        for index, path in enumerate(generated, start=1):
            path.replace(output / f"slide-{index:04d}.png")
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
