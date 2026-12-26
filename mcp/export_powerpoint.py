"""Export a presentation to PNG or PDF using an isolated PowerPoint COM instance."""

import ctypes
import sys
import json
import tempfile
from pathlib import Path

import pythoncom
import win32com.client
from pypdf import PdfWriter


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
    export_format = sys.argv[4] if len(sys.argv) > 4 else "png"
    pages = json.loads(sys.argv[5]) if len(sys.argv) > 5 else None
    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        output.mkdir(parents=True, exist_ok=True)
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pid = _powerpoint_pid(app)
        if pid is not None:
            pid_path.write_text(str(pid), encoding="ascii")
        app.Visible = True
        presentation = app.Presentations.Open(str(pptx), WithWindow=False, ReadOnly=True)
        selected = pages if pages is not None else list(range(1, presentation.Slides.Count + 1))
        if export_format == "png":
            for index in selected:
                destination = output / f"slide-{index:04d}.png"
                presentation.Slides.Item(index).Export(str(destination), "PNG", 1280, 720)
        elif export_format == "pdf":
            destination = output / "slides.pdf"
            presentation.PrintOptions.RangeType = 4
            ranges = presentation.PrintOptions.Ranges
            ranges.ClearAll()
            with tempfile.TemporaryDirectory(prefix="mdst-pdf-pages-", dir=output) as temporary:
                temporary_dir = Path(temporary)
                page_pdfs = []
                for index in selected:
                    page_pdf = temporary_dir / f"slide-{index:04d}.pdf"
                    page_range = ranges.Add(index, index)
                    presentation.ExportAsFixedFormat(str(page_pdf), 2, PrintRange=page_range, RangeType=4)
                    if not page_pdf.is_file() or page_pdf.stat().st_size == 0:
                        raise RuntimeError(f"PowerPoint did not export PDF page {index}")
                    page_pdfs.append(page_pdf)
                writer = PdfWriter()
                for page_pdf in page_pdfs:
                    writer.append(str(page_pdf))
                with destination.open("wb") as stream:
                    writer.write(stream)
                writer.close()
        else:
            raise ValueError("format must be png or pdf")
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
