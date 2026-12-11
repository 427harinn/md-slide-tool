# ACCEPTANCE_CRITERIA

## Issue #124 correction round (2026-12-09)

- **AC-124R-01:** A saved image layout with `width < 36000` EMU, `height < 36000` EMU, `left >= slide width`, or `top >= slide height` is treated as missing geometry and receives the existing default body-area placement, preserving aspect ratio. Valid saved geometry remains unchanged.
  - Verification: unit test sends a degenerate saved layout through the image placement path and asserts body-area coordinates and bounds.
- **AC-124R-02:** `m7_generate.generate` does not import or call M6 pattern generation. M6 modules remain unchanged; any existing integration tests that depended on M6 generation through M7 are reported by exact test name and reason.
  - Verification: M7 tests and a source-level import/call review, followed by the full available test suite.
- **AC-124R-03:** The correction is committed and pushed to PR #48's existing branch, with a verified/unmet/next report and changed-file list posted on Issue #124 and its status set to `status:確認待ち`.
  - Verification: inspect branch head, PR head, Issue #124 comment, and labels.
- **AC-124R-04:** For the Title Slide title placeholder, `ensure_cover_title` explicitly sets theme color `dk1` on every run whose color is unset, whether the text was already present or M7 inserted it. Existing explicit run colors, including white, are preserved; title text is not replaced. Subtitle behavior remains unchanged unless M7 inserts it th�m5��$z{-���jם pptx_path = root / "deck.pptx"
            qmd_path = root / "deck.qmd"
            images_json = root / ".deck.images.json"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[0])
            slide.name = "slide-1"
            presentation.save(str(pptx_path))
            qmd_path.write_text("---\ntitle: Title\nsubtitle: Subtitle\n---\n", encoding="utf-8")
            images_json.write_text(json.dumps([{
                "slide_id": "slide-1", "title": "", "images": [{"path": "missing.png", "element_id": "image-1"}]
            }]), encoding="utf-8")

            with patch("m6_generate.generate", side_effect=AssertionError("M7 must not invoke M6 generation")), patch("sys.argv", [
                "postprocess-pptx.py", "--pptx", str(pptx_path), "--images-json", str(images_json), "--qmd", str(qmd_path)
            ]), patch("builtins.print") as mocked_print:
                exit_code = postprocess.main()
            output = "\n".join(str(call.args[0]) for call in mocked_print.call_args_list)

            rendered = Presentation(str(pptx_path))
            title = next(shape for shape in rendered.slides[0].shapes if shape.is_placeholder and int(shape.placeholder_format.type) in (1, 3))
        self.assertEqual(exit_code, 0)
        self.assertIn("M7-WARNING: ", output)
        self.assertIn("missing.png", output)
        self.assertEqual(title.text, "Title")


if __name__ == "__main__":
    unittest.main()

## Issue #128: 通常本文と M7 ブロックの重なり

- **AC-128-01:** .notes を除く div 外の空でない通常本文があるスライドでは、全 M7 ブロック描画領域を Y=3.8cm、H=13.2cm にする。本文のないスライドは既定の BODY_Y=2.4cm、BODY_H=14.6cm を維持する。明示された slot 座標は変更しない。
- **AC-128-02:** 通常本文の非空行数×1.0cm が1.4cmを超えた場合、通常本文が多く、ブロックと重なるおそれがあります と警告し、本文・ブロック内容を削らない。
- **AC-128-03:** grid＋通常本文1行の先頭カードは3.8cm以上から始まる。3行の通常本文では重なり警告が出る。block-only と notes-only は2.4cmから描画する。

## PR #56 regression: overlapping coordinate and card image slots

- **AC-56-IMG-01:** `deck_fill_images` identifies a coordinate slot from the coordinate placeholder associated with its label, even when the slot overlaps a flowh card. Filling `main.png` places the image at x=20, y=10, w=12, h=6 cm, removes the slot label and placeholder, and preserves the overlapping card rectangle and its text.
- **AC-56-IMG-02:** Coordinate-slot-only, card-image-slot-only, and combined fills all place pictures in their respective placeholder geometry, remove the intended placeholder shapes, and leave `deck_slots` empty after a successful fill.
- **Verification:** Automated regression tests in `tests/test_mcp_server.py` exercise all three cases and inspect the saved PPTX geometry, remaining rounded rectangles/text, and `deck_slots` output.

## PR #56 regression: bounded subprocess timeout cleanup

- **AC-56-TIMEOUT-01:** Every MCP subprocess that captures stdout/stderr and has a timeout returns within its timeout plus a bounded cleanup interval, even when a descendant inherits the output pipes.
- **AC-56-TIMEOUT-02:** Windows timeout cleanup terminates the full process tree; POSIX cleanup terminates the isolated process group. Existing caller timeout errors remain intact.
- **Verification:** A parent process spawns a sleeping child that inherits both output pipes; the regression asserts prompt timeout return and that the child cannot write a delayed marker.
