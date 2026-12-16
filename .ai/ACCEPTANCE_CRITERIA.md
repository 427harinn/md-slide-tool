# ACCEPTANCE_CRITERIA

## AI deck authoring workflow (2026-12-14)

- **AC-DECK-01:** New work calls `deck_render(..., generation_mode='freeform')` once with complete QMD content to create the deck and return its `deck_id`; all later edits use `deck_update` on that same id, which saves QMD and regenerates. Do not create a second deck for the same material or a separate PPTX. Preserve tool names and arguments.
- **AC-DECK-02:** Designed slides use `slide-elements` shapes/cards instead of ordinary QMD lists/tables. Images are uploaded using `deck_upload_image` and referenced with image elements. Every slide has a `.notes` block.
- **AC-DECK-03:** Before completion, read saved QMD with `deck_get_qmd`, inspect every slide preview with `deck_preview`, and require `presenter_notes.complete` true. Starter/placeholder-only, incomplete, or note-less decks are not complete.
- **AC-DECK-04:** README links the full guide; AGENTS.md points to it; guide and MCP descriptions prohibit computer-use/GUI authoring and require a tool-list refresh after description changes. Templates, tool names, and arguments are preserved.

### Execution record (2026-12-14)

- AC-DECK-01--04: PASS. MCP descriptions and the successful creation response require the freeform QMD workflow; README links the full guide and AGENTS.md matches it. Tool names, arguments, and templates are unchanged.
- Independent Test / Review / Architecture gates: PASS. `tests.test_mcp_server` ran 51 tests: 49 passed, 2 existing environment-dependent skips, no failures. Python compile and diff check PASS.
- Client follow-up: After deployment, reconnect/refresh MCP and retrieve the tool list so clients receive the updated descriptions.
## Distribution Setup (2026-12-12)

- **DS-01:** A Windows user can intentionally click one launcher file to start Docker Desktop when needed, wait for Docker Engine, start the repository's MCP server once, and see clear progress, already-running, success, and failure states. The launcher does not auto-run at login or repository open.
- **DS-02:** MCP is reachable only on the local machine at the documented Streamable HTTP endpoint. No unauthenticated public tunnel is created. A tunnel is out of scope until its provider, endpoint, and access control are specified.
- **DS-03:** `slidegen template new <id>` validates a safe template id, refuses to overwrite an existing template, copies the waves_blue `template.pptx` and `style.css` into `mcp/templates/<id>/`, and the new template is discoverable by MCP without editing server source.
- **DS-04:** The README gives a first-run path for local AI users, including dependencies, clicking the launcher, configuring the documented endpoint, refreshing the AI client's MCP tool list after setup/restart, and resolving common Docker/Python/network issues. It includes no secrets.
- **DS-05:** Existing `slidegen render`, DOCX, and current MCP template behavior remain intact. Actual launcher startup and creation/inspection/removal of a test-only template are verified on the target Windows machine.
- **DS-06:** `Slidegen Template New` is a built-in VS Code `shell` task and appears in Run Task without installing this repository's VS Code extension when the repository is opened as a local Windows workspace. It creates the requested template and opens its `template.pptx` in PowerPoint only after successful creation. Direct `slidegen template new <id>` remains create-only for compatibility. Existing template folders are never overwritten. Running this host-specific task from a Dev Container is out of scope.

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

## Freeform Generation (Issue #123; image upload #139)

- **AC-FREEFORM-01:** A QMD opts into direct generation only with an explicit `md-slide-tool-format: freeform-v1` marker. The legacy Quarto/render/postprocess path and DOCX behavior remain unchanged for all other inputs.
- **AC-FREEFORM-02:** The direct generator opens the selected PPTX template, adds slides using a layout carrying its master decoration, writes the slide title through the layout title placeholder, removes the body placeholder, preserves Markdown title/body/notes, and draws ordered `slide-elements` records from top to bottom.
- **AC-FREEFORM-03:** The `slide-elements` YAML subset supports shape, text, image, line, and arrow; coordinates/sizes use centimeters from the top-left, IDs are required and unique per slide, order determines z-order, and bounds/malformed values produce actionable warnings or validation errors without silently dropping valid slides.
- **AC-FREEFORM-04:** Meaning-style tokens resolve to template-specific theme/accent/surface/outline colors and master/theme fonts by default. `template_info` reports template size, layouts, title placeholder, master decoration/font information, palette, semantic styles, and the element YAML contract for both `waves_blue` and `company_blue`.
- **AC-FREEFORM-05:** PNG assets resolve relative to the deck `images/` directory. Missing / unsupported / unembeddable image references emit warnings. MCP image upload accepts a deck id, safe filename, and base64 image data and saves a validated PNG into that deck's `images/` directory.
- **AC-FREEFORM-06:** MCP `deck_render` and `deck_update` accept explicit freeform QMD and use the new route; old-form decks keep the current route. Existing `slidegen render`, managed import protections, and DOCX rendering remain intact. No guarantee of arbitrary-shape PPTX-to-QMD roundtrip is introduced.
- **AC-FREEFORM-07:** `python-pptx` text-box style inheritance is empirically checked against both supplied templates. A waves_blue chronology and four-box fixture render to PPTX and PNG; visual inspection confirms master wave, title placement, and font. Existing-form regression and `npm test` in Dev Container pass.

### Freeform Generation execution record

- **AC-FREEFORM-01–06:** PASS for code and focused regression scope. The explicit marker is frontmatter-only; direct generation is routed inside the existing `slidegen render` pipeline; MCP uses the managed CLI pipeline; legacy/default deck generation remains on the existing route; shape import remains outside the claimed roundtrip guarantee.
- **AC-FREEFORM-07:** PARTIAL. Template master/theme/body-style inspection, focused tests, and PPTX fixture generation pass. PowerPoint PNG export could not run because no COM server is registered; Dev Container `npm test` and visual PNG check remain pending.
- **Template inheritance finding:** New text boxes do not inherit font name, size, or bullet formatting from either supplied template. The generator therefore resolves them from each master `bodyStyle` and emits explicit run font, bullet character and hanging indent. Company Blue semantic tokens resolve through its PPTX theme palette (`accent` → `accent1`, `text` → `dk1`).
- **Independent Test / Review / Architecture:** pending Root Agent gates.

## Template materials and design hierarchy follow-up (2026-12-16)

- **AC-FREEFORM-08:** Freeform shape defaults use the active template's reported card materials (`shape_and_color_samples.card` / `standard_card_outline`) for fill, outline color, and outline width. Arrow defaults use the active template arrow material, including block style and fill color when present. Explicit QMD fields take precedence; absent material retains the existing fallback.
- **AC-FREEFORM-09:** Successful freeform render/update responses include structured `template_warning` when repeated card or arrow styles materially depart from active template materials. Warnings identify affected slides/elements and differences, stay advisory, and allow intentional accents or explicit QMD choices.
- **AC-FREEFORM-10:** Guides and MCP instructions say to use `template_info` materials as defaults; distinguish main/supporting text by weight/size, align by role, and compose areas by message and importance. The all-page review checklist checks bold hierarchy, role-based alignment, and meaningful composition.
- **AC-FREEFORM-11:** Machine design warnings may report objective patterns such as no bold text or exclusively left-aligned freeform text. They remain advisory and do not judge composition quality.
- **AC-FREEFORM-12:** Legacy rendering and QMD explicit styles retain their output. Tests inspect saved/reopened PPTX defaults and overrides, structured mismatch warnings, and continued generation for deviations.
