# Freeform PowerPoint edits back to QMD

This import path is for MCP decks rendered with `generation_mode="freeform"` (`md-slide-tool-format: freeform-v1`). It reads the deck's paired saved PPTX and updates only matching records inside `slide-elements` fences.

## Use

1. Render or update a deck with `generation_mode="freeform"`. Heading IDs are carried forward when an update retains the same slide heading.
2. Open the paired PPTX in PowerPoint, edit it, and save it.
3. Call the MCP tool `deck_import_freeform_edits` with the deck's `deck_id`.
4. Call `deck_get_qmd` to review the imported QMD and warnings. Call `deck_preview` to export PNGs from the saved PPTX.

The first freeform render adds a UUID `slide-id` to each slide heading that does not already have one. Later renders retain it. Elements are matched by `(slide-id, element id)`; PowerPoint shape names use `mdst-freeform-<element id>`.

Position and size, text, direct RGB colors, and one uniform font size can be imported. A property that cannot be represented is left unchanged and reported as `UNREPRESENTABLE`. Added/deleted shapes and slides, missing IDs, and slide reordering are reported as `STRUCTURE`; those changes do not delete QMD records. Image geometry can be imported, while image content and crop are not imported.

Line and arrow geometry uses `x1`, `y1`, `x2`, and `y2` in centimeters. An arrow's head is at the second endpoint. PowerPoint may save an image's aspect-ratio lock preference separately; that preference does not affect imported image geometry.

Only the values in a matched `slide-elements` element are rewritten. If one matched element has an unsupported edit, that entire element is skipped. Front matter, Markdown prose, notes, and other QMD content remain byte-for-byte unchanged.

This adds one MCP tool: `deck_import_freeform_edits(deck_id)`. It imports the paired saved PPTX; review its warnings, then call `deck_get_qmd(deck_id)` to inspect the QMD.
