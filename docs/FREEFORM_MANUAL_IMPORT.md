# Freeform PowerPoint edits back to QMD

This import path is for MCP decks rendered with `generation_mode="freeform"` (`md-slide-tool-format: freeform-v1`). The saved slide is the design source. Supported fields are imported into QMD; unsupported details are retained with the full PowerPoint shape so later builds keep the manual design.

## Use

1. Render or update a freeform deck.
2. Edit and save its paired PPTX in PowerPoint.
3. Call `deck_import_freeform_edits` with the deck's `deck_id`.
4. Review `updated_element_ids`, `deleted_elements`, `added_elements`, `duplicated_elements`, `preserved_elements`, and warnings in the result. `deck_get_qmd` and render/update/preview summaries also expose the preservation list.
5. Revise the QMD and call `deck_update`. Preserved manual shapes and title styles are reapplied after normal rendering.

The importer applies fields independently: position and size, text, single colors, one font size, supported rectangle/round-rectangle/ellipse kinds, line width, and reversible block-arrow geometry. Image position and size are supported. Content or crop changes, partial text styling, rotation, effects, gradients, mixed values, unsupported shapes, and other unsupported fields cause the complete shape to be preserved while supported fields still reach QMD.

## Preserved designs

`deck.preserved.yaml` is the deck-local manifest. It references a full saved-PPTX snapshot under `preserved/`. QMD records may show `locked: true`; this marker is informational, and the manifest is the source of truth. AI-authored updates do not alter or remove a locked design. The preservation list identifies the slide, element, reasons, and whether duplicate origin was uncertain. A preserved shape's text also remains manual until its preservation entry is explicitly unlocked.

To remove selected preservation entries, call `deck_update` with `unlock_preserved=["<slide_id>:<element_id>"]`. Normal updates never unlock entries. A PPTX changed since the last recorded render/import/image fill is rejected by `deck_update`; import it first, or pass `discard_manual_edits=true` to explicitly overwrite those edits.

Duplicate managed shapes receive deterministic new IDs and are imported without increasing the copy count on a repeated import. Reliably deleted shapes are removed from QMD and listed as deleted. Supported new shapes/textboxes/no-crop images become QMD elements; unrepresentable additions are retained in the manifest and snapshot.

## Limits

This tool does not import slide additions, deletions, or reorder; partial-color run styling as a general QMD feature; or separated/legacy manual edits. Calling it for a separated or legacy deck reports that those edits cannot be preserved. It does not add a confirmation dialog for each unsupported field.
