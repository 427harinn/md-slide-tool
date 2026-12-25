# Issue #153: Manual freeform edit preservation

This task addendum applies to the existing M7 freeform workflow. It does not change the M4 milestone or declare M4 complete. User-decided design rules and the implementation-specific values are preserved verbatim in the assigned Issue and task prompt.

## Acceptance criteria

- **AC-PRESERVE-01 — Field-level import:** Import supported position/size, text, single colors, single font size, supported shape type, line width, and reversible block-arrow geometry independently. If one or more unsupported properties remain, apply supported properties and preserve the complete shape with reasons. Image position and size are supported; image content/crop changes are preserved.
- **AC-PRESERVE-02 — Structural edits:** Deterministically retain duplicates with unique IDs and both appearances/z-order; remove only reliably identified deletions and record them; add supported shapes/textboxes/no-crop images as QMD records; preserve unsupported additions without making fake QMD records. Importing the same PPTX twice is idempotent.
- **AC-PRESERVE-03 — Preservation store:** Use schema v1 `deck.preserved.yaml`, mappings, a hash-named deck-local PPTX snapshot, and `preserved/` assets. QMD `locked: true` is a display hint backed by the manifest. Do not persist preserved text as a separate intermediate JSON record.
- **AC-PRESERVE-04 — Regeneration:** Reapply preserved shapes/titles after normal generation, including dependencies, unique shape IDs, and z-order. Fail generation on missing/unreadable snapshots or unresolved dependencies; warn but retain orphan entries. Save atomically. With no manifest, behavior stays unchanged.
- **AC-PRESERVE-05 — MCP contract:** Record PPTX hashes after successful render/import/image fill; guard `deck_update` before writes unless `discard_manual_edits=true`; provide legacy pre-update backup when no prior hash exists; support explicit `unlock_preserved`; expose preservation summaries and `deck_get_qmd` list without changing existing key meanings or the 12-tool count. Separated/legacy import reports unsupported behavior and lack of preservation.
- **AC-PRESERVE-06 — Docs and safety:** Update the manual import guide, workflow and returned creation guide. State locked behavior, preservation list, explicit unlock, and separated/legacy limits. Do not use or share operational PPTX attachments or record company names.
- **AC-PRESERVE-07 — Reserved body-name collision:** When QMD contains element ID `body`, match a sole `mdst-freeform-body` shape and import supported edits when its identity is clear. If the current PPTX or its generated baseline shows multiple shapes with that name, warn and do not use an ambiguous match to delete or update the QMD element. With no QMD `body` element, continue skipping the prose body shape.

## Test plan

### Importer

- Cover shape-type changes, line width, each single-color field, single font size, position/size, text, image move/resize, and block-arrow reverse geometry for both `x1/y1/x2/y2` and `x/y/w/h` forms.
- Mix a supported edit with an unsupported effect and assert the supported value reaches QMD while the entire shape is preserved with reasons and `locked: true`.
- Cover partial title style preservation with text still imported; empty text as a change; supplemental shape deletion; reliable original-element deletion; and ambiguous deletion without removing an unrelated element.
- Cover same-name duplicate source selection, deterministic `-copy` / `-copy2` assignment, both appearances and z-order, uncertain origin marker, mapping fingerprint, and second import with no new records.
- Cover supported unmanaged autoshapes, textboxes, and no-crop image additions; image hash filename and no overwrite collision; unsupported/cropped/group addition preservation; placeholder/body-marker exclusions.
- Cover QMD element ID `body` with manual position/text edits; prose-only body skip; duplicate `mdst-freeform-body` ambiguity; and baseline ambiguity after one or all same-name shapes are deleted, without QMD deletion.
- Verify snapshot hash/path, manifest schema, mapping stability, and cleanup only of unreferenced snapshots.

### Generator

- Reapply shape and title entries after normal drawing, replacing generated elements or inserting at preserved order. Include relationship-backed images and verify copied media plus unique destination shape IDs.
- Regenerate twice and compare preserved geometry, text, fill/line/text colors, appearance, and order. Remove a corresponding locked QMD element and verify the snapshot restores it; explicitly remove its preservation entry and verify the normal QMD output takes effect.
- Missing/unreadable snapshot and unresolved relationship fail without corrupting existing output. Orphan slide warns and leaves manifest intact. Missing manifest matches existing output behavior. Use a failure-injection case for atomic replacement.

### MCP and compatibility

- Verify deck hash updates after render/import/image fill; `deck_update` mismatch rejection occurs before QMD/PPTX mutation, with explicit discard allowed; old deck with no hash receives a safe pre-update backup and warning.
- Verify unlock selector handling (matching, missing, normal generation untouched), summary/get-QMD preservation list, return-key compatibility, separated/legacy error text, and unchanged 12 tools.
- Retain legacy rendering, DOCX, and existing freeform generation regression checks.

### Execution

- Run focused importer, generator, and MCP tests; the complete Python test suite; Python compile; and `git diff --check`.
- Run Dev Container `npm test` if the environment permits. Report dependency or Docker limitations and known base regressions as unmet, with exact counts and reasons.
- Use synthetic PPTX fixtures only. Do not use operational attachment decks.
- Record each gate as PASS / FAIL / UNVERIFIED / HUMAN_REQUIRED. Any visual confirmation that cannot be made from synthetic OOXML assertions is HUMAN_REQUIRED.
