# ACCEPTANCE_CRITERIA

## Issue #124 correction round (2026-12-09)

- **AC-124R-01:** A saved image layout with `width < 36000` EMU, `height < 36000` EMU, `left >= slide width`, or `top >= slide height` is treated as missing geometry and receives the existing default body-area placement, preserving aspect ratio. Valid saved geometry remains unchanged.
  - Verification: unit test sends a degenerate saved layout through the image placement path and asserts body-area coordinates and bounds.
- **AC-124R-02:** `m7_generate.generate` does not import or call M6 pattern generation. M6 modules remain unchanged; any existing integration tests that depended on M6 generation through M7 are reported by exact test name and reason.
  - Verification: M7 tests and a source-level import/call review, followed by the full available test suite.
- **AC-124R-03:** The correction is committed and pushed to PR #48's existing branch, with a verified/unmet/next report and changed-file list posted on Issue #124 and its status set to `status:確認待ち`.
  - Verification: inspect branch head, PR head, Issue #124 comment, and labels.
- **AC-124R-04:** When `ensure_cover_title` inserts a title, its run explicitly uses theme color `dk1`; an existing title is not changed. Subtitle behavior remains unchanged unless M7 inserts it through a white-color path.
  - Verification: fixture PPTX checks the inserted title run's theme color and verifies pre-existing title text and color are preserved.
- **AC-124R-05:** The postprocess integration succeeds without generating M6 pattern shapes, matching the M7 generation boundary. Direct M6 unit tests are unchanged.
  - Verification: renamed integration test runs postprocess successfully and asserts the expected M6 pattern shape is absent.

## M6b: Pattern generation

- **AC-M6B-01:** Supported QMD pattern divs parse per the specified syntax and render as native PowerPoint shapes; unknown or unusable pattern divs produce slide/part warnings and remain ordinary QMD content.
- **AC-M6B-02:** Supported roles use M6a style geometry and properties, missing declaration defaults, frame margins, 0.8cm default/part-level gaps, responsive horizontal layout, computed baseline height/width ranges, and fixed-band plus proportional variable-height stacking.
- **AC-M6B-03:** Grid column defaults, fixed/limited element counts, compare columns, arrows, inline images, and missing-image warnings follow the M6b rules; overflow warns and rendering continues.
- **AC-M6B-04:** Pattern shapes are named `ms6:<part>:<element>:<role>` or `ms6:<part>:<role>` for aggregate shapes; generation modifies the rendered PPTX without changing its template/master/theme and leaves ordinary rendering behavior intact.
- **AC-M6B-05:** `slidegen new` copies all files from a template folder, including style.css and deck.pptx when present, into new projects; existing projects are not rewritten.
- **AC-M6B-06:** `docs/M6_GENERATE.md`, `.ai/TASKS.md`, and this test plan document syntax, layout, warning, fallback, and template-copy behavior; focused and full requested tests pass without VS Code extension changes.
- **AC-M6B-07:** Pattern availability is identical in preprocessing and generation when `frame`, a part or role selector, and frame-role w/h are present. `cols3h` renders 3 full-width vertical bars; `triangle` renders the specified 3-card layout with three center-directed arrows. Wrapped text moves lower roles by estimated overflow and clips with warning at the frame. Automatic bands require `band-text`, obey `band=false`, work on ordinary slides, and do not duplicate explicit band divs.

### M6 correction round 2 (2026-12-09)

- **AC-M6B-08:** Generated role rectangles are clamped on all four sides to their containing card/bar, compare column, band, or assigned part rectangle. Width/height shrink with the intersection and clipping emits a warning, including for roles shifted by wrapped text.
- **AC-M6B-09:** Every generated textbox uses a top vertical anchor and disables autofit; generated XML has `bodyPr anchor="t"` and no `spAutoFit` element.
- **Verification:** PASS — focused M6b tests 30/30; `npm test` exit 0 with Python 180 total / 116 passed / 64 real-render integration tests skipped for missing Quarto/Bash/Pandoc, extension compile and 23/23 passed. Dev Container verification remains unrun because Docker engine access was denied by the sandbox. Independent Test / Review / Architecture: PASS.

## M6a: Style extraction and loading

- **AC-M6A-01:** `scripts/m6_style.py` parses the specified CSS-like selectors/properties, ignores unknown selectors/properties, raises on malformed blocks/declarations, and writes only the allowed selectors/properties with stable selector/property order and specified rounding.
- **AC-M6A-02:** `scripts/m6_extract.py` reads the slide map, skips unmapped slides, rejects unknown part names, excludes all placeholders from role inference except existing cover/toc placeholder extraction, classifies regular slide shapes in this order: named `<part>.<role>`, text markers (`タイトル` or case-insensitive `title` => title; `文章` or `内容` => body), positional text inference, then unassigned. Positional inference assigns text centered inside each card/bar to that frame, with the topmost text as title and remaining text as body; text centered inside band is `text`; compare text below a heading and within a column range bounded by slide edges and an inferred divider is body. If no divider establishes the compare column ranges, unresolved text remains unassigned. Positional image inference is limited to `cols3v`, `cols3h`, and `compare`. In `cols3v` / `cols3h`, a fully contained, unassigned, textless rectangle/rounded rectangle is inferred as `image` only when its card/bar has no confirmed image; compare uses divider-bounded columns with the same confirmed-image exclusion. One candidate per frame/column is selected leftmost then topmost; others remain unassigned, and inferred names are reported. `toc` has no positional image inference; even `toc.image` named shapes are assigned `image` only if they are a picture or have image fill. It aggregates matching text/image/frame instances, chooses representative values by the element-group rule in AC-M6A-06, extracts supported geometry/style values, and reports role counts, unassigned shapes, warnings, and theme-color details.
- **AC-M6A-03:** Frame margins use only assigned `card`, `bar`, `band`, `divider`, and `underline` instances on mapped part slides other than cover/toc, and only when fully in-bounds; excluded shape names are reported. Card/bar gaps use adjacent nonnegative pairs from same-row or same-column instances only, with rounded-value disagreement reported and the minimum selected. Fill-only wide band rectangles and images contained by cols3h bars are recognized. The representative deck frame margins are left 0.62cm, right 0.88cm, and top 1.85cm to two decimal places, unaffected by a wide overflowing body textbox.
- **AC-M6A-04:** `slidegen template extract <deck.pptx> --map <map.json> --out <style.css>` forwards arguments to the Python extractor and propagates its exit status.
- **AC-M6A-05:** `docs/M6_STYLE.md` and this task record describe the delivered format and workflow. Synthetic PPTX and style unit tests cover the required cases; `npm test` passes without changing the VS Code extension.
- **AC-M6A-06:** For each pattern part, extraction chooses one representative element by frame/column/band reading order (rows allow 1.0cm y jitter) and takes every role value from that element when present, falling back per missing role only. Style parsing/writing and extraction support `theme:<scheme>` and `theme:<scheme>@<brightness>` for fill, border-color, and font-color, including 0.05 brightness rounding and an extraction warning when unsupported color modifiers prevent brightness extraction.

#### M6a image-placeholder position inference (2026-12-09)

- **AC-M6A-02 / AC-M6A-03:** PASS — positional image inference is limited to `cols3v`, `cols3h`, and `compare`; `toc` is excluded and accepts images only through picture or image-fill classification, including when a non-image shape is named `toc.image`. Synthetic tests cover cols3h inference, confirmed-picture precedence, reporting, and rejection of blank rectangles on `toc`.
- **Verification:** focused extractor tests 21/21 PASS. `npm test` PASS — Python 145 total / 81 passed / 64 skipped; VS Code extension 23/23 passed / 0 skipped. The 64 skips require Quarto, Bash, and Pandoc (`real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`); real-render integrations were not run in this environment. TypeScript compilation PASS.
- **Independent gates:** Previous unresolved review findings are superseded by the management clarification; final independent gate results are recorded in the current M6a task entry.

### M6a execution record

- **AC-M6A-01 / 02 / 03:** PASS — style and synthetic-PPTX focused tests pass 9/9, including ordering/rounding, inference precedence, dimensions/gaps/frame, omitted theme colors, and reporting.
- **AC-M6A-04:** PASS — CLI test confirms map/output forwarding and child exit-code propagation.
- **AC-M6A-05:** PASS — docs and task/test plan updated. Shimmed Windows `npm test`: Python 129 total, 65 pass, 64 render-integration skips; extension 23/23. Skips require Quarto, Bash and Pandoc and were not run in the Dev Container.
- **Independent gates:** Test, Review and Architecture PASS. `.ai/MILESTONE.md` and `docs/ROADMAP.md` retain their pre-existing M4 / PPTX-to-Word milestone descriptions; the supplied task specification governed M6a scope.

## Purpose and format

Acceptance criteria define observable requirements before implementation. Keep IDs stable across follow-up revisions; add a new ID rather than reusing an old one.

```text
AC-M1-01: <observable requirement>
Verification: AUTOMATED | HUMAN_REQUIRED
Status: PASS | FAIL | UNVERIFIED | HUMAN_REQUIRED
Evidence: <test, log, or human confirmation>
```

`HUMAN_REQUIRED` is a verification method and also the status while a human gate is pending. A criterion is not complete while any criterion required for the current milestone is `FAIL`, `UNVERIFIED`, or `HUMAN_REQUIRED`. Criteria explicitly marked DEFERRED are not required for the current milestone; their gate becomes active when the stated future phase begins.

## M1: QMD -> PPTX -> Microsoft PowerPoint

M1 is the build-and-open capability. Marketplace publication and automatic extension delivery are cross-cutting release/distribution work and are not M1 exit criteria. Do not repeat the already confirmed Windows host bridge checks unless a future implementation changes that path.

### Existing Windows confirmations

- **AC-M1-01 — PASS (user-confirmed):** With the Local UI extension installed on Windows and the Workspace extension installed in the Dev Container, the normal command is visible, the container builds the selected QMD, and Windows Microsoft PowerPoint opens the correct generated PPTX. This confirms the two-host command route, host path mapping, and local `openExternal` for that tested setup.
### Required outcomes for this change

- **AC-M1-02 — DEFERRED (Release / Distribution):** Starting with the documented Windows + Docker Desktop + VS Code workflow and choosing **Reopen in Container** makes the public build-and-open command available without the user installing either VSIX or opening Extension Development Host. Both packages must land in their intended hosts: UI package on Windows Local, build package in the Dev Container Workspace host.
  - Verification: AUTOMATED configuration/package checks plus HUMAN_REQUIRED Windows Dev Containers GUI check before formal release.
  - Status: HUMAN_REQUIRED (DEFERRED until formal release; not an M1 completion criterion).
  - Evidence: Manual VSIX installation has been confirmed for M1 functionality. Automatic installation is a future release/distribution task; existing lifecycle `code --install-extension` attempts failed because `code` was absent, and `customizations.vscode.extensions` cannot point at a local VSIX.
- **AC-M1-03:** Extension host metadata follows current VS Code Remote Extensions guidance and the implementation does not depend on unavailable lifecycle-hook `code` commands or unsupported local-VSIX entries in `customizations.vscode.extensions`.
  - Verification: AUTOMATED source/config tests and official-specification review.
  - Status: PASS for the documented candidate mechanism.
  - Evidence: Workspace `extensionDependencies` + UI provider `api: "none"` matches official Remote Extensions guidance. This metadata does not claim automatic delivery is implemented or verified.
- **AC-M1-04:** A successful command invokes the existing `slidegen render` in the Dev Container and opens the expected same-stem final PPTX through the Windows-local UI extension.
  - Verification: AUTOMATED unit/integration checks; Windows E2E already PASS for the manually installed two-package setup and must only be repeated if the distribution change alters execution/routing.
  - Status: PASS for the manually installed two-host route.
  - Evidence: User-confirmed Windows build/open; 18 extension tests, Docker smoke, and representative five-slide `slidegen render` passed.
- **AC-M1-05:** A failed render or missing final PPTX does not request or open a file in PowerPoint.
  - Verification: AUTOMATED.
  - Status: PASS
  - Evidence: Extension failure/missing-output tests passed; the command returns no openable result.
- **AC-M1-06:** Failure to map the container result to a host path or failure to invoke the host opener does not turn a successful PPTX build into a failed render result.
  - Verification: AUTOMATED.
  - Status: PASS
  - Evidence: Extension bridge failure-path tests passed.
- **AC-M1-07:** `/work` to Windows host mapping continues to handle nested paths, spaces, and Japanese characters without corrupting the generated PPTX path.
  - Verification: AUTOMATED path tests; Windows path behavior from the existing successful real run is already user-confirmed for its tested path.
  - Status: PASS for automated mapping fixtures.
  - Evidence: Extension tests passed for Windows paths with Japanese/space characters, nested POSIX paths, and workspace-outside rejection. Previously confirmed Windows bridge was not rerun.
- **AC-M1-08:** Existing `slidegen render`, representative PPTX rendering, and docx generation remain functional.
  - Verification: AUTOMATED regression checks.
  - Status: PASS
  - Evidence: Docker root tests, smoke, isolated five-slide PPTX render/ZIP check, and DOCX template project generation/ZIP check passed.
- **AC-M1-09:** M0-rejected PPTX Preview, PDF.js, Webview preview, preview-only build scripts, and Preview-only LibreOffice are not reintroduced; QMD/PPTX watchers, PPTX-to-QMD, `assets.json`, stable IDs, conflict handling, PowerPoint Add-in, and PPTX-to-Word remain out of scope.
  - Verification: AUTOMATED repository/dependency/config scan plus independent review.
  - Status: PASS
  - Evidence: Automated package/scope scans and independent Review/Architecture reviews found no production reintroduction or M2+ implementation.
- **AC-M1-10:** Latest PR head CI runs the automated extension package/configuration checks and existing relevant repository regression checks; all pass.
  - Verification: AUTOMATED.
  - Status: PASS
  - Evidence: Latest PR head CI is the required evidence; local Docker smoke and regression gates also pass. Do not pin a historical SHA or workflow run number here.
- **AC-M1-11 — DEFERRED (Release / Distribution):** No extension is published to the Visual Studio Marketplace, and no public release/ownership decision is made without explicit human authorization.
  - Verification: HUMAN_REQUIRED at formal release time; automated review can confirm no publish command/workflow was run or added.
  - Status: HUMAN_REQUIRED (DEFERRED until formal release; not an M1 completion criterion).
  - Evidence: No publication action/workflow is part of M1. See the cross-cutting Release / Distribution gate in `docs/ROADMAP.md` and `.ai/HUMAN_GATES.md`.

## Release / Distribution (before formal public release; not an M1 gate)

Retain AC-M1-02 and AC-M1-11 as future release criteria. Marketplace publisher decisions, package publication, automatic extension placement, and post-publication Reopen E2E are not required to complete M1.

## Scope constraints

Do not implement QMD save watcher, PPTX save watcher, PPTX -> QMD, `assets.json`, stable IDs, conflict handling, PowerPoint Add-in, or PPTX -> Word. Preserve docx and existing `slidegen render`. Do not restore Preview/PDF.js/LibreOffice preview code.


## M2: Stable IDs and Element Layout

All AC-M2 gates have passed. AC-M2-04 includes the completed PowerPoint desktop save check recorded below.

- **AC-M2-01:** Missing stable IDs are generated only where needed, written back safely to QMD, and existing valid IDs remain unchanged.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m2_stable_ids_assets.py` verifies only missing IDs are added, existing IDs remain stable, and non-ID QMD content is preserved; atomic write helper is used.
- **AC-M2-02:** Duplicate `slide-id` or `element-id` causes a deterministic failure and is not silently repaired.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: Duplicate slide/element fixtures fail before source write and leave QMD unchanged.
- **AC-M2-03:** The element identity model is `element-id`; M2 implements image elements without creating a separate incompatible image-only identity system.
  - Verification: AUTOMATED + Architecture review
  - Status: PASS
  - Evidence: `elementId` / `type=image` model, source scan, and independent Architecture review.
- **AC-M2-04:** Generated PPTX carries the same slide/element stable IDs in metadata that survives the supported save/reopen path.
  - Verification: AUTOMATED where possible; HUMAN_REQUIRED only if actual PowerPoint save behavior cannot be reproduced reliably by the agent environment.
  - Status: PASS
  - Evidence: python-pptx 0.6.23 save/reopen tests pass. User confirmed Microsoft PowerPoint desktop overwrite-save, close, and reopen retained `slide.name` and picture `shape.name` IDs on the identified image slides; see H-M2-01 in `.ai/HUMAN_GATES.md`.
- **AC-M2-05:** First render with no saved layout uses the current placement engine and persists the resulting image rectangle to `<stem>.assets.json`.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: First postprocess creates schema v1 assets with integer auto-placement rectangle; CI integration fixture also exercises first render.
- **AC-M2-06:** Later render with valid saved layout applies the stored EMU rectangle before considering automatic placement.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: Second-run unit fixture verifies exact rectangle restoration, including engine-generated off-slide placement; CI integration asserts unchanged EMU rectangle.
- **AC-M2-07:** Changing the slide title while retaining `slide-id` does not break image association/layout.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: Stable slide ID matches the slide after title rename; covered by unit and CI integration fixtures.
- **AC-M2-08:** Changing the image source path while retaining `element-id` preserves the element's saved layout.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: Same element ID with changed source path restores the previous rectangle; covered by unit and CI integration fixtures.
- **AC-M2-09:** Invalid layout falls back for that element with a warning; stale entries are removed only after a successful render.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: Invalid values warn and fall back per element; sibling layouts remain intact; stale entries are pruned after successful postprocess only.
- **AC-M2-10:** `assets.json` stores schema/version, slide size and image-element layout only; title/body text is not duplicated as canonical persistent state.
  - Verification: AUTOMATED + Architecture review
  - Status: PASS
  - Evidence: Assets assertions check schema v1, slide size, integer geometry, and absence of title/caption; independent Architecture review passed.
- **AC-M2-11:** Existing image placement behavior, representative PPTX render, and docx generation remain functional.
  - Verification: AUTOMATED regression
  - Status: PASS
  - Evidence: PR #17 head CI run #62 passed root tests, existing smoke, Docker image build, representative two-pass Quarto/PPTX render with title/path/layout preservation, and DOCX render.
- **AC-M2-12:** M2 does not implement PPTX -> QMD import, watchers, sync, conflict handling, shape persistence, crop/rotation/z-order, Marketplace publication, or PPTX -> Word.
  - Verification: scope scan + independent Review/Architecture
  - Status: PASS
  - Evidence: Scope scan and independent Review/Architecture confirmed no M3+ production implementation.


## M3: PPTX -> QMD Import

M3 acceptance criteria are verified against the retained implementation and regression evidence below.

- **AC-M3-01:** `slidegen import <pptx>` accepts only an M3-managed presentation with valid managed marker/version/document-id, an existing same-stem QMD, and assets schema v2 carrying the same `documentId`; body hash alone is never sufficient to pair files. Unmarked legacy/arbitrary PPTX or document-id mismatch is rejected and must be re-rendered/repaired first.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` covers pairing, unmarked input and document mismatch rejection.
- **AC-M3-02:** Existing QMD YAML front matter remains byte-preserved while normal-slide content is rebuilt from the PPTX.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` front-matter byte-preservation fixture.
- **AC-M3-03:** Existing valid `slide-id` values identify managed normal slides; title edits, reorder, and deletion are reflected without changing surviving IDs. Malformed or duplicate IDs cause FAIL.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` stable ID, title edit, reorder/delete, malformed and duplicate ID fixtures.
- **AC-M3-04:** A newly added supported normal PowerPoint slide receives a new `slide-id` written to both rebuilt QMD and staged PPTX, while ambiguous ID-less title-layout slides cause FAIL instead of heuristic classification.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` new slide ID writeback and ambiguous title-layout fixtures.
- **AC-M3-05:** Supported text content (title, ordinary paragraphs, bullets, numbered lists) is reconstructed as normalized Markdown without claiming byte-for-byte source recovery.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` title, paragraph, bullet and numbered-list reconstruction fixtures.
- **AC-M3-06:** Existing image elements preserve `element-id`; move/resize changes update exact EMU geometry in assets; malformed or duplicate element IDs cause FAIL.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` geometry and element-ID validation fixtures. H-M3-01 additionally confirmed PowerPoint desktop move/resize changes import into QMD/assets and survive re-render.
- **AC-M3-07:** Assets schema v2 represents image crop with integer OOXML percentage values, reads schema v1 as no-crop, migrates safely to v2, rejects invalid crop, and re-applies crop on the next render without destructively modifying source images.
  - Verification: AUTOMATED + representative PowerPoint-compatible roundtrip + HUMAN_REQUIRED desktop PowerPoint save/reopen roundtrip (completed by H-M3-01).
  - Status: PASS
  - Evidence: `tests/test_m3_core.py`, `tests/test_m3_import.py`, and `tests/m3-pptx-qmd-roundtrip.sh` cover v1/v2, crop validation and reapplication. H-M3-01 confirms desktop crop import and visual preservation after re-render.
- **AC-M3-08:** Replacing image contents while preserving the identified picture shape keeps the same `element-id`; a newly inserted picture shape receives a new ID rather than being guessed as a replacement.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` verifies identified-picture replacement preserves identity and new shapes receive new IDs.
- **AC-M3-09:** New/changed picture bytes are extracted safely under `img/imported/<element-id>.<ext>` when required without overwriting a shared source image used by another element.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` verifies safe extraction and shared-source protection.
- **AC-M3-10:** Deleting a supported image removes its QMD/assets representation only after full import validation succeeds.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` deletion fixtures validate before staging changes.
- **AC-M3-11:** Template/user content classification is structural and fixture-backed: inherited master/layout content is ignored, supported placeholders/pictures and md-slide-tool caption companion textboxes are recognized deterministically, caption text roundtrips to the image caption, and unknown slide-local content that could be lost causes pre-commit FAIL.
  - Verification: AUTOMATED + Review/Architecture
  - Status: PASS
  - Evidence: `tests/test_m3_feasibility_fixture.py`, `tests/test_m3_import.py`, and independent Review/Architecture gates. H-M3-01 confirms a desktop-edited caption imports into QMD/assets and survives re-render.
- **AC-M3-12:** Import provides recoverable multi-file transactional consistency across QMD, assets, extracted images, and PPTX metadata writeback. Before a document-id exists, concurrent first M3 renders/imports serialize on a deterministic bootstrap lock derived from the canonical paired-QMD path. The process that performs or observes migration must acquire the corresponding document-id lock while still holding bootstrap, then release bootstrap; no unlocked handoff gap is permitted. Transaction state distinguishes prepared/committing/committed/rolling_back/rolled_back; create/replace/delete rollback is defined; handled commit failures roll back; simulated abrupt termination is recovered phase-specifically on the next render/import via journal and hash-checked backups.
  - Verification: AUTOMATED failure injection + crash-recovery simulation
  - Status: PASS
  - Evidence: `tests/test_m3_transaction.py` covers locking, concurrency, rollback, crash recovery and unknown-hash stop behavior.
- **AC-M3-13:** No persistent intermediate JSON becomes a second canonical store for title/body text; transaction metadata contains only recovery/identity/state information.
  - Verification: Architecture review + source scan
  - Status: PASS
  - Evidence: Architecture review and source/scope scan confirm QMD remains canonical for text; persistent assets contain layout state only.
- **AC-M3-14:** Existing QMD -> PPTX render, M2 stable assets behavior, M1 open workflow, and docx generation remain functional.
  - Verification: AUTOMATED regression
  - Status: PASS
  - Evidence: `tests/m2-render-regression.sh`, `tests/m3-pptx-qmd-roundtrip.sh`, DOCX render, and earlier successful smoke test.
- **AC-M3-15:** M3 does not implement watchers, automatic sync, full dirty-state conflict merge, arbitrary shape support, rotation/z-order, Marketplace publication, or PPTX -> Word.
  - Verification: scope scan + independent Review/Architecture
  - Status: PASS
  - Evidence: independent Review and Architecture scope checks found no watcher, sync, conflict-merge, arbitrary-shape, publication or Word-import work.
- **AC-M3-16:** M3-capable render writes a valid presentation-level managed marker, format version, document-id, reserved title role/caption companion metadata, and QMD normal-body SHA-256 baseline that survive the supported PPTX save/reopen path; the same document-id is persisted in assets schema v2. The first schema-v1 -> v2 migration generates exactly one document-id even under concurrent render attempts.
  - Verification: AUTOMATED + HUMAN_REQUIRED desktop PowerPoint save/close/reopen/import roundtrip (completed by H-M3-01).
  - Status: PASS
  - Evidence: `tests/test_m3_feasibility_fixture.py`, M3 import/transaction tests and real CLI roundtrip cover properties, IDs, title/caption markers and baseline. H-M3-01 confirms the desktop-edited presentation remains importable after save/close and that its caption/crop metadata is applied on re-render.
- **AC-M3-17:** The QMD normal-body hash uses the documented canonical-byte algorithm (UTF-8 BOM handling, front-matter delimiter boundary, CRLF/CR -> LF only, no Unicode/whitespace normalization). If the current canonical body differs from the hash embedded at render time, import fails before staging/commit with an explicit changed-since-render error; M3 provides no force-merge override.
  - Verification: AUTOMATED
  - Status: PASS
  - Evidence: `tests/test_m3_core.py` canonical-byte fixtures and `tests/test_m3_import.py` changed-since-render pre-stage rejection.
- **AC-M3-18:** The front-matter-generated title slide carries a reserved internal title-role marker independent of slide position. Moving/deleting it remains safe; duplicate marker or ambiguous marker loss causes FAIL. Fixtures cover new slides before/after the title slide.
  - Verification: AUTOMATED + Architecture review
  - Status: PASS
  - Evidence: `tests/test_m3_import.py` covers moved/deleted/duplicate/lost title markers and ambiguous classification; Architecture review passed.

- **AC-M3-19:** Before production M3 implementation, the current repository PPTX template/render output has a retained structural fixture proving explicit classification of supported placeholders, pictures and marked captions; unknown slide-local shapes remain rejectable without position/color/appearance heuristics. Fixture probes cover title/body/list XML, image bytes/format, raw crop reapplication, master/layout inheritance, custom properties, title/caption marker and stable-ID coexistence through python-pptx/Open XML save/reopen.
  - Verification: AUTOMATED + Test/Architecture review
  - Status: PASS
  - Evidence: `tests/fixtures/m3/structure.pptx`, `tests/fixtures/m3/selfintroduction/structure.pptx`, `tests/fixtures/m3/structure-report.json`, and `python tests/test_m3_feasibility_fixture.py`; real Dev Container renders completed from both repository template sources. This verifies package-level save/reopen, not a new Microsoft PowerPoint desktop save cycle.

## M4: Docker Sync Engine

M4 turns the M3 manual roundtrip into safe save-driven synchronization. AC IDs already introduced during design review remain stable; superseded lease-model criteria are retained as DEFERRED history rather than reused.

- **AC-M4-01:** A save of an eligible managed QMD triggers exactly one effective M3-capable render after debounce, without requiring the manual Build command.
  - Verification: AUTOMATED + HUMAN_REQUIRED Windows E2E
  - Status: PASS — `tests/test_sync_watch.py` asserts both hashes on render, import, and snapshot checkpoint advancement; trial import uses the checkpointed front matter hash.
- **AC-M4-02:** A save of the paired managed PPTX triggers exactly one effective M3 import after debounce, without requiring manual `slidegen import`.
  - Verification: AUTOMATED + HUMAN_REQUIRED Windows E2E
  - Status: PASS — QMD and PPTX one-sided changes, including front-matter-only QMD edits, resolve and complete through existing sync flows.
- **AC-M4-03:** Rapid duplicate filesystem events for one logical save are coalesced; correctness does not depend on a magic delay alone.
  - Verification: AUTOMATED
  - Status: PASS — the same-content integration test confirms `in_sync`, matching checkpoint fingerprints, and no import/render start.
- **AC-M4-04:** At most one render/import runs per managed document. Saves arriving while an operation is active become one coalesced pending intent and the newest state is re-evaluated after completion.
  - Verification: AUTOMATED concurrency tests
  - Status: PASS — genuine conflict, legacy checkpoints, and hash failures preserve conflict without changing synchronized files/checkpoints.
- **AC-M4-05:** Writes committed by md-slide-tool render/import are deterministically recognized by expected hashes/fingerprints and do not trigger an opposite-direction loop. A mismatching write is not silently suppressed.
  - Verification: AUTOMATED
  - Status: PASS — resolved event assertions and T-422–T-427 pause/open/approval regressions pass.
- **AC-M4-06:** Sync state persists/retains only minimal fingerprints/identity needed for synchronization and does not create a second canonical title/body text store.
  - Verification: Architecture review + source scan
  - Status: PASS — Dev Container `npm test` passed all 113 tests; syntax check, `git diff --check`, independent review, and architecture review passed.
- **AC-M4-07:** Before QMD -> PPTX auto-render, the system can determine whether the paired presentation is closed, open-saved, or open-dirty in desktop PowerPoint. Open-dirty causes conflict instead of automatic overwrite.
  - Verification: T-401 feasibility + HUMAN_REQUIRED Windows E2E
  - Status: UNVERIFIED
- **AC-M4-08:** Before PPTX -> QMD auto-import, VS Code's actual paired QMD editor dirty state is checked. Unsaved editor text causes conflict instead of automatic overwrite.
  - Verification: AUTOMATED extension tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-09:** Saved independent changes on both sides since the last successful synchronization are detected as conflict; M4 never silently selects QMD or PowerPoint as winner.
  - Verification: AUTOMATED
  - Status: UNVERIFIED
- **AC-M4-10:** Conflict notification uses non-destructive actions equivalent to **Cancel** and **Compare**. Cancel leaves both current states untouched.
  - Verification: AUTOMATED UI/state tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-11:** Compare can snapshot the latest unsaved PowerPoint state without force-saving the original presentation, using SaveCopyAs or equivalent, and the original dirty/saved state remains unchanged.
  - Verification: T-401 + HUMAN_REQUIRED Windows PowerPoint
  - Status: UNVERIFIED
- **AC-M4-12:** Compare can snapshot the latest unsaved QMD editor text without forcing a save to the real QMD file.
  - Verification: AUTOMATED extension tests
  - Status: UNVERIFIED
- **AC-M4-13:** Comparison snapshot/reconstruction is non-committing and cannot overwrite canonical QMD/PPTX/assets. Temporary artifacts are identifiable and safely cleanable.
  - Verification: AUTOMATED failure/recovery tests + Architecture review
  - Status: UNVERIFIED
- **AC-M4-14:** VS Code exposes useful per-document state (Synced/Building/Importing/Pending/Conflict/Error/Paused or equivalent), auto-starts synchronization for eligible pairs, and provides pause/resume.
  - Verification: AUTOMATED extension tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-15:** Operation failures do not enter infinite retry loops. A later save/retry can re-evaluate safely, while M3 transaction/recovery guarantees remain intact.
  - Verification: AUTOMATED failure injection
  - Status: UNVERIFIED
- **AC-M4-16:** Diagnostics distinguish render/import failure, remote/Dev Container disconnect, host bridge failure, and PowerPoint status/launch failure instead of reporting all as "build failed".
  - Verification: AUTOMATED + targeted E2E
  - Status: UNVERIFIED
- **AC-M4-17:** PowerPoint targeting remains correct with multiple presentations open; a similarly named or unrelated presentation is never used as the dirty-state/snapshot source.
  - Verification: T-401 + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-18:** M4 does not implement automatic semantic merge, final M5 winner-selection UI, keystroke-level live sync, incremental rendering, arbitrary-shape expansion, Marketplace publication, or PPTX -> Word.
  - Verification: scope scan + Review/Architecture
  - Status: UNVERIFIED
- **AC-M4-19:** Existing M1 build/open, M2 stable layout, M3 manual render/import and transaction recovery, and docx generation continue to pass regression tests.
  - Verification: AUTOMATED regression + CI
  - Status: UNVERIFIED
- **AC-M4-20:** Dirty-state/fingerprint validation is performed both before candidate work and immediately before canonical commit. If QMD or PowerPoint changes between those checks, the candidate is not published and the document is re-evaluated into PENDING/CONFLICT.
  - Verification: AUTOMATED race injection + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-21:** QMD and PPTX events arriving in the same debounce window are resolved by one pair-level state evaluation, never by event arrival order.
  - Verification: AUTOMATED
  - Status: UNVERIFIED
- **AC-M4-22:** The durable sync checkpoint includes a full-QMD fingerprint that detects front-matter-only edits and is committed/recovered in the same recoverable transaction boundary as the synchronized render/import outputs.
  - Verification: AUTOMATED crash recovery + Architecture review
  - Status: UNVERIFIED
- **AC-M4-23:** A crash cannot leave canonical outputs committed with a silently stale last-synchronized checkpoint that later authorizes overwrite. Restart/recovery either completes the matching checkpoint or stops for safe re-evaluation/manual recovery.
  - Verification: AUTOMATED crash injection
  - Status: UNVERIFIED
- **AC-M4-24:** The Workspace/Core -> Windows Local UI request/response path for PowerPoint state and comparison snapshot is explicitly correlated and fails closed on timeout, disconnect, restart, PowerPoint exit, malformed response, or stale response.
  - Verification: T-401 cross-host feasibility + AUTOMATED bridge tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-25:** Manual render/import and automatic sync never bypass the M3 document lock. Automatic DOCUMENT_BUSY becomes a bounded pending re-evaluation rather than spin retry or destructive failure.
  - Verification: AUTOMATED concurrency tests
  - Status: UNVERIFIED

### Superseded publication-lease criteria

AC-M4-26 through AC-M4-34 were introduced while exploring a layered publication-lease/filesystem-lease model. Neither that model nor the later destination-freeze/editor-close proposal is implemented by the current T-415–T-420 CLI/Core engine. These IDs are retained as design history and are not claims about current behavior.

- **AC-M4-26 — DEFERRED (superseded):** commit-barrier publication lease.
- **AC-M4-27 — DEFERRED (superseded):** QMD version-bound publication lease.
- **AC-M4-28 — DEFERRED (superseded):** PowerPoint exclusive publish lease.
- **AC-M4-29 — DEFERRED (superseded):** COMMITTING event handling under publication barrier.
- **AC-M4-30 — DEFERRED (superseded):** prior publication-barrier variant of DOCUMENT_BUSY handling.
- **AC-M4-31 — DEFERRED (superseded):** Core/Workspace QMD lease RPC.
- **AC-M4-32 — DEFERRED (superseded):** Windows-visible filesystem lease for every target.
- **AC-M4-33 — DEFERRED (superseded):** filesystem-lease expected-absence/CAS requirement.
- **AC-M4-34 — DEFERRED (superseded):** Windows-wide writer exclusion requirement.

### Deferred editor-integration design criteria (not implemented in T-415–T-420)

AC-M4-35 through AC-M4-60 describe a proposed editor-integration/freeze design. They are not capabilities of the current CLI/Core sync engine and must not be reported as implemented. The current automated scope and remaining QMD open-dirty gate are recorded under T-417–T-421 below. Keep these criteria UNVERIFIED until a separately approved implementation and its human checks address them.

- **AC-M4-35:** An open-saved paired PowerPoint presentation is temporarily closed without saving before QMD -> PPTX publication and the exact updated presentation is reopened after commit; an open-dirty presentation is never automatically closed.
  - Verification: T-401 + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-36:** A clean paired QMD editor can be temporarily frozen/closed for PPTX -> QMD publication and restored/reopened afterward without content loss or false dirty state; a dirty QMD is never automatically closed.
  - Verification: T-401 + AUTOMATED extension tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-37:** If M3 import still writes PPTX metadata, PPTX -> QMD synchronization does not keep the same PPTX actively editable in PowerPoint during that writeback. It either closes/reopens the clean presentation or uses a separately verified no-writeback design.
  - Verification: T-401 + AUTOMATED regression + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-38:** M4's formal concurrency guarantee covers VS Code for QMD and Microsoft PowerPoint desktop for PPTX. Arbitrary external writers during the short destination-freeze/commit interval are explicitly outside the M4 guarantee; M4 still performs final saved-state validation and M3 recoverable transaction handling.
  - Verification: Architecture review + documentation scan
  - Status: UNVERIFIED
- **AC-M4-39:** If destination close/freeze succeeds but publication or restore/reopen later fails, canonical file consistency follows M3 transaction/recovery and the UI/host failure is reported separately without pretending the opposite side is synchronized.
  - Verification: AUTOMATED failure injection + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-40:** T-401 proves the simplified destination-freeze operations and cross-host close/reopen/state requests using supported APIs before production implementation begins.
  - Verification: T-401 feasibility
  - Status: UNVERIFIED

- **AC-M4-41:** The VS Code Workspace extension is the automatic M4 orchestrator. It establishes a correlated pair freeze before starting any Core command that may run M3 recovery or publish files.
  - Verification: AUTOMATED extension/integration tests + Architecture review
  - Status: UNVERIFIED
- **AC-M4-42:** Reopening/editing before Core owns `committing` invalidates the freeze and yields zero destructive writes. After commit ownership, reopen is handled by the owning per-target mutation broker; it does not reuse the pre-ownership invalidation rule, and user work is preserved for post-transaction re-evaluation.
  - Verification: T-401 + AUTOMATED freeze-invalidation/broker tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-43:** Automatic M3 transaction recovery runs only after the paired VS Code/PowerPoint views are frozen. Before recovery commit ownership, invalidation yields zero destructive writes; after ownership, QMD/PPTX recovery mutations use the same broker/suspend rules as normal commit operations.
  - Verification: AUTOMATED crash/recovery integration + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-44:** Workspace -> Local UI freeze/restore/state requests and Local UI -> Workspace reopen-invalidation events are correlated by freezeSessionId; timeout/disconnect/restart cannot be interpreted as a valid freeze.
  - Verification: T-401 + AUTOMATED cross-host tests
  - Status: UNVERIFIED

- **AC-M4-45:** Workspace and Core coordinate freeze validity through one atomic shared guard keyed by documentId/freezeSessionId. Core must atomically claim `frozen -> committing` immediately before the first destructive transaction/recovery mutation.
  - Verification: AUTOMATED guard/race tests + Architecture review
  - Status: UNVERIFIED
- **AC-M4-46:** Reopen/edit before Core claims `committing` invalidates the guard and results in zero destructive writes. Reopen/edit after `committing` does not trigger ad-hoc rollback; supported-app reopen is rejected/re-closed, `pendingReopen` is recorded, and the transaction reaches a stable committed/rolled-back/manual-recovery state before re-evaluation.
  - Verification: T-401 + AUTOMATED first-write race tests + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-47:** A crash during `committing` leaves the M3 journal authoritative. A stale guard never authorizes recovery; a brand-new pair freeze/session is required before recovery can perform destructive writes.
  - Verification: AUTOMATED crash/recovery tests + Architecture review
  - Status: UNVERIFIED
- **AC-M4-48:** Checkpoint state after partial commit plus reopen/invalidation follows the M3 transaction outcome: committed output has the new checkpoint, rolled-back output has the old checkpoint, and ManualRecoveryRequired never fabricates a synchronized checkpoint.
  - Verification: AUTOMATED failure injection
  - Status: UNVERIFIED

- **AC-M4-49:** The `frozen -> invalidated` and `frozen -> committing` race is serialized by competing atomic rename of the same runtime state token. There is no stale read followed by unconditional state overwrite; exactly one transition wins.
  - Verification: AUTOMATED high-iteration race test + Architecture review
  - Status: UNVERIFIED
- **AC-M4-50:** Post-ownership reopen notification uses an append-only/create-if-absent `pending-reopen` marker and cannot overwrite the primary committing state.
  - Verification: AUTOMATED concurrency tests
  - Status: UNVERIFIED
- **AC-M4-51:** Every automatic Core process has a freezeSessionId-bound Workspace control channel. Core checks it before each destructive transaction/recovery mutation. Workspace/Local UI loss after commit ownership prevents the next mutation.
  - Verification: AUTOMATED IPC/failure-injection + T-401
  - Status: UNVERIFIED
- **AC-M4-52:** Control loss after one or more transaction operations causes a typed TransactionSuspended path that leaves the journal in `committing` and does not run the normal immediate rollback path. A new pair freeze/session is required before recovery resumes.
  - Verification: AUTOMATED partial-commit/crash tests + Architecture review
  - Status: UNVERIFIED
- **AC-M4-53:** A suspended transaction does not advance the durable sync checkpoint unless the transaction had already reached `committed`; recovery under a later valid freeze determines the final checkpoint/file state.
  - Verification: AUTOMATED checkpoint/recovery tests
  - Status: UNVERIFIED

- **AC-M4-54:** After commit ownership, a supported-app reopen is handled by the owning per-target mutation broker. For QMD/PPTX, freeze validation/re-establishment and the actual file mutation occur in one broker critical section; timeout/failure/unknown outcome causes TransactionSuspended instead of a later Core replace.
  - Verification: AUTOMATED IPC/broker race tests + T-401 + HUMAN_REQUIRED
  - Status: UNVERIFIED
- **AC-M4-55:** TransactionSuspended bypasses FileTransaction.commit()'s generic immediate-rollback path. Suspension during commit preserves a `committing` journal; suspension during rollback recovery may preserve `rolling_back`; both require later recovery under a new valid pair freeze.
  - Verification: AUTOMATED transaction failure injection + Architecture/Review
  - Status: UNVERIFIED
- **AC-M4-56:** A suspension after the final target replacement but before the journal is durably marked `committed` remains an incomplete transaction and is resolved by journal recovery, not inferred as successful from target hashes alone.
  - Verification: AUTOMATED crash/suspend fixture
  - Status: UNVERIFIED
- **AC-M4-57:** On startup, pending transaction journal detection/recovery precedes any use of the sync checkpoint to decide render/import/conflict. After recovery stabilizes, checkpoint and current fingerprints are re-read before pair evaluation.
  - Verification: AUTOMATED restart/recovery tests
  - Status: UNVERIFIED

- **AC-M4-58:** For automatic M4 QMD/PPTX writes, the component that owns the supported-app freeze performs the actual create/replace/delete in the same broker critical section and returns only a post-mutation result; Core never performs a later QMD/PPTX replace based on an earlier permission response.
  - Verification: T-401 + AUTOMATED broker/race tests + Architecture/Review
  - Status: UNVERIFIED
- **AC-M4-59:** A reopen injected after broker freeze validation but before the actual QMD/PPTX file operation cannot be silently overwritten: the broker must keep/re-establish the supported-app freeze through mutation or return NOT_MUTATED/UNKNOWN so Core suspends and recovery resolves the journal.
  - Verification: T-401 race probe + AUTOMATED broker failure injection
  - Status: UNVERIFIED
- **AC-M4-60:** QMD mutation is brokered by Workspace, PPTX mutation by Windows Local UI, while Core remains journal/transaction authority. Broker requests are correlated by documentId/freezeSessionId/transaction/op index and verify expected old hash/absence and final outcome.
  - Verification: AUTOMATED integration + T-401
  - Status: UNVERIFIED

- **AC-M4-61:** `slidegen status <QMD|PPTX>` reports the checkpoint classification and per-file fingerprint matches without invoking render/import or creating a checkpoint.
  - Verification: AUTOMATED CLI integration
  - Status: PASS — `tests/test_sync_checkpoint.py` verifies initial `no_checkpoint`, per-file output, and no implicit checkpoint creation; `tests/m3-pptx-qmd-roundtrip.sh` verifies status across render/QMD edit/PPTX edit/import.

### T-420 scoped acceptance criteria

- **AC-T420-01:** `slidegen pause <QMD|PPTX>` creates `.md-slide-tool/sync-paused`; repeated pause succeeds. `slidegen resume <QMD|PPTX>` removes it; repeated resume succeeds. `slidegen status` adds `Sync: paused|active` while preserving existing status lines.
  - Verification: AUTOMATED CLI integration tests.
  - Status: PASS — `tests/test_sync_watch.py::test_pause_resume_commands_update_project_marker_and_status` covers QMD and PPTX targets, idempotent messages, marker state, and status output.
- **AC-T420-02:** While paused, `watch --sync` continues stable judgments but performs neither render nor import; each distinct stable pending judgment/fingerprint emits one `sync_paused` JSON Lines event including `judgment` and `matches`. This applies when paused before watcher startup and when pause begins during watching.
  - Verification: AUTOMATED watcher integration tests.
  - Status: PASS — Dev Container real-render tests cover live QMD pause, PPTX pause, and startup-paused watch; each asserts one `sync_paused` event and no sync writes before resume.
- **AC-T420-03:** Removing the marker allows the existing synchronization flow to re-evaluate and process the pending change; conflict behavior remains unchanged during pause.
  - Verification: Dev Container real-render integration test and conflict regression test.
  - Status: PASS — QMD resume/render and PPTX resume/import/render reached `in_sync`; paused conflict regression emitted `sync_conflict`, no `sync_paused`, and no automatic writes.
- **AC-T420-04:** Existing `slidegen render`, M1–M3 paths, DOCX generation, and `watch` without `--sync` remain functional; scheduling, VS Code integration, and QMD open-dirty detection are not introduced.
  - Verification: `npm test`, regression checks, and independent Review/Architecture.
  - Status: PASS — Dev Container `npm test` ran 86 tests with no skips/failures; `bash tests/m2-render-regression.sh` passed PPTX and DOCX render; independent Review and Architecture passed; changes remain in CLI/Core sync orchestration.

### T-417 scoped acceptance criteria

- **AC-T417-01:** `slidegen watch <file> --sync` runs the existing render path once for each new stable `qmd_changed` fingerprint episode, then the pair returns to `in_sync` through the existing checkpoint transaction.
  - Verification: real-render integration test checks events, PPTX change, and `slidegen status`.
- **AC-T417-02:** Before render, an adjacent `~$<PPTX filename>` blocks synchronization and produces one `sync_blocked` JSON Lines event with `reason: "pptx_open"` per blocked episode. Removing the lock retries if the pair remains `qmd_changed`.
  - Verification: real-render integration test checks one block event and resume after lock removal.
- **AC-T417-03:** A failed render produces `sync_failed` with a reason and is not retried for the same stable QMD fingerprint; a later distinct stable QMD fingerprint can start a new attempt.
  - Verification: real-render integration test checks failure and silence for the same episode.
- **AC-T417-04:** Without `--sync`, watch behavior is unchanged. `conflict` does not invoke render; `pptx_changed` auto-sync is specified by AC-T418.
  - Verification: existing watcher integration test plus source-path review.

### T-418 scoped acceptance criteria

- **AC-T418-01:** With the PPTX closed, `slidegen watch <file> --sync` runs the existing M3 import and render path for each new stable `pptx_changed` episode; imported text and image layout are reflected in QMD/assets, and the pair returns to `in_sync`. Open-PPTX behavior is superseded by AC-T427-01.
  - Verification: Dev Container real-render integration test checks event sequence, imported QMD/assets changes, and final `slidegen status`.
- **AC-T418-02 (superseded by AC-T427-01 for reverse sync):** An adjacent PPTX lock blocks QMD → PPTX render. PPTX → QMD import uses the T-427 snapshot flow while locked.
  - Verification: QMD-origin lock block remains covered by `tests/test_sync_watch.py`; locked reverse import is covered by T-427.
- **AC-T418-03:** Import or render failure emits `sync_failed` with `phase` (`import` or `render`) and a reason, and the same change episode is not retried.
  - Verification: Dev Container integration tests inject an unsupported PPTX element for import failure and a failed render fixture; both check silence for the same episode.
- **AC-T418-04:** Conflict does not invoke import/render; `--sync`-less watcher, QMD-origin sync, `slidegen render`, and DOCX behavior remain unchanged.
  - Verification: existing watcher and regression suites plus source-path review.
- **AC-T418-05:** The required QMD open-dirty protection remains an acceptance gate; it is not waived by this implementation and T-418 is not fully accepted until unsaved VS Code QMD editor text is verified safe from overwrite.
  - Verification: HUMAN_REQUIRED Windows + VS Code integration.
  - Status: HUMAN_REQUIRED (UNVERIFIED; this task does not implement or verify QMD open-dirty detection).
  - Evidence: Existing QMD open-dirty requirement remains unresolved. Desktop PowerPoint dirty-state detection / host-side COM is explicitly out of scope per the T-418 instruction; this implementation uses only the specified adjacent PPTX lock-file gate.

### T-421 regression acceptance criteria

- **AC-T421-01:** One Dev Container real-render watch scenario covers initial `in_sync`, QMD edit → automatic render → `in_sync`, PPTX edit → automatic import and render → QMD/assets update → `in_sync`, both-side conflict with no automatic writes, and pause → pending change held → resume → `in_sync`.
  - Verification: `npm test` runs the scenario in `tests/test_sync_watch.py`; it is not a substitute for the separate QMD open-dirty HUMAN_REQUIRED gate.
- **AC-T421-02:** The complete npm suite and `tests/m2-render-regression.sh` preserve M1–M3 and DOCX render behavior.
  - Verification: Dev Container test output and regression script output are recorded in the T-421 completion report.

### T-427 open-PPTX import acceptance criteria

- **AC-T427-01:** With an adjacent PPTX lock and a stable valid snapshot, a genuine PPTX-only content change follows the existing T-424 approval or auto-import path using the snapshot. Approval imports QMD/assets, does not alter the locked PPTX bytes, skips render while the lock remains, and advances the checkpoint to the snapshot fingerprint so the pair is `in_sync`. Once the lock is removed, the deferred normalizing render runs and the pair remains `in_sync`.
  - Verification: Dev Container `tests/test_sync_watch.py` integration test.
  - Status: PASS — `test_open_pptx_imports_approved_snapshot_without_rewriting_open_file` verifies snapshot import, locked PPTX byte preservation, checkpoint/status, then exactly one deferred render after unlock.
- **AC-T427-02:** If snapshot import produces QMD/assets identical to current content while QMD still matches its checkpoint, the watcher emits `sync_checkpoint_advanced`, emits no import prompt, changes no QMD/assets/PPTX bytes, and advances only the PPTX checkpoint to the snapshot fingerprint.
  - Verification: Dev Container `tests/test_sync_watch.py` integration test using a byte-different resave.
  - Status: PASS — `test_open_pptx_byte_only_resave_advances_checkpoint_without_prompt` verifies parsed QMD/assets/image equivalence, no prompt/import, and the snapshot PPTX checkpoint hash.
- **AC-T427-03:** Without approval, a genuine locked-PPTX change changes neither QMD/assets nor checkpoint. A later stable save is evaluated from its newest snapshot and prompts again with the accumulated current content.
  - Verification: Dev Container `tests/test_sync_watch.py` integration test.
  - Status: PASS — `test_open_pptx_unapproved_change_is_held_and_new_save_prompts_for_latest_content` verifies no writes before approval and that a distinct save receives a new prompt and imports the latest content.
- **AC-T427-04:** If QMD also differs from its checkpoint, the watcher preserves `conflict` behavior and does not preflight-advance the checkpoint, prompt, or write either side.
  - Verification: Dev Container `tests/test_sync_watch.py` integration test.
  - Status: PASS — `test_open_pptx_and_qmd_changes_remain_conflict_without_checkpoint_advance` verifies no prompt or checkpoint/file writes.
- **AC-T427-05:** A snapshot that changes during copying or fails size/mtime stability, ZIP, or python-pptx validation causes no prompt, import, or checkpoint write; polling can retry and process a later valid snapshot.
  - Verification: Dev Container `tests/test_sync_watch.py` integration test with a corrupt snapshot.
  - Status: PASS — `test_invalid_open_pptx_snapshot_is_retried_on_next_valid_save` verifies corrupt input is ignored and a later valid snapshot is processed.
- **AC-T427-06:** With no PPTX lock, the existing import → render path is unchanged. Forward QMD → PPTX sync remains blocked while open; pause suppresses prompts; the existing T-424 dirty-QMD gate still precedes import.
  - Verification: Full `npm test` and existing sync-watch regression coverage.
  - Status: PASS — full Dev Container `npm test` passed 105 tests, including closed import/render, QMD-origin open block, T-422/T-423/T-424, and DOCX regressions.



### M4 follow-up: QMD render auto-open

- **AC-M4-62:** A successful QMD-origin render, including the initial build, publishes one `reopen-request.json` with `autoOpen: true` when the paired PPTX has no lock file. Open-PPTX episodes, pending-render normalization, and failed renders do not publish an auto-open request. Existing T-422 reopen confirmation and the request's 120-second expiry remain unchanged.
  - Verification: AUTOMATED watcher integration tests, PowerShell helper branch probe, request expiry regression, and UTF-8 BOM check.
  - Status: PASS — Pandoc-enabled `npm test` passed 138 Python tests and 11 VS Code extension tests. Startup QMD change, no-lock auto-open, open-lock confirmation, failure, pending-render exclusion, helper Start-Process dispatch, expiry validation, and BOM were verified.

## M5a: Content-equivalent conflict recheck

- **AC-M5A-01:** Every successful render/import/snapshot-checkpoint path records `contentHash`, computed from the T-427 normalized QMD Pandoc AST, normalized assets representation, referenced image byte hashes, and the SHA-256 of exact QMD front matter. The front matter is stored only as `frontMatterHash`, never as text. During PPTX trial-import comparison, the checkpointed `frontMatterHash` is used because PPTX import cannot reproduce QMD front matter. Old checkpoints without either hash remain unchanged and are not eligible for reclassification.
  - Verification: automated checkpoint schema and integration tests.
  - Status: PASS — render/import/snapshot tests assert both hashes, and the trial-import regression verifies the checkpointed front matter hash is used.
- **AC-M5A-02:** When byte fingerprints classify a stable state as `conflict`, content recheck classifies QMD-only content changes as `qmd_changed` and PPTX-only content changes as `pptx_changed`; each then uses the existing guarded sync flow.
  - Verification: container integration tests covering QMD render and PPTX import, plus existing open/dirty/approval/pause regressions.
  - Status: PASS — QMD and PPTX one-sided changes, including front-matter-only QMD edits, resolve and complete through existing sync flows.
- **AC-M5A-03:** If both sides differ from checkpoint but their content hashes match, watcher advances the checkpoint using current files and emits `in_sync` without import or render.
  - Verification: container integration test asserts no converter calls and checkpoint matches current files.
  - Status: PASS — the same-content integration test confirms `in_sync`, matching checkpoint fingerprints, and no import/render start.
- **AC-M5A-04:** If both sides differ from checkpoint and each other, content hashing fails, or an old checkpoint lacks `contentHash` or `frontMatterHash`, watcher preserves conflict behavior and writes no synchronized files/checkpoint; only genuine conflict emits `sync_conflict`.
  - Verification: container integration tests for genuine conflict, hash failure, and old checkpoint.
  - Status: PASS — genuine conflict, legacy checkpoints, and hash failures preserve conflict without changing synchronized files/checkpoints.
- **AC-M5A-05:** A conflict reclassified to a non-conflict emits `sync_conflict_resolved` with the resulting judgment. Existing pause, PPTX-open render block, VS Code import approval, and QMD dirty gate remain in force.
  - Verification: event assertions and T-422 through T-427 regression suite.
  - Status: PASS — reclassification event assertions and T-422–T-427 pause/open/approval regressions pass.
- **AC-M5A-06:** `npm test` passes all tests, including M1-M3, DOCX, and T-422 through T-427 regressions; M5a design and test behavior are documented.
  - Verification: full `npm test`, self-review, and documentation review.
  - Status: PASS — Dev Container `npm test` passed all 113 tests; syntax check, `git diff --check`, independent review, and architecture review passed. The independent Test Agent could not access the Dev Container to rerun it.
- **AC-M5A-07 (Issue #100):** Content comparison maps Pandoc `SoftBreak` nodes inside `Para`/`Plain` blocks to `Space` without changing QMD bytes. `LineBreak`, headings, list/block structure, blank-line paragraph boundaries, and fenced code remain distinct. Checkpoint hashing, conflict recheck, and slide-level conflict comparison treat only ordinary paragraph soft-break differences as equivalent; a real one-sided edit remains detectable.
  - Verification: deterministic AST/hash and slide-diff tests plus a Pandoc-enabled real-render watcher roundtrip; run the full suite with Pandoc available and unavailable, recording skips and reasons separately.
  - Status: PASS for automated coverage — Dev Container `npm test` passed 143 Python and 12 extension tests with Pandoc/Quarto/Bash available, 0 skipped (349.682 seconds). Pandoc-absent host run passed all 35 executed Python tests and 12 extension tests; 54 real-render integration tests skipped because Quarto, Bash, and Pandoc are unavailable on the host. This is not a full-suite pass.

## M5b: 本物の競合の差分表示と解決

- **AC-M5B-01:** 安定した本物の競合は1 episode につき一度 `conflict.json` を生成し、slide-id ごとに QMD / 試行 import の本文行、heading、画像差分、片側だけのスライドを記録する。安全な試行 import ができない場合も `slides: []` の記録を残し、選択を無効にする。画像のバイナリ差分は表示しない。
  - Verification: Dev Container watcher integration tests.
  - Status: PASS — Dev Container integration tests cover line/text and image-content differences, slides missing on each side, and a failed trial import that publishes an empty, non-resolvable conflict manifest without modifying synchronized files.
- **AC-M5B-02:** VS Code は5秒ポーリングで新しい conflictId を一度通知し、「差分を見る」で QMD 基準の選択 Webview を開く。既定はQMD。解決適用時だけ `conflict-resolution.json` を書き、閉じるだけでは変更しない。
  - Verification: extension unit tests, TypeScript check, package, GUI gate.
  - Status: HUMAN_REQUIRED - automated extension checks and VSIX packaging passed; Windows VS Code notification and Webview interaction remains pending.
- **AC-M5B-03:** watcher は一致する conflictId の選択だけを適用し、スライド単位で現在のQMD本文またはPPTX試行 import を混ぜてQMD/assetsを組み立てる。読み取り・適用失敗とID不一致ではQMD/PPTX/assets/checkpointを変えず競合を維持する。
  - Verification: Dev Container integration tests.
  - Status: PASS - integration tests cover mixed choices, stale IDs, malformed JSON, transient read failures, invalid UTF-8, conflict preservation, and retry.
- **AC-M5B-04:** PPTXが閉じていれば解決QMDからrenderしcheckpointを進める。PPTXが開いていればPPTXを書かず、解決QMDとpending render状態を記録し、閉じた後だけrenderする。解決書き込み直後にM5aが再競合にしない。
  - Verification: Dev Container integration tests for closed/open PPTX.
  - Status: PASS - integration tests cover closed/open PPTX, pending render, render after unlock, and final in_sync state.
- **AC-M5B-05:** 解決後にconflict markerを消し、既存M1–M3 / DOCX / T-422〜T-427 / M5aの動作を保つ。拡張バージョンは0.2.0、ローカルVSIXを更新する。
  - Verification: full `npm test`, extension check/package, review.
  - Status: PASS - Dev Container npm test passed 123 Python tests and 2 extension tests; version 0.2.0 VSIX packaged; Review, Test, and Architecture passed. GUI remains under AC-M5B-02.

## M5b buffer-diff flow acceptance addendum (fix round 2)

- **AC-M5B-06:** `vscode-buffer.json` binds its capture to the exact blocked PPTX fingerprint. `buffer-diff.json` stores only diff identity/fingerprint/hash/path metadata and the conflict-shaped per-slide text payload; Apply locates selected sections in the hash-verified live editor buffer and preserves front matter/unselected content.
  - Verification: extension schema/section-edit tests and watcher stale-capture integration test.
  - Status: UNVERIFIED pending focused and full-suite rerun.
- **AC-M5B-07:** A buffer-diff episode is permanently deleted when the watcher observes a different stable PPTX fingerprint; restoring the previous PPTX fingerprint cannot reactivate the old choice.
  - Verification: changed-then-restored watcher integration test and backend helper test.
  - Status: UNVERIFIED pending focused and full-suite rerun.
- **AC-M5B-08:** A saved PPTX-side buffer choice advances the checkpoint to `in_sync` only after full QMD content, assets, and referenced image comparison succeeds. QMD remains untouched while dirty.
  - Verification: Dev Container watcher integration test using a candidate-import QMD save and checkpoint fingerprint assertions.
  - Status: UNVERIFIED pending focused and full-suite rerun.
- **AC-M5B-09:** Real VS Code dirty-buffer WorkspaceEdit behavior and PowerPoint COM prompts are validated on Windows.
  - Verification: manual VS Code / PowerPoint check.
  - Status: HUMAN_REQUIRED.

## Issue #106: Refresh VS Code QMD after approved import

- **AC-106-01:** While the document remains open and clean and disk content equals the editor buffer, the scheduled refresh keeps polling so it can observe the later watcher write.
  - Verification: AUTOMATED pure decision test.
  - Status: PASS — extension suite verifies the unchanged state returns `wait`.
- **AC-106-02:** Once disk content differs from a clean editor buffer, refresh reverts the document; dirty or closed documents stop without reverting; reaching the existing 60-attempt limit stops polling.
  - Verification: AUTOMATED pure decision tests for each outcome.
  - Status: PASS — extension suite verifies changed/clean `revert`, dirty/closed/max `stop`.
- **AC-106-03:** The VS Code extension package version is 0.2.3, with no Python watcher changes.
  - Verification: AUTOMATED package/source diff review.
  - Status: PASS — package metadata is 0.2.3; no watcher/Python files changed.
- **AC-106-04:** The complete repository test suite passes with Pandoc available and unavailable; any skipped integration tests and their reasons are explicitly reported.
  - Verification: AUTOMATED.
  - Status: UNVERIFIED — Pandoc-present `npm test` passed (138 Python, 12 extension); no-Pandoc `npm test` exited 0 but skipped 51 real-render integration tests because Pandoc was unavailable. CI has not run on this unpushed commit.


## Issue #107: Carry QMD reopen approval through conflict resolution

- **AC-107-01:** A fresh T-423 approval for the QMD-origin `qmd_changed` episode remains associated with that episode if PowerPoint closes and both sides then form a conflict. After the conflict is resolved and the deferred render succeeds with the deck closed, the watcher writes one `reopen-request.json` for the paired PPTX without another prompt. The matching `reopen-approved.json` remains available until the host helper handles the request, then is consumed without another prompt. The existing 300-second freshness limit remains enforced.
  - Verification: Dev Container watcher integration test checks the blocked QMD change, approval, post-close conflict, resolution, successful pending render, and matching reopen request. A Windows PowerShell helper probe verifies the request is opened through the approval path and both state files are consumed without a confirmation dialog.
- **AC-107-02:** A conflict resolved while the deck is closed does not reopen it without a matching fresh approval. Existing #104 open-at-resolution prompt/approval/deferred-render flow, T-422 confirmation, and #105 auto-open exclusions remain unchanged.
  - Verification: negative closed-deck integration test plus existing T-422, T-423, pending-render, and auto-open regression tests.
- **AC-107-03:** Pandoc-present and Pandoc-absent test runs report suite totals and skip counts/reasons; a run with required integration tests skipped is not called a full-suite pass.
  - Verification: full test harness in both environments and recorded outputs.
  - Status: PASS. Pandoc-present `npm test`: 140 Python tests and 12 extension tests, no skips. Pandoc-absent `npm test`: 140 Python tests, 53 real-render integration skips, 12 extension tests; non-skipped checks passed and the run is not claimed as a full-suite pass.

### Issue #107 execution record (2026-12-07)

- AC-107-01 / AC-107-02: PASS: the two new Dev Container real-render watcher integration tests passed; existing #104 and related reopen regressions passed in the full suite. `tests/test_reopen_helper.ps1` passed with a mocked process launch, verifying approval-based no-dialog open and consumption of both helper state files.
- Pandoc-present Dev Container `npm test`: PASS: Python 140/140, VS Code extension 12/12, 0 skipped (339.162 seconds). A prior full attempt had one transient existing event timeout; its isolated rerun passed, followed by this green full run.
- Pandoc-absent `npm test`: PASS for available checks (not a full-suite pass): Python 140 total, 53 real-render integration tests skipped because Pandoc was hidden from PATH (the test gate also lists Quarto/Bash prerequisites), 87 executed successfully; extension 12/12. This is not recorded as a full-suite pass.
- `py_compile`, `git diff --check`, and independent Review / Test / Architecture gates: PASS. PR #45 CI Smoke test passed on head 0ff18ab; desktop PowerPoint UI was not exercised.

## Issue #108: Recoverable trial-import failure conflicts

- **AC-108-01:** When trial import fails, the exact exception message is retained in the empty conflict record and the matching `sync_conflict` event. The normal conflict record and event protocol remain unchanged when slide diffs are available.
  - Verification: watcher integration test with a PPTX whose assets `documentId` does not match; assert message in both outputs and no synchronized-file/checkpoint mutation from the failed trial import.
  - Status: PASS — Pandoc-enabled Dev Container integration test verified the mismatch reason in both outputs and preserved synchronized bytes.
- **AC-108-02:** An empty-diff conflict panel displays the recorded reason and offers a QMD-whole-deck resolution. The request uses a separate, conflictId-bound file/format; existing `conflict-resolution.json` remains backward compatible and per-slide resolution behavior is unchanged.
  - Verification: extension tests cover reason rendering/parsing and creation of the whole-QMD request; existing slide-resolution tests remain passing.
  - Status: PASS — extension tests 14/14; empty-diff reason and dedicated request writer are covered.
- **AC-108-03:** Watcher validates and applies the whole-QMD request by rendering the current QMD through the existing synchronization pipeline, clearing conflict state and converging to `in_sync`. Stale/malformed requests do not mutate synchronized content. No PPTX-whole-deck choice is offered for an unimportable deck.
  - Verification: the same documentId-mismatch watcher integration scenario sends the panel-equivalent whole-QMD request and waits for render success and `in_sync`.
  - Status: PASS — the integration scenario rendered from QMD, reached `in_sync`, and removed conflict/request markers. Whole-resolution validation also rejects non-empty slide diffs.
- **AC-108-04:** Extension package version is 0.2.4; existing slide-level conflict flow, `slidegen render`, DOCX, and M1–M5 regressions remain intact.
  - Verification: extension check/package and full test harness.
  - Status: PASS — extension version 0.2.4; Pandoc-enabled full `npm test` passed.
- **AC-108-05:** Complete test suites pass with Pandoc available and unavailable. Report totals and skip counts/reasons separately; a Pandoc-absent run that skips required real-render integration tests is not a full-suite pass.
  - Verification: full `npm test` in both environments.
  - Status: PARTIAL — Pandoc-present full suite passed (Python 145/145, extension 14/14, 0 skips). Pandoc-absent suite ran 145 Python tests with 55 real-render integration skips and passed extension 14/14; because required integration tests were skipped, the Pandoc-absent run is not a full-suite pass.

## Issue #109: Three-way merged conflict resolution

- **AC-109-01:** Every render, import, applied conflict resolution, and other checkpoint-advance path stores the exact synchronized QMD bytes at `.md-slide-tool/checkpoints/<document-id>.baseline.qmd` in the same safe commit boundary; checkpoint JSON schema remains unchanged.
  - Verification: automated render/import/conflict-resolution and checkpoint-advance tests compare baseline bytes with synchronized QMD bytes.
  - Status: PASS — Pandoc-enabled Dev Container `npm test` passed all 155 Python tests with no skips; render, import, direct checkpoint advancement, conflict apply, and fallback integration assertions confirmed baseline bytes match synchronized QMD.
- **AC-109-02:** Conflict slides include `mergedText`, computed by line-based three-way merge from baseline, current QMD and trial-import PPTX text, including headings. One-sided and identical changes are adopted; distinct pure insertions at the same location are ordered QMD then PPTX without markers; other overlapping changes use the specified QMD/PPTX conflict markers. Missing baseline/slide falls back to QMD text.
  - Verification: deterministic unit coverage for every specified merge case and baseline fallback.
  - Status: PASS for deterministic unit coverage — all seven merge cases and missing-baseline / missing-slide fallback cases pass in `ConflictDiffTests`.
- **AC-109-03:** `conflict-resolution.json` accepts `choices` values `qmd`, `pptx`, and `merged`. The `mergedTexts` key set exactly matches merged choices, each value is text without lines beginning `<<<<<<<` or `>>>>>>>`, and invalid requests preserve the conflict without modifying synchronized files. Legacy resolutions without `mergedTexts` remain valid when no slide selects merged.
  - Verification: integration tests for valid merged application and missing/extra/marker-bearing payload rejection.
  - Status: PASS — the Pandoc-enabled full suite passed watcher tests for edited merged application, missing-baseline fallback, and rejection of missing/extra/marker-bearing payloads while preserving conflict state; protocol and lock revalidation unit tests also passed.
- **AC-109-04:** The VS Code panel adds an editable third “結合する” choice initialized from `mergedText`; merged text is sent in `mergedTexts`. Marker-bearing text prevents Apply and shows a clear reason. Merged slides use QMD asset handling. Existing choices and #108 whole-document resolution keep working.
  - Verification: extension unit tests, TypeScript check and VSIX packaging; Windows VS Code interaction remains HUMAN_REQUIRED.
  - Status: HUMAN_REQUIRED — extension tests 16/16, TypeScript compilation and VSIX packaging pass; actual Windows VS Code Webview interaction remains pending under H-M5B-01.
- **AC-109-05:** Extension metadata and `scripts/devcontainer-setup.sh` use version/VSIX name 0.2.5, and `docs/M4_SYNC_ENGINE.md`, `.ai/TASKS.md`, and `.ai/TEST_PLAN.md` document the feature.
  - Verification: source/package checks and documentation review.
  - Status: PASS — package metadata and setup filename use 0.2.5; VSIX packaging succeeded and the required docs are updated.
- **AC-109-06:** All automated suites pass with Pandoc available and unavailable; report Python and extension totals plus skip counts/reasons independently. A Pandoc-absent run that skips required integration tests is not a full-suite pass. Existing slide-level choices, #108 whole-document resolution, render, DOCX, M1–M5 regressions remain intact.
  - Verification: full `npm test` in both environments and independent Test / Review / Architecture gates.
  - Status: PARTIAL — Pandoc-enabled Dev Container `npm test` passed Python 155/155 and extension 16/16 with 0 skips (334.648 seconds). With Pandoc/Quarto hidden, the suite ran 155 Python tests: 96 passed and 59 real-render integration tests skipped because Quarto, Bash, and Pandoc were unavailable; extension 16/16 passed. The absent run is not a full-suite pass.

## Issue #110: Preserve QMD soft line breaks in trial-import candidates

- **AC-110-01:** `preflight_snapshot_import` restores QMD line formatting for candidate body lines whose content is equivalent under the existing Pandoc AST soft-break normalization. It operates only on matching slide IDs and body text, chooses the longest matching contiguous QMD run greedily from the start, and never reuses a QMD line.
- **AC-110-02:** Blank lines, headings, list items, fenced code and code contents, image/link-only or other non-paragraph lines, and hard breaks delimit or exclude runs. Changed candidate content remains unchanged. Slides found on only one side are not reformatted. A fully equal result flows through existing content recheck to `in_sync`.
- **AC-110-03:** The behavior is exercised through the shared preflight for regular PPTX import, conflict PPTX text and PPTX resolution, #109 merged PPTX proposals, and buffer-diff candidates. Conflict resolution keeps PPTX-edited content while restoring QMD formatting for equivalent text.
- **AC-110-04:** #100 soft-break-only comparisons remain non-conflicting; #109 merged conflict resolution, existing render behavior and DOCX functionality remain intact. No VS Code extension change is required; do not bump its version unless extension code actually changes.
- **AC-110-05:** The complete `npm test` suite passes with Pandoc available and unavailable. Report Python/extension pass and skip counts and reasons separately. If required integration tests are skipped, do not report the run as a full-suite pass.

### Issue #110 execution record (2026-12-07)

- **AC-110-01 / AC-110-02:** PASS — unit coverage verifies matching two-line restoration, content changes preserved, greedy longest-match selection, no source-line reuse, slide-id matching, multiple candidate lines, blank / heading / list / fence / image / link / reference / thematic-break boundaries, hard-break exclusion, and unresolved versus defined reference labels.
- **AC-110-03:** PASS — Dev Container real-render integrations passed for regular import, PPTX-selected conflict resolution, #109 merged proposal, and buffer-diff candidate (4/4).
- **AC-110-04:** PASS — full Pandoc-enabled suite includes #100 soft-break and #109 merge regressions; existing render and DOCX suites passed.
- **AC-110-05:** PARTIAL — Pandoc-enabled `npm test`: Python 170/170, 0 skipped; extension 16/16, 0 skipped. With Pandoc and Quarto hidden: Python 170 total, 107 passed, 63 real-render integrations skipped because `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`; extension 16/16, 0 skipped. The absent-tools run is not a full-suite pass.
- Independent Test / Review / Architecture gates: PASS for automated scope. Windows VS Code version unchanged at 0.2.5; no extension source changed.

## Issue #111: Status terminal, repository-wide helper, and new-deck supervision

- **AC-111-01:** The VS Code extension creates one `md-slide-tool` pseudo-terminal on activation and recreates it if closed. For open decks, a pure function maps previous/new `sync-state.json` judgments and `blockedReason`, plus `reopen-request.json` / `conflict.json` presence, to a timestamped, deck-named single-line log with a stage bar. It covers build/import start and completion, conflict detection/resolution, PowerPoint reopen, blocked reason, and other transitions to `in_sync`. Existing status bar text and watcher state-file protocols remain unchanged.
- **AC-111-02:** Extension unit tests cover the pure log-row decision for each required transition, including conflict presence/removal, reopen-request appearance, blocked reason, and generic `in_sync`; extension tests, compilation, and VSIX packaging pass. Package and Dev Container VSIX pin use version 0.2.6.
- **AC-111-03:** `scripts/host/reopen-powerpoint.ps1` accepts a repository root and processes `reopen-request.json` and `reopen-prompt.json` in descendant deck state folders. Passing a deck folder with an immediate `.md-slide-tool` preserves single-deck behavior. Existing expiry, auto-open, confirmation timeout, file consumption, and UTF-8 BOM rules remain in force, with in-flight / completed request deduplication.
- **AC-111-04:** `scripts/watch_supervisor.py` discovers only `projects/<name>/<name>_pptx.qmd`, starts one `python3 scripts/m3_entry.py watch <qmd> --sync` process per deck, and detects an already-running exact invocation even when it was started outside the supervisor or predates supervisor startup. It stops a deck's watcher when its folder disappears, first using SIGINT and falling back after timeout. Process discovery/start/stop are injectable and unit tested without launching real watcher processes. The documented resident start command is present in `docs/M4_SYNC_ENGINE.md`.
- **AC-111-05:** `tests/test_reopen_helper.ps1` verifies repository-root multi-deck processing and legacy deck-folder mode. Existing helper expiry, dialogs, approvals, and request consumption behavior remain covered.
- **AC-111-06:** `.ai/ACCEPTANCE_CRITERIA.md`, `.ai/TASKS.md`, `.ai/TEST_PLAN.md`, and `docs/M4_SYNC_ENGINE.md` describe the delivered behavior. Full `npm test` passes with Pandoc present and absent; Python/extension totals, skip counts, and reasons are recorded separately. A run skipping required integration tests is not called a full-suite pass.

### Issue #111 execution record (2026-12-07)

- **AC-111-01 / AC-111-02:** Automated status-log function tests, TypeScript compile, and VSIX packaging PASS. Windows VS Code terminal lifecycle and live transitions remain HUMAN_REQUIRED.
- **AC-111-03 / AC-111-05:** Windows PowerShell helper tests PASS for approval-based deck mode and repository-root mode with two deck requests plus a prompt; PowerShell parser and UTF-8 BOM checks PASS.
- **AC-111-04:** Supervisor unit tests PASS 6/6, including direct project discovery, prior exact watcher detection, duplicate prevention, folder-removal stop, and graceful signal escalation. `py_compile` PASS.
- **AC-111-06:** Pandoc / Quarto available Dev Container `npm test`: PASS, Python 176/176 and extension 25/25, no skips (354.068 seconds). With Pandoc, Quarto, and Bash hidden by a temporary PATH whitelist: Python 176 total, 113 passed and 63 render integrations skipped; extension 25/25, no skips. Skip reason: `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`. The absent-tools run is not a full-suite pass.
- **Independent gates:** Review PASS; Architecture PASS. No automated blocker remains. Windows VS Code / PowerPoint dialog and COM behavior remains HUMAN_REQUIRED.
