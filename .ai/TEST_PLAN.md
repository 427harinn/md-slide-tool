# TEST_PLAN

## Slide identity correction boundary (PR #114)

- Exercise new freeform/legacy headings with omitted, repeated human-readable, and canonical slide IDs. Verify only real heading attributes are parsed, noncanonical values receive unique UUIDs and one location-aware old-to-new warning each, other attributes remain unchanged, persisted QMD is stable on the next render, and duplicate canonical IDs show both page numbers/titles without changing saved files.
- Exercise MCP `deck_update` identity reconciliation: saved UUIDs survive rename/reorder, unprotected unique-title fallback remains available, and preserved pages missing/duplicating their saved UUID stop before any QMD/PPTX/manifest write. Verify a real preserved PPTX shape remains on its UUID page after rename/reorder; explicit `unlock_preserved` remains the only removal path.
- Verify separated key matching is unchanged, and direct/internal freeform generation plus `element-id` tests continue to pass. Error details vary by mode/cause; image, dependency, and connection failures must not receive slide-ID instructions.
- Verify executable freeform guide example has effective `slide-elements` on every page, syntax fragments are labeled, and instructions preserve normal human GUI/CLI editing, imports, and internal `python-pptx` use while prohibiting AI substitute-PPTX delivery after MCP failure.
- Run `tests.test_m2_stable_ids_assets`, `tests.test_freeform_pptx`, `tests.test_freeform_import`, `tests.test_mcp_server`, separated tests identified in source, then `npm test`, `py_compile`, and `git diff --check`. Separate existing baseline failures and all skips from PASS. Record MCP API render/update QMD, warning, preview and preserved-shape evidence.

## Stronger template material and independent visual audit (2026-12-16)

- Assert MCP instructions direct the producer to get_creation_guide, which returns both canonical documents; assert the workflow defines the ordered retrieval and pre-QMD design/material inventory.
- Assert selected material values are explicit, additions fill only missing roles and match nearest materials, and deviations require a named purpose.
- Assert independent source acquisition, every-page QMD/preview review, PPTX style inspection when needed, checklist coverage, finding format, same-deck repair, and full re-audit are documented.
- Run focused `tests.test_mcp_server`, applicable `tests.test_freeform_pptx`, full Python and VS Code extension suites when available, `py_compile`, and `git diff --check`. Report unavailable environment gates as UNVERIFIED or HUMAN_REQUIRED.

## Freeform generation follow-up (2026-12-15)

- Inspect `deck_upload_image`'s returned `src`, then test that exact value through QMD parsing and PPTX embedding. Also test a bare filename in `images/`, and missing/unembeddable paths; each failed embed must emit a warning.
- Generate and reopen a freeform PPTX containing `type: arrow`; assert it is a block-arrow shape with nontrivial shaft/head geometry and verify the documented schema.
- MCP tests assert successful `deck_render` and `deck_update` responses expose the exact QMD and PPTX paths, and their descriptions explain image `src`, arrow use, and direct saved-folder PPTX access.
- Run focused freeform generator/MCP tests, Python compile, relevant legacy-render/DOCX regressions, and `git diff --check`. Render a representative real deck containing an uploaded image and block arrow and inspect its preview; if the connected MCP or visual environment is unavailable, record the precise HUMAN_REQUIRED gate.
- **Execution record (2026-12-15):** In an isolated writable test copy populated with Git HEAD Waves Blue / Company Blue template assets (the user's working-tree deletions were preserved), focused `tests.test_freeform_pptx` and MCP description, render/update path, notes summary, and image-upload tests ran 30/30 PASS. Legacy QMD preparation and M2 stable asset regression tests ran 5/5 PASS. `py_compile` and `git diff --check` PASS. A broader run of both full modules ran 77 tests: 76 passed and the existing `test_deck_render_creates_first_m3_assets_with_document_uuid` failed because it produced zero assets files; the identical failure reproduced with Git HEAD `mcp/server.py` and baseline test source, so it is not caused by this diff. The connected `templates_list` / preview MCP endpoint returned HTTP 429, preventing the requested end-to-end visual check. HUMAN_REQUIRED: retry the real-deck image + block-arrow preview after the MCP connection is available.

## AI deck authoring workflow (2026-12-14)

- Assert the `deck_render`, `deck_update`, `deck_upload_image`, and `deck_preview` descriptions contain the required single-deck freeform route, image element flow, notes coverage check, and AI-only substitute-PPTX prohibition; preserve allowed manual editing/import behavior.
- Assert a successful new-deck response tells the AI to preserve `deck_id`, update QMD through `deck_update`, inspect `deck_get_qmd` and all previews, and require complete presenter notes.
- Create a synthetic PPTX with one noted and one unnoted slide and verify the rendered response reports each slide and `presenter_notes.complete=false`; verify complete notes report true.
- Review `docs/AI_DECK_WORKFLOW.md`, README, and AGENTS.md for consistent required steps and tool refresh guidance. Confirm tool names, argument lists, and templates are unchanged.
- Run focused `tests.test_mcp_server`, `python -m py_compile mcp/server.py`, and `git diff --check`.
- **Execution record (2026-12-14):** `tests.test_mcp_server` ran 51 tests: 49 passed and 2 existing environment-dependent skips, with no failures. `python -m py_compile mcp/server.py` and `git diff --check` PASS. Test / Review / Architecture gates PASS. The MCP client tool-list refresh remains a post-deployment operational step.

## Distribution Setup

- CLI: `slidegen template --help`, `slidegen template new --help`; create a template with a safe test id; assert copied files, valid four-slide PPTX, and MCP discovery; repeat the same id and assert a nonzero exit without modifying files; reject traversal / invalid ids.
- VS Code task: parse `.vscode/tasks.json` and assert `Slidegen Template New` uses the built-in `shell` type, not an extension-contributed type. Open the repository as a local Windows workspace, run it with a new test ID, and confirm it creates `mcp/templates/<id>/template.pptx` and `style.css`, then opens the PPTX in Microsoft PowerPoint. A duplicate ID or failed CLI must not open a file or modify the existing template. Direct `slidegen template new <id>` remains create-only. The host-specific task is not supported when the workspace is open in a Dev Container. Do not remove or change existing templates.
- MCP discovery: test that valid template directories containing `template.pptx` and `style.css` are listed and that missing/invalid directories are ignored; preserve built-in display names and company_blue special behavior.
- Launcher: run `powershell -NoProfile -File tests/test_launcher.ps1` to parse the launcher and verify matching/non-matching MCP initialize responses. Also use the actual loopback endpoint to verify Docker Desktop is only started when absent, Engine readiness is awaited, an existing md-slide-tool server is reused, unrelated listeners are rejected, and errors/timeouts are visible. Do not add GUI automation dependencies.
- Docs: verify command names, local MCP URL/transport, dependencies, manual launch steps, AI-client tool refresh, and troubleshooting match implementation; ensure no credential values are included.
- Run focused tests, CLI checks, `npm test`, Python compile, and `git diff --check`. On Windows, click/run the actual launcher, observe all required services and state, create and inspect a test-only template through the command/MCP catalog, then remove that test folder. Capture safe evidence without credentials.
- A public or authenticated tunnel is not covered: repository setup has no tunnel provider or credentials. Confirm the service remains bound to loopback.

## PR #56 regression: overlapping coordinate and card image slots

- Build a PPTX fixture with a coordinate slot whose bounds overlap a 2.25pt flowh card, and a card image slot using the normal 1.5pt outline.
- Verify coordinate-only fill uses the exact coordinate-slot bounds, deletes that placeholder, and preserves the overlapping card shape/text.
- Verify card-image-only fill keeps its existing placement and removal behavior.
- Verify filling both slots in one `deck_fill_images` call places each image in the matching bounds, deletes only the two intended placeholders, and causes `deck_slots` to return an empty list.
- Run the focused MCP server tests, the full available `npm test` suite, Python compile, and `git diff --check`; report any environment-dependent skips and reasons.

## Issue #124 correction round (2026-12-09)

- Add a focused `add_images_to_slide` regression using saved layout values from the reported degenerate case (9525 × 9525 EMU and `x=12265152`) and verify the picture is regenerated at x=2.0 cm / y=3.8 cm with the existing 29.6 cm × 13.0 cm maximum area and preserved aspect ratio. Also cover the specified thresholds for either dimension below 36000 EMU and off-slide left/top values where the fixture setup permits.
- Verify valid saved geometry still restores exactly and body text still limits default width to 14.8 cm.
- Verify M7 generation has no M6 generator import or call; do not preserve M6 output to satisfy integration tests. Run focused M7 tests and full `npm test`; record the exact names/reasons for any integration regressions caused by removing M6 delegation.
- Cover title coloring: verify a newly inserted title run and an already populated title run with no explicit color both become theme `dk1`; verify existing explicit colors, including white and RGB, remain unchanged and existing title text is retained. Update the postprocess integration expectation: processing succeeds without creating M6 pattern shapes because M7 owns the replacement generation boundary; direct M6 unit tests remain unchanged.
- Run Python compile and `git diff --check`; inspect the final diff independently. Push the correction to the existing `codex/m7-generate-slice1` PR #48 branch and verify Issue #124 comment/status updates.

## M6b pattern generation

- Add `tests/test_m6_generate.py` using small handwritten style/QMD fixtures and python-pptx to verify grid 4/6 geometry and `cols` override, cols3v shape/image/text/font output, flowv arrows, compare divider/headings, automatic band and `band=false`, proportional vertical stacking, and required shape names.
- Cover unknown pattern and missing image warnings; invalid element counts; overflow continuation; absent frame/part selectors (including preprocessor retention); unusable frame dimensions; role dimensions omitted; the specified per-property defaults; 0.8cm gaps when part gap declarations are absent (never read gaps from `frame`); role offset preservation and clipping warnings; and ordinary-content preservation when style is unavailable.
- Exercise the postprocess integration on a generated synthetic PPTX, confirm ordinary slides remain unchanged when no supported pattern exists, and check `slidegen new` copies template siblings without affecting a pre-existing project.
- Run focused M6b tests, the existing M6a style/extractor tests, `npm test`, Python compile, CLI smoke checks as relevant, and `git diff --check`. Report real-render skips and their reasons precisely; do not alter or rely on untracked manual-check/project fixtures.
- M6 correction round 1 regressions: compare/band generation and preprocessor retention with role selectors only; ordinary-content fallback with no selectors; three cols3h bars sharing x with increasing y and image left of title; triangle card center ordering, shrink-to-fit, and 3 correctly rotated cycle arrows; long-title wrapping shifts body without overlap and clips/warns at the frame; ordinary slide with `band-text` draws the band/text, `band=false` suppresses it, part slides without `band-text` create no automatic band, and explicit band remains drawable.
- M6 correction round 2 regressions: clamp role rectangles on all four sides of their frame/compare column/band or part allocation, including after wrap shifts; verify negative cols3v body offsets and triangle inner offsets; confirm long compare body text cannot move an image below the part allocation; inspect generated text `bodyPr` for `anchor="t"` and absence of `spAutoFit`.

### M6 correction round 2 execution record (2026-12-09)

- `python -m unittest tests.test_m6_generate`: PASS, 30/30. This includes four-edge helper cases, negative-offset cols3v and triangle roles, textbox XML, and compare image clipping after body wrap.
- `npm test` through a temporary PATH shim for the WindowsApps `python3` stub: exit 0; Python 180 total / 116 passed / 64 skipped; VS Code extension compile and 23/23 tests PASS. All 64 skipped tests require Quarto, Bash, and Pandoc for real-render integration (`real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`); this is not a full render-integration pass.
- Dev Container run: not run because Docker engine access was denied by the sandbox (`docker info` could not access the Docker pipe). Python compile and `git diff --check`: PASS. Independent Test / Review / Architecture gates: PASS.

## M6a style extraction and loading

- Style tests cover parse/write round-trip, deterministic selector and property order, cm / pt / radius / font-size rounding, unknown selector/property tolerance, and malformed syntax errors.
- Synthetic `python-pptx` decks cover name-first role assignment, all-placeholder exclusion on part slides and preserved cover/toc title-placeholder extraction, full text/image/arrow/frame role aggregation, consistent representative-element selection under 0.01–0.02cm frame jitter and uneven role geometry, theme-color extraction including lumMod/lumOff and unsupported modifier warnings, extracted geometry/border/radius/font/alignment, adjacency-only card/bar gaps and dimension/gap warnings, in-bounds part-only frame margins and excluded-shape reporting, fill-only band recognition, bar-contained cols3h images, unassigned reporting, and unmapped-slide reporting.
- Style tests cover `theme:<scheme>` and `theme:<scheme>@<brightness>` parse/write round trips for fill, border-color, and font-color; generator tests assert python-pptx theme color and brightness values on emitted shapes.
- 修正2 regressions: `Title` / `title` text is assigned title; unmarked text centered in a card/bar is grouped by frame with topmost title and remaining body; compare text below named headings and inside divider-bounded column ranges is body; a wide overflowing body textbox does not affect frame margins, which use only assigned `card` / `bar` / `band` / `divider` / `underline` instances (expected representative margins: left 0.62cm, right 0.88cm, top 1.85cm to two decimals).
- 修正3 regressions: a blank, textless rectangle fully inside a cols3h bar is inferred as image and its name is reported; a bar with a confirmed picture image does not also infer its blank rectangle. Multiple rectangle candidates select leftmost then topmost, with remaining candidates reported unassigned. Positional image inference applies only to cols3v / cols3h / compare; blank rectangles on toc remain unassigned even if named `toc.image`, while picture / image-fill classification remains available.
- CLI check confirms `slidegen template extract` passes deck/map/output arguments to `scripts/m6_extract.py` and returns the child exit status.
- Run both M6a test modules and the full `npm test`; also run Python compile, CLI help, and `git diff --check`. No PowerPoint desktop or VS Code UI gate is required.
- **Execution:** M6a focused suite 9/9 PASS. `npm test` via temporary Windows `python3` PATH shim: Python 129 total, 65 passed, 64 skipped; extension 23/23. Skips require Quarto/Bash/Pandoc and were not run in the Dev Container. CLI help and CLI forwarding / exit propagation tests PASS.
- **Real-deck correction regressions (2026-12-09):** Synthetic fixtures assert grid gaps 0.79/0.71cm, frame margins 0.62/0.88cm, y/x pair threshold chains and inconsistent-gap warning/minimum, three-card title/body aggregation without title/body placeholders, preserved cover title-placeholder extraction, part-only in-bounds frame calculation, fill-only band, and three cols3h bar-contained images. Focused M6a suite: 18/18 PASS. `npm test`: Python 138 total / 74 passed / 64 skipped; extension 23/23 PASS. All skips require Quarto, Bash, and Pandoc and remain unrun outside Dev Container.

## Purpose

Current milestone: M5b conflict diff and resolution.

Verify M4 v3 save-driven QMD/PPTX synchronization and preservation, while retaining the M1-M3 test evidence and preventing regressions or accidental overwrite/data loss.

## Verification layers

### 1. Deterministic automated checks

Use constructed PPTX/QMD/assets fixtures for managed metadata, title-slide role, QMD baseline hashes, content import, crop, unsupported-content guards, and transaction recovery.

### 2. Independent agent review

- Test Agent maps every AC-M3 criterion to concrete evidence.
- Review Agent checks destructive failure modes, ambiguous classification, stale-QMD overwrite risk, transaction recovery, and regressions.
- Architecture Agent checks source-of-truth boundaries, package-level managed metadata, title-slide role, assets v2 responsibilities, and that M4/M5 are not pulled forward.

### 3. HUMAN_REQUIRED

Prefer fully automated Open XML/python-pptx/package fixtures.

Use desktop PowerPoint only for a preservation behavior that cannot be proved otherwise, such as custom document properties, title-role marker, or crop/replacement semantics after real PowerPoint save.

Do not request human checks until all agent-executable gates pass.

## Pre-implementation feasibility gates

Before production implementation proceeds beyond T-301:

1. Generate representative PPTX files with every currently supported repository PPTX template.
2. Enumerate slide-local shapes, placeholders, master/layout inheritance, and placeholder types.
3. Confirm explicit structural classification rules cover current templates without position/name/color guessing.
4. Confirm package-level managed custom properties and reserved title-role marker survive the selected save/reopen path.
5. Confirm raw crop representation can be extracted and re-applied without visible drift.
6. If any of these cannot be resolved deterministically, stop implementation and report UNVERIFIED rather than inventing heuristics.

## T-301 fixture evidence (2026-10-22)

**Gate: PASS** for all current repository PPTX template sources and python-pptx/Open XML save/reopen scope. The retained fixtures include real Dev Container `slidegen render` outputs for `templates/pptx/template/template.pptx` and `projects/selfintroduction/template.pptx`, with immutable source copies and render provenance under `tests/fixtures/m3/`. Run `python tests/test_m3_feasibility_fixture.py` to verify both outputs and regenerate `tests/fixtures/m3/structure-report.json`.

| Required probe | Result / evidence |
| --- | --- |
| Template slide/master/layout/placeholder/shape inventory | PASS — report enumerates both source templates, their masters/layouts/placeholders/shapes, source hashes, and both rendered decks' slide-local shapes/XML. |
| Title, paragraph, bullet, numbered-list OOXML | PASS — title type 3; normal title type 1; body type 7; ordinary paragraph has `a:buNone`; bullets inherit the body placeholder style; numbered items have `a:buAutoNum`. |
| Renderer image-caption textbox | PASS — slide-local `p:sp` text box, not a placeholder; current M2 name is generic, and the verifier stamps/roundtrips the reserved caption name in a probe copy. |
| Picture bytes and format | PASS — fixture records PNG content type, extension, length and SHA-256, and verifies bytes survive save/reopen. |
| Raw crop read/reapply | PASS — verifier sets and reads OOXML integer `a:srcRect` values including a valid negative value across two save/reopen cycles. |
| Inherited vs slide-local content | PASS — both templates' master/layout prototypes are enumerated separately from `slide.shapes`; observed inherited decorations are not slide-local import candidates. |
| Presentation custom properties | PASS — standard `docProps/custom.xml` managed property survives python-pptx open/save/reopen/save. |
| Reserved title-slide marker | PASS — `slide.name` role marker survives save/reopen alongside normal stable slide IDs. |
| Stable slide/element metadata coexistence | PASS — slide IDs, picture element ID, caption marker, title role, custom property, and crop coexist in one reopened package. |
| Save/reopen supported scope | PASS — custom property, title/caption markers, stable IDs, picture bytes/format and crop verified with python-pptx 0.6.23 on the host and 1.0.2 in the Dev Container; the retained report was generated with 1.0.2. This does not claim a new desktop PowerPoint roundtrip. |

The current caption remains unnamed in production M2 output. M3 rendering must add its reserved marker before import is implemented. Classification rule for T-307: recognize supported placeholder roles structurally, picture shapes by shape type, and only caption text boxes with the reserved marker; reject every other slide-local shape. Do not use position, color, or appearance to classify content.

## M5b dirty-QMD buffer-diff acceptance checks

1. `sync-state.json` reports a stable `blockedReason: qmd_dirty` and PPTX fingerprint while the QMD is dirty.
2. The extension prompts only once per blocked fingerprint; Later suppresses repeats until the QMD is saved or the fingerprint changes.
3. A buffer capture is bound to the authorized PPTX fingerprint; stale captures are discarded and cannot produce a diff.
4. Buffer-diff generation uses captured unsaved text as its QMD side and the trial-import result as its PPTX side.
5. Buffer Apply uses WorkspaceEdit, leaves the editor dirty, and writes a receipt without writing the QMD file.
6. Receipt consumption waits until QMD is clean/saved and requires matching diff ID, PPTX fingerprint, and exact saved slide text.
7. Post-Apply edits and changed PPTX fingerprints invalidate the matching choice permanently, including changed-then-restored PPTX bytes; image/mixed rows remain unresolved conflicts.
8. PPTX choice advances the checkpoint only after complete content and asset equality; dirty state never writes QMD or advances a checkpoint.
9. `buffer-diff.json` stores the conflict-shaped per-slide payload and minimal identity metadata, not duplicated full-document section maps; Apply locates sections in the hash-verified live buffer.

Required evidence: watcher integration tests for blocked-state stability, buffer-diff generation, saved QMD/PPTX choice consumption, full content/assets checkpoint gating, and changed-then-restored fingerprint invalidation; unit tests for exact capture/diff schemas, prompt dedupe, WorkspaceEdit section composition, post-edit invalidation, and image/mixed-row preservation. Run the full suite with Pandoc present and absent; do not count skipped sync-render integration tests as passing.

## M3 required checks

1. M3-managed marker/version/document-id accepted only when assets schema v2 carries the same documentId.
2. Same-body but different-documentId PPTX/QMD pair rejected.
3. Unmarked legacy/arbitrary PPTX rejected with re-render guidance.
4. Presentation remains managed if all old normal slide IDs are deleted.
5. QMD body baseline hash match accepted.
6. QMD body changed since render rejected before staging.
7. Canonical body hash fixtures cover BOM, LF/CRLF/CR, front matter/no front matter, trailing newline and whitespace-only changes.
8. Front matter byte-preserved.
9. Title-slide role marker survives move.
10. Title slide deletion leaves front matter untouched.
11. Duplicate title marker fails.
12. Missing/ambiguous title marker with ID-less title-layout slide fails.
13. New supported normal slide before/after title slide gets new ID.
14. Malformed/duplicate slide IDs fail.
15. Title/paragraph/bullet/numbered list normalized.
16. Slide reorder reflected.
17. Slide deletion reflected.
18. Existing image move/resize updates exact EMU geometry.
19. Malformed/duplicate element IDs fail.
20. Existing generated caption textbox is recognized by reserved marker and roundtrips to image caption.
21. Orphan/duplicate caption marker fails; arbitrary textbox still fails.
22. Crop schema v1 read compatibility.
23. v1 -> v2 migration.
24. Zero/positive/PowerPoint-valid negative crop preserved.
25. Invalid crop rejected.
26. PPTX -> assets v2 -> PPTX crop roundtrip.
27. Same identified picture replacement keeps element ID.
28. Newly inserted picture gets new element ID.
29. New/changed image extraction under `img/imported/`.
30. Shared source image is not destructively overwritten.
31. Image deletion reflected only after full validation.
32. Master/layout inherited content is not imported.
33. Supported placeholders are imported structurally.
34. Unknown slide-local shape/text/chart/SmartArt/etc. causes pre-commit FAIL.
35. Two concurrent first M3 renders from schema v1 serialize on the same bootstrap lock and produce exactly one shared documentId.
36. Bootstrap re-read detects migration completed by another process and reuses the existing documentId.
37. Migrating process keeps bootstrap lock held until it acquires the newly created document lock; a second process attempting entry during this exact handoff cannot enter.
38. Process that discovers an already-completed migration while holding bootstrap acquires the existing document lock before releasing bootstrap.
39. Bootstrap -> document lock handoff follows the documented ordering without deadlock.
40. Per-document concurrent second render/import fails with DOCUMENT_BUSY.
41. Create/replace/delete handled failure after every file operation rolls back.
42. Simulated abrupt termination leaves recoverable transaction journal.
43. Recovery in prepared/committing/rolling_back/committed/rolled_back phases follows documented policy, including committed-cleanup completion without rollback.
44. Recovery stops rather than overwrites if a target hash matches neither old nor new.
45. Existing M1/M2/render/docx regressions pass.
46. Scope scan confirms no watcher/sync/full conflict merge or unrelated feature implementation.

## AC-to-check mapping

| AC | Planned evidence |
| --- | --- |
| AC-M3-01 | managed marker/version/document-id + assets documentId pairing + same-body wrong-pair + unmarked rejection fixtures |
| AC-M3-02 | front matter byte-preservation fixture |
| AC-M3-03 | stable slide ID title/reorder/delete + malformed/duplicate fixtures |
| AC-M3-04 | new slide ID + title-layout ambiguity fixtures |
| AC-M3-05 | paragraph/bullet/numbered-list normalization fixtures |
| AC-M3-06 | image geometry + element-ID validation fixtures |
| AC-M3-07 | schema v1/v2 crop migration + crop roundtrip |
| AC-M3-08 | replacement-vs-new-picture identity fixtures |
| AC-M3-09 | imported image extraction + shared-source safety |
| AC-M3-10 | image deletion after complete validation |
| AC-M3-11 | template structural fixtures + caption companion fixtures + unsupported slide-local FAIL |
| AC-M3-12 | bootstrap-lock first-migration concurrency + gapless migrating/discovered-state lock handoff + document exclusion + create/replace/delete failure injection + phase-specific crash recovery |
| AC-M3-13 | source scan + Architecture Agent |
| AC-M3-14 | existing regression suite + representative render/docx |
| AC-M3-15 | repository scope scan + Review/Architecture |
| AC-M3-16 | managed custom properties/title/caption metadata save-reopen + assets documentId + concurrent first-migration single-ID evidence |
| AC-M3-17 | canonical hash byte fixtures + QMD changed-since-render mismatch fixture |
| AC-M3-18 | title-role move/delete/duplicate/ambiguity fixtures |

## Regression baseline

For implementation PRs run relevant:

- `npm test`
- `bash scripts/smoke-test.sh`
- M2 Python tests
- new M3 unit/integration tests
- representative QMD -> PPTX render
- `bash tests/m3-pptx-qmd-roundtrip.sh` for a real repository-template render, PowerPoint text/caption edit, CLI import, and re-render; asserts punctuation escapes, stable slide identity, and caption-marker retention
- docx regression
- `git diff --check`
- latest PR head CI

Any unavailable verification must be reported as UNVERIFIED or HUMAN_REQUIRED, never PASS.

## M3 execution record (2026-10-23)

- Test Gate: PASS. Dev Container `python3 -m unittest discover -s tests`: 60/60; `npm test`: 60/60.
- Representative roundtrip: PASS. `bash tests/m3-pptx-qmd-roundtrip.sh` rendered from the repository template, edited PPTX title/body/caption text, imported through `slidegen import`, and re-rendered; escaped punctuation, stable slide ID, and caption marker/text were preserved.
- Existing regression: PASS. `bash tests/m2-render-regression.sh` confirmed M2 image layout/stable metadata and DOCX rendering.
- T-301: PASS. `tests/test_m3_feasibility_fixture.py` verifies both retained repository-template render fixtures and package-level Open XML/python-pptx save/reopen probes. No new Microsoft PowerPoint desktop save cycle is claimed.
- Review Gate: PASS. Architecture Gate: PASS. Independent agents inspected the final change set; the Architecture review records a non-blocking visual risk that a caption regenerated below an image moved to the slide edge may clip or overlap nearby content.
- `git diff --check`: PASS. An earlier smoke-test run passed; a later repeat was interrupted during extension `npm ci` and is not counted as a final rerun.

## M4 Test Plan — v3

M4 v3 のテストは保存を起点に、チェックポイントと現在状態から同期方向を判定する。本文を複製する中間 JSON は前提にしない。未確定事項に依存するテストは、該当設計の確定後に具体化する。

### 自動テスト観点

- QMD のみ変更：PowerPoint が閉じており、PPTX 側に未取込変更がない場合に render する。
- PPTX のみ変更：PPTX が閉じており、QMD 側に保護対象の変更がない場合に import → 再ビルドする。
- 両側変更：競合として停止し、自動上書きや勝者選択をしない。
- 変更なし：同期を行わない。
- PowerPoint open：自動 close / 上書きをせず停止し、保存して閉じるよう案内する。
- チェックポイント比較（T-415）：QMD本文/front matter、assets、PPTXの片側・両側変更を分類し、status表示がファイルを書き換えず初回チェックポイントを作らない。
- watcher / debounce：重複保存イベントを coalesce する。
- 自己生成書き込み：同期出力が再同期を起動せず、ループしない。
- crash / recovery：M3 transaction journal、import / render 出力、チェックポイントの確定状態が整合し、異常終了後に誤った同期方向を選ばない。
- 状態表示と pause / resume：停止理由を示し、再開時に両側を再評価する。
- regression：M1〜M3、`slidegen render`、DOCX を含む既存機能を維持する。

### T-417 自動同期（`slidegen watch --sync`）

- 有効な一時 managed project で watcher 起動後に QMD を変更し、`sync_started` → `sync_succeeded` → `in_sync`、PPTX 更新、および `slidegen status` の `in_sync` を実 render で確認する。
- 同じフォルダに `~$<PPTXファイル名>` を置いて QMD を変更し、render が始まらず `sync_blocked` / `pptx_open` が同一ブロック中1回だけ出ることを確認する。ロックファイルを消すと、まだ `qmd_changed` の場合に render が実行されることを確認する。
- render に失敗する QMD で `sync_failed` と理由が出て、同じ fingerprint で再試行しないことを確認する。次の別 QMD fingerprint は新しい同期 episode として扱う。
- `pptx_changed` / `conflict` は `--sync` でも render しない。`--sync` なしの従来 watcher の出力・debounce 挙動を維持する。
- Dev Container に Quarto と Bash がある場合は、`tests/test_sync_watch.py` 内の実レンダー統合テストを実行する。依存がない環境では当該テストは skip されるため、Dev Container 実行結果を別に記録する。

### T-418 PPTX → QMD 自動同期（`slidegen watch --sync`）

- 有効な managed project で PPTX の本文と画像配置を編集し、安定した `pptx_changed` 後に既存 import → render が動作することを確認する。QMD の本文、`assets.json` の画像 geometry が更新され、最終 `slidegen status` が `in_sync` となる。
- PPTX → QMD の open-lock 動作は T-427 により superseded。QMD → PPTX の open-lock block は T-417 と既存 `qmd_changed` watch regression で引き続き確認する。
- import を未対応 shape で失敗させ、`sync_failed` に `phase: import` と理由が含まれ、同じ fingerprint で再試行しないことを確認する。render failure も `phase: render` を示し、同一 episode で再試行しないことを確認する。
- `conflict` は同期しない。`--sync` なしの watcher、T-417 の QMD → PPTX 同期を維持する。
- VS Code の open-dirty QMD 検出および PowerPoint dirty 検出は本タスクでは導入・保証しない。後者はロックファイルがある間だけ停止する。
- Dev Container の Quarto / Bash で上記を `tests/test_sync_watch.py` の実レンダー統合テストとして実行する。環境不足で skip された場合は実動作確認を UNVERIFIED とする。

### T-420 同期の pause / resume

- QMD と PPTX のどちらを渡しても `slidegen pause` がプロジェクトの `.md-slide-tool/sync-paused` を作り、`status` が `Sync: paused` を表示することを確認する。pause の重複実行も成功する。
- `slidegen resume` がマーカーを削除し、`status` が `Sync: active` に戻ることを確認する。resume の重複実行も成功する。
- watch 起動前に停止済みの場合と watch 中に pause した場合の両方で、安定した `qmd_changed` / `pptx_changed` に `sync_paused` が一度出て、同じ停止中に重複しないこと、PPTX/QMD/checkpoint の同期書き込みが発生しないことを確認する。
- 停止中に conflict が発生した場合は従来通り `sync_conflict` を一度出し、自動同期しないことを確認する。
- resume 後は保留中の変更が再評価され、既存経路で render または import → render され、status が `in_sync` となることを Dev Container の実レンダー統合テストおよび実際の `watch --sync` 操作で確認する。
- `npm test` と既存 M1〜M3 / DOCX regression を実行する。Quarto / Bash 不在で real-render test が skip された場合は Dev Container での実動結果を別に記録し、skip を実動確認の PASS と扱わない。

### T-427 開いた PPTX からの snapshot import

- Dev Container 統合テストで、隣接 lock があるまま PPTX を変更し、T-424 prompt を受けて承認した後、snapshot から QMD/assets が更新されること、render が起きないこと、元 PPTX bytes と lock が保たれること、checkpoint の PPTX fingerprint が snapshot に一致して `in_sync` となることを確認する。
- byte-only resave fixture を使い、QMD が checkpoint と一致する場合は prompt/import なしで `sync_checkpoint_advanced` のみが出て、PPTX checkpoint だけが進むことを確認する。
- 承認を出さず QMD/checkpoint が不変であることを確認し、その後別内容の安定保存で再度 prompt が出て、最新内容が import 候補になることを確認する。
- QMD と PPTX の両側変更では `conflict` が優先され、snapshot の事前比較が checkpoint・prompt・ファイルを書き換えないことを確認する。
- 壊れた／不安定な snapshot は prompt、import、checkpoint 更新を行わず、その回の失敗を抑止せず次 poll で再試行可能であることを確認する。
- ロックなしの import → render、QMD → PPTX の open block、pause、QMD dirty gate、T-422/T-423/T-424 経路の既存回帰を含め、最後に `npm test` 全件を実行する。

### T-427 実行記録（2026-12-06）

- Dev Container `tests/test_sync_watch.py -k open_pptx`：7 tests PASS（実 render を含む）。
- 比較器回帰 `tests/test_sync_watch.py -k import_equivalence`：5 tests PASS（inline/fenced code、emphasis、raw HTML を含む）。
- Dev Container `npm test`：105 tests PASS。テスト harness PID 167769 は終了確認済み。既存の manual-check watcher/Core プロセスには触れていない。

### QMD render 後の PowerPoint 初回自動オープン

- 初回を含む QMD 起点 render が成功し、隣接する `~$<PPTXファイル名>` がない場合、`reopen-request.json` が1件だけ発行され `autoOpen: true` を含むことを watcher 統合テストで確認する。
- PPTX lock がある場合は T-422 / T-423 の open episode を維持し、この自動オープン要求を出さないことを確認する。
- import 後の `pending-render` 正規化 render と render 失敗では自動オープン要求が出ないことを確認する。
- 既存 reopen-request は従来どおり確認ダイアログを使い、120秒の期限切れ・Start-Process 経路を helper の可能な範囲のテストで確認する。PowerShell helper は UTF-8 BOM を保つ。
- Pandoc あり・なし双方で全スイートを実行し、環境依存の skip 数と理由を明記する。skip を全件 PASS と数えない。

### 自動オープン実行記録（2026-12-07）

- Pandoc あり Dev Container の `npm test`：PASS — Python 138 tests、VS Code extension 11/11。skip なし。起動時 `qmd_changed`、通常の成功 render、T-422 open-lock、失敗、pending-render を含む。
- Dev Container `bash tests/m2-render-regression.sh`：PASS — PPTX / assets と DOCX レンダー回帰。
- Dev Container `bash scripts/smoke-test.sh`：PASS — 18/18。npm audit は既存依存で6件（moderate 3、high 2、critical 1）を報告したが、この作業では依存を変更していない。
- Pandoc なしの Windows host suite：Python 87 tests 実行、51 skipped（Quarto / Pandoc / Bash 不在で実レンダー統合テストを実行できないため）、残り成功。VS Code extension 11/11 PASS。
- Windows PowerShell 5.1 の helper probe：mock `Start-Process` で autoOpen 分岐が対象 PPTX path を一度開く要求を出し、request を消費することを確認。Parser と UTF-8 BOM も PASS。実デスクトップ PowerPoint の起動操作は行っていない。
- `git diff --check`、独立 Review / Architecture：PASS。

### 実機実験

以下は自動テストだけでは保証しない実機確認項目である。

- PowerPoint open / dirty 検出の実現手段と保証範囲。（T-412 で実施済み。open はロックファイル＋排他オープン、dirty は同一セッションの COM 照会でのみ検出可能。結果は `docs/M4_T412_OPEN_DIRTY_DETECTION.md`）
- PowerPoint の未保存編集を保持した状態で同期要求を発生させ、上書き・消失が起きないこと。（T-413 で実施済み。render は commit 時に Permission denied で失敗し、正式 PPTX と未保存編集の両方が保全された。結果は `docs/M4_T413_UNSAVED_EDIT_PRESERVATION.md`）
- チェックポイント後の比較ロジックは T-415 で自動テスト済み。M3 managed fixture を使うrender/status/importの実行確認はT-415の結合検証で行う。前提となる実機手動往復は T-414 済み（`docs/M4_T414_ROUNDTRIP.md`）。

チェックポイント比較の分類と transaction rollback は自動テストで確認する。実機でのPowerPoint open/dirty統合確認は別のM4 gateで扱い、status/チェックポイントのみで実機保全を主張しない。

### 未確定事項とテストの具体化

以下に依存するテストは、設計確定後に具体化する。

1. PowerPoint の open / dirty 検出の保証範囲の境界（手段は T-412 で確定。COM に届かない環境での扱いが残る）。
2. 置換（publish）時のロールバック方法と範囲。
3. チェックポイントの保持項目・保存場所・形式（本文を複製しない）。
4. Diff 対象とする M3 対応要素の具体的な線引き。
5. VS Code 上で QMD が open-dirty の場合の PPTX → QMD 同期動作。

### HUMAN_REQUIRED

自動テストと設計レビューの後、T-412〜T-414 の実機実験を Windows + Docker Desktop + VS Code Dev Container + PowerPoint で行う。実施時は状態ごとの手順、期待結果、観測結果を記録し、未検証項目を PASS と扱わない。


### M5a: Content-equivalent conflict recheck

Run in the Dev Container with the full `npm test` harness. Add watch integration fixtures that begin from a successful checkpoint, then create these stable byte-level conflicts:

1. Edit QMD content and rewrite PPTX bytes without changing its imported content. Expect `sync_conflict_resolved` (`qmd_changed`), existing render handling, then `in_sync`.
2. Edit PPTX content and rewrite QMD bytes without changing its normalized content. Expect `sync_conflict_resolved` (`pptx_changed`), existing import approval/dirty/pause handling, then `in_sync`.
3. Apply the same content edit on both sides. Expect checkpoint advancement and `in_sync`, with no import or render.
4. Apply different edits on both sides. Expect one `sync_conflict`, no `sync_conflict_resolved`, and unchanged QMD/PPTX/assets/checkpoint bytes.
5. Remove `contentHash` (and separately `frontMatterHash`) from an otherwise valid checkpoint, then make a byte-level conflict. Expect legacy conflict handling and no checkpoint migration/write.
6. Force content fingerprint calculation to fail on either side. Expect legacy conflict handling and no writes; separately force snapshot checkpoint hashing to fail and verify `sync_failed` with `phase=checkpoint`, no checkpoint advance, and a live watcher that retries after recovery.
7. Change only QMD front matter while making a byte-only PPTX save. Expect reclassification as `qmd_changed` and render; verify the trial PPTX comparison uses the checkpointed front matter hash rather than treating absent PPTX front matter as a QMD change.

Also assert every successful render/import and snapshot checkpoint advance writes both `contentHash` and `frontMatterHash` computed from the same candidate QMD/assets/referenced-image bytes; checkpoint advancement must validate those bytes under the document lock. Run existing T-422–T-427 regressions and all of `npm test`. Any test that requires PowerPoint/Windows UI remains HUMAN_REQUIRED and must be reported separately.

#### Issue #100: SoftBreak comparison normalization

- Use deterministic Pandoc AST fixtures to prove paragraph `SoftBreak` and `Space` produce the same content hash, while `LineBreak`, header/list structure, and other block boundaries remain distinct.
- Verify conflict slide comparison suppresses a soft-break-only difference while preserving hard breaks, list structure, and fenced-code line differences; the displayed QMD text remains unchanged.
- In a real-render watcher fixture, render a QMD paragraph with a soft break, model an unchanged PowerPoint save that imports it with a space, and assert `in_sync` without an import prompt or conflict. Add a genuine one-sided text edit and assert it follows normal detection/sync behavior.
- Run the complete `npm test` harness with Pandoc available and unavailable. Report pass/skip counts and skip reasons for each run; a Pandoc-absent run with real-render skips is not a full-suite pass.

#### Issue #100 execution record (2026-12-07)

- Dev Container `npm test` (Pandoc/Quarto/Bash available): PASS — 143 Python tests and 12 VS Code extension tests, 0 skipped; 349.682 seconds.
- Pandoc-absent host equivalent: PASS for available checks — Python 89 total, 54 real-render integration tests skipped because Quarto/Bash/Pandoc are absent, 35 executed successfully; VS Code extension 12/12 PASS. This run is not a full-suite pass.
- Focused real-render soft-break roundtrip plus one-sided edit: PASS. The imported PPTX candidate has the same normalized content hash as the soft-break QMD, no prompt/conflict/import occurs on no-edit save, and a real QMD edit follows the regular render path.
- `py_compile`, `git diff --check`, independent Review and Architecture gates: PASS. GitHub CI and Windows desktop PowerPoint UI were not run; push remains reserved for the manager.

### M5a execution record (2026-12-06)

- Dev Container `npm test`: PASS, 113 tests, 155.619 seconds. Harness PID 269786 exited; test-owned watcher processes were stopped by fixture teardown.
- Focused M5a and watcher regressions: PASS. `python -m py_compile` and `git diff --check`: PASS.
- Independent Test Agent could not run the Dev Container harness in its available environment (host Python shim, Docker/WSL access denied); its coverage audit is recorded in the task handoff. Independent Review and Architecture gates passed.
- Windows + desktop PowerPoint verification remains for the next grouped real-world test; it is not claimed as passed here.

### M5b: 本物の競合の差分表示と解決

- 既知の成功checkpointからQMDとPPTXに異なる内容変更を作り、1度だけの`sync_conflict`/`conflict.json`と、slide-idで対応した本文行・画像差分・片側だけのスライドを確認する。
- 試行 import が失敗する安全側 fallback でも `conflict.json` が `slides: []` で作られ、解決選択を受け付けず、同期ファイル/checkpointが無変更であることを確認する。
- QMDとPPTXの選択を混ぜ、解決QMDのスライド構成・テキスト、assetsと画像が各選択に一致することを検証する。閉じたPPTXではrender後にPPTXへ反映され、採用されなかった内容が残らないことを確認する。
- PPTX open中は解決QMDだけを更新し、open bytesとlockを保ち、pending renderを作る。close後に一度だけrenderし`in_sync`となること、M5a再判定の競合ループがないことを確認する。
- resolutionなし、conflictId不一致、不正JSON、適用前のtrial-import/validation失敗は全同期ファイルとcheckpointを変えず競合を維持する。パネルを閉じるだけではresolutionを作らない。
- 一時的なQMD dirty gateが解消した後に、同じ解決ファイルを watcher が再試行して適用できることを確認する。
- VS Code conflict読込/選択の直列化関数を可能な範囲で単体検証し、TypeScript checkとVSIX化を行う。通知はconflictIdごとに一度だけであることを確認する。実機UI操作はHUMAN_REQUIREDに分ける。
- T-422〜T-427、M5aを含むDev Container `npm test`全件を最後に実行し、T-422/T-423/T-424とDOCX回帰を維持する。

### M5b execution record (2026-12-06)

- Dev Container `npm test`: PASS - Python 123 tests; VS Code TypeScript compilation and JSON I/O 2 tests PASS.
- Focused retry/read-error tests: PASS - transient directory read error and invalid UTF-8 keep the watcher alive, preserve the conflict, and allow a later valid resolution.
- `python -m py_compile scripts/m3_entry.py tests/test_sync_watch.py`, `git diff --check`, extension `npm test`, and VSIX packaging: PASS. VSIX `md-slide-sync-0.2.0.vsix` rebuilt.
- Independent Test / Review / Architecture gates: PASS for automated scope. Windows VS Code and desktop PowerPoint interaction remains HUMAN_REQUIRED in H-M5B-01.

## Issue #106: VS Code editor refresh after import

Unit coverage must verify the refresh poll decision for: unchanged disk/buffer (continue waiting), changed disk with a clean buffer (revert), dirty buffer (stop), closed document (stop), and the 60-attempt limit (stop). Run extension tests and the full `npm test` suite with Pandoc available and unavailable; record skipped test counts and causes for both runs, and do not call a run fully passing if required integration coverage was skipped.

### Issue #106 execution record (2026-12-07)

- Extension `npm test`: PASS — TypeScript compile and 12 tests, 0 skipped.
- Dev Container `npm test` with Pandoc present: PASS on rerun — 138 Python tests and 12 extension tests, 0 skipped. The first full run had one transient failure in `test_snapshot_checkpoint_hash_failure_writes_legacy_checkpoint`; the isolated rerun passed, followed by the green full rerun.
- Dev Container `npm test` with Pandoc absent: command exited 0; Python reported 138 tests with 51 skipped and extension reported 12 passed. The skips are real-render integration tests marked `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`; because Pandoc was deliberately absent, this is not recorded as a full-suite pass.
- GitHub CI: not run because the required branch push is explicitly reserved for the manager.
- Independent Review and Architecture: PASS. Windows VS Code / PowerPoint manual verification remains outside this automated run.


## Issue #107: Reopen approval carried through a conflict

- In a real-render watcher integration fixture, start from a checkpoint, make a QMD edit while the deck lock exists, and wait for the `qmd_changed` blocked prompt. Write a fresh matching T-423 approval, then model helper save-and-close by changing PPTX bytes and removing the lock before the watcher resumes.
- Confirm the state becomes a conflict, apply a valid conflict resolution, wait for pending render success, and assert exactly one `sync_reopen_requested`, a matching `reopen-request.json`, and that the matching approval remains available for the host helper. No second prompt request is expected.
- Resolve a separate conflict with the deck already closed and no reopen approval; assert successful render without `reopen-request.json` or `sync_reopen_requested`.
- On Windows, seed the helper with a matching fixture request and fresh approval, mock `Start-Process`, and assert it opens the paired PPTX without displaying a dialog and consumes both request and approval files.
- Keep the existing open-at-resolution #104 approval test, T-422 confirmation, and #105 auto-open exclusion tests passing.
- Run `npm test` with Pandoc available and unavailable. Record Python/extension pass and skip counts with reasons; Pandoc-absent real-render skips do not qualify as a full pass.


### Issue #107 execution record (2026-12-07)

- New watcher integration cases: PASS: 2/2 in the Pandoc-enabled Dev Container. They cover approved QMD-block -> helper save/close -> conflict -> resolution -> render -> reopen request and closed-deck conflict without approval.
- `powershell -NoProfile -ExecutionPolicy Bypass -File tests/test_reopen_helper.ps1`: PASS: mocked `Start-Process`, approved no-dialog path, and request/approval consumption.
- Pandoc-present Dev Container `npm test`: PASS: Python 140/140; VS Code extension 12/12; 0 skipped. The final run took 339.162 seconds.
- Pandoc-absent `npm test`: available checks PASS: Python 140 total, 53 real-render integration tests skipped because Pandoc was absent, 87 executed successfully; extension 12/12. This is not a full-suite pass.
- Initial Pandoc-enabled attempts exposed transient existing checkpoint setup errors and one event timeout; focused reruns passed and the final full rerun passed.
- `py_compile`, `git diff --check`, independent Review / Test / Architecture: PASS. PR #45 CI Smoke test passed on head 0ff18ab; desktop PowerPoint UI was not exercised.

## Issue #108: Recoverable trial-import failure conflicts

- Reproduce `assets documentId mismatch` with a real PPTX in the watcher integration fixture. Assert the exception reason is present in `conflict.json` and the matching `sync_conflict` event, the watcher remains alive, and failed preflight itself does not change QMD/PPTX/assets/checkpoint.
- From that empty-diff conflict, write the separate conflictId-bound whole-QMD resolution request as the panel does. Assert the watcher emits resolution/render events, reaches `in_sync`, and removes the conflict/request markers.
- Assert stale and malformed whole-resolution requests do not mutate synchronized content. Preserve regular `conflict-resolution.json` tests and slide-level mixed-choice behavior.
- Extension tests verify empty-diff reason rendering and whole-QMD request serialization; existing panel per-slide tests remain green. Compile and package extension 0.2.4.
- Run complete `npm test` with Pandoc available and unavailable. Record Python and extension totals, skips and reasons independently; skipped required integration tests mean the run is not a full-suite pass.

### Issue #108 execution record

- Pandoc-present Dev Container `npm test`: PASS — Python 145/145, extension 14/14, 0 skipped; 313.359 seconds. This includes the documentId-mismatch -> recorded reason -> QMD whole resolution -> render -> `in_sync` integration test.
- Pandoc-absent Dev Container `npm test`: PASS for available checks, not a full-suite pass — Python 145 total, 55 real-render integration tests skipped because the isolated PATH lacked Pandoc and Bash; 90 executed successfully. Extension 14/14, 0 skipped.
- Focused host extension tests: PASS 14/14. Focused host `test_sync_watch.py`: 15 executed, 55 integration tests skipped for missing Quarto/Bash/Pandoc.
- Python compile, VSIX packaging at 0.2.4, `git diff --check`: PASS. Independent code review and architecture gates: PASS after requiring empty slide diffs for whole-QMD resolution and correcting stale VSIX documentation.
- Windows VS Code / PowerPoint panel interaction: HUMAN_REQUIRED under H-M5B-01, including the new no-diff reason and QMD whole-resolution path.

### Issue #109: Three-way merged conflict resolution

- Verify the exact line-based merge cases: QMD-only change, PPTX-only change, identical change, non-overlapping changes, different replacements in the same region (markers), same-location independent insertions ordered QMD then PPTX without markers, and one-sided heading change.
- Verify baseline bytes match synchronized QMD after render, import, applied resolution and direct checkpoint advancement; baseline uses `.md-slide-tool/checkpoints/<document-id>.baseline.qmd`, and checkpoint JSON remains unchanged in shape.
- Verify absent baseline and missing baseline slide fall back to QMD `mergedText`; exercise merged resolution in this fallback case.
- In watcher integration, apply an edited `mergedTexts` payload and assert QMD contains the edited body, assets follow QMD selection, and synchronization reaches `in_sync`. Reject missing `mergedTexts`, extra keys and conflict-marker lines while preserving conflict and synchronized bytes.
- In extension tests, select the merge radio and confirm the textarea starts with `mergedText`, Apply payload contains the edited `mergedTexts`, and marker lines disable Apply with an explanatory message. Compile and package extension 0.2.5; confirm the Dev Container VSIX filename.
- Run full `npm test` with Pandoc present and absent. Report Python and extension totals, skips and causes separately; required integration tests skipped in the absent run means it is not a full-suite pass. Preserve #108 whole-QMD resolution, existing QMD/PPTX per-slide selection, M1–M5 and DOCX regressions.

### Issue #109 execution record (2026-12-07)

- Pandoc-enabled Dev Container `npm test`: PASS — Python 155/155, VS Code extension 16/16, 0 skipped (334.648 seconds). This includes baseline lifecycle, merged conflict resolution, missing-baseline fallback, invalid merged payload rejection, existing mixed-choice / #108 whole-QMD paths, M1–M5 and DOCX regressions.
- Pandoc/Quarto-absent Dev Container `npm test`: available checks PASS — Python 155 total, 59 real-render integration tests skipped, 96 executed successfully; extension 16/16, 0 skipped. Skip reason: `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`. This run is not a full-suite pass.
- Focused Pandoc-enabled watcher regressions: 5/5 PASS. `python -m py_compile`, TypeScript compile, VSIX 0.2.5 packaging, and `git diff --check`: PASS.
- Independent Test / Review / Architecture: automated scope PASS. Windows VS Code Webview operation remains HUMAN_REQUIRED under H-M5B-01.

### Issue #110: Preserve QMD soft line breaks in trial-import candidates

- Unit tests for the shared preflight formatter: restore two QMD lines for an equivalent joined candidate line; retain changed candidate text; do not join across blank lines, headings, list items, fenced-code boundaries or their contents, image/link-only lines, or hard breaks; and restore multiple paragraphs independently. Also verify longest greedy match, no QMD line reuse, matching slide IDs only, and unchanged content on one-sided slides.
- Use the existing Pandoc AST normalization for content equivalence, including its safe exact-content fallback when Pandoc is unavailable. Keep hard-break differences meaningful.
- Integration tests: PPTX-selected conflict resolution preserves QMD formatting for unchanged text and PPTX content for edited text; regular PPTX import preserves paragraph breaks; exercise #109 merge PPTX proposals and buffer-diff candidates through `preflight_snapshot_import`.
- Re-run #100 soft-break-only no-conflict coverage and #109 merged resolution regressions.
- Run complete `npm test` with Pandoc available and unavailable. Report Python/extension totals and skip counts/reasons separately; a Pandoc-absent run that skips required render integrations is not a full-suite pass. Preserve existing render, DOCX, import, conflict and whole-resolution behavior.

### Issue #110 execution record (2026-12-07)

- Docker Dev Container, Pandoc / Quarto available: `npm test` PASS — Python 170/170, extension 16/16, skip 0 (357.979 seconds). This includes the 4 Issue #110 real-render integrations.
- Docker Dev Container, Pandoc / Quarto hidden from PATH: available checks PASS — Python 170 total, 107 passed, 63 skipped; extension 16/16, 0 skipped. All 63 skips are real-render integrations, reason: `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`. This is not a full-suite pass.
- Formatter focused cases: 17/17 PASS. #110 focused import/conflict/merge/buffer-diff integrations: 4/4 PASS. The extension remains version 0.2.5; no version bump was needed.
- `py_compile`, `git diff --check`, independent Review / Test / Architecture: PASS. No Windows VS Code UI change was made.

## Issue #111: Status terminal, repository-wide helper, and new-deck supervision

- Extension pure-function tests: QMD `qmd_changed` → `in_sync` build lines; PPTX `pptx_changed` → `in_sync` import lines; conflict entry/exit with conflict-file presence; new reopen request; newly attached blocked reason; generic `in_sync`; timestamp/deck name and stage-bar formatting. Verify precedence when multiple signals coexist and retain existing status-bar behavior.
- Extension checks: `npm test`, TypeScript compilation, package metadata 0.2.6, and VSIX package filename/pin.
- `watch_supervisor.py` unit tests use injected process-discovery/start/stop fakes to verify project-deck discovery, exclusion of repository-root/manual folders, duplicate suppression for a pre-existing exact process, and stopping a watcher when its project folder disappears. Test argument matching rejects another deck or a non-`--sync` watch. No real watcher process is launched by these tests.
- PowerShell helper test covers two deck folders under a repository root, consumption of each request, one launch per request, and legacy direct-deck invocation. Preserve current 120-second expiration, auto-open vs confirmation, 60-second dialog timeout, approval, and file-consumption cases.
- Run `npm test` in Dev Container with Pandoc / Quarto available and unavailable. Record Python and extension totals, skips and reasons separately; absent render dependencies mean the latter run is not a full-suite pass. Also run focused helper/supervisor/extension checks, `py_compile`, VSIX package, and `git diff --check`.
- Windows VS Code terminal lifecycle and actual PowerPoint dialog / COM open behavior are grouped HUMAN_REQUIRED checks after automated gates.

### Issue #111 execution record (2026-12-07)

- Pandoc / Quarto available: Dev Container `npm test` PASS — Python 176/176, extension 25/25, 0 skipped (354.068 seconds).
- Pandoc / Quarto / Bash absent via temporary PATH whitelist: `npm test` available checks PASS — Python 176 total, 113 pass, 63 skipped; extension 25/25, 0 skipped. All 63 skips are real-render integrations requiring Quarto, Bash, and Pandoc; this is not a full-suite pass.
- Focused checks: `tests.test_watch_supervisor` 6/6; Python compile; PowerShell helper in deck and repository-root modes; PowerShell parser; extension compile/tests; VSIX `md-slide-sync-0.2.6.vsix`; BOM bytes `ef bb bf`; `git diff --check` all PASS.
- Independent Review / Architecture: PASS. Windows VS Code terminal and PowerPoint dialog / COM: HUMAN_REQUIRED.

## Issue #128: 通常本文とブロックの重なり

- 回帰テストで、通常本文1行＋gridのカード先頭が3.8cm以上であること、通常本文3行で指定の警告が出ること、block-only / notes-only は2.4cm開始であることを確認する。
- パーサーが front matter、slide heading、div 内（特に .notes）を通常本文行数に含めず、fenced code を含む div 外の箇条書き・段落・表の非空行を数えることを確認する。
- slot の明示座標は通常本文の有無にかかわらず変更しない。全自動テストを Dev Container で実行し、paperless-test を実レンダリングしてスライド3の注記と他スライドの差分を目視確認する。

## PR #56 regression: subprocess timeout tree cleanup

- Run a test command that starts a parent which spawns a sleeping child inheriting stdout/stderr, then times out. Verify the runner returns within the cleanup budget and the child cannot write a delayed marker.
- Cover the shared captured-process runner used by Docker info/inspect/start, Dev Containers startup, container render, and repository-root discovery.
- Run focused MCP server tests, Python compile, and git diff --check.

## Freeform Generation (Issue #123; image upload #139)

- Parser/validator tests: marker opt-in and legacy fallback; slide split/title/bullets/notes; exactly one YAML `slide-elements` fence; shape/text/image/line/arrow schema; cm bounds; required unique IDs; bad YAML, missing fields, unknown tokens; image path traversal, absent file, unsupported extension and unreadable PNG warnings.
- Generator tests: template title-layout resolution, master preservation, title placeholder assignment, removal of body placeholder, Markdown bullets through a free text box, notes, element ordering, token-to-theme mapping, wrapping/overflow warnings, and PPTX save/reopen shape geometry.
- Template tests: inspect `waves_blue` and `company_blue` master/layout decorations, title placeholders, font scheme and theme palette; create new text boxes and compare inherited font/bullet formatting to the template; record any style resolution required in code.
- MCP tests: template_info contract for both templates; old-deck render stays legacy; freeform deck_render/update route uses direct generator; image upload rejects invalid deck id/name/base64, traversal, non-PNG and invalid PNG, and saves a valid PNG to `images/`.
- Render fixtures: waves_blue chronology (large year, small explanation, shape) and four-box deck, render each via the explicit freeform marker; export / inspect PNGs for master wave, title position and font. Missing-image fixture must report a warning.
- Run focused Python tests, `python -m py_compile`, `git diff --check`, and Dev Container `npm test`; record unavailable real-render / human visual checks as HUMAN_REQUIRED, never PASS. Recheck legacy render and DOCX regression.

## Template materials and design-first authoring follow-up (2026-12-16)

- Test `template_info.how_to_design_with_this_template` and preserve card/arrow samples, standard outline values, and `sample_deck_path`.
- Test saved and reopened PPTX output: explicitly declared card fill, outline color/width, arrow style, and arrow color are preserved; omitted card properties do not receive the material-specific white fill or `4.5 pt` width. The existing semantic `outline` fallback may resolve to the template theme color.
- Test MCP instructions and `templates_list`, `template_info`, `get_creation_guide`, `deck_render`, and `deck_update` descriptions for required sequence, design-first decisions, explicit QMD styling, flexible material use, typography hierarchy, and role-based alignment; ensure no `template_warning` or `design_warnings` references remain.
- Test both design guides and checklist retain design-first composition, text hierarchy, role-based alignment, and meaningful placement while describing materials as evidence rather than automatic renderer defaults.
- Run focused `tests.test_mcp_server` and freeform generation checks, all Python tests, VS Code extension tests where available, `py_compile`, and `git diff --check`. Run legacy render/DOCX regressions where the environment supports them and report unavailable visual checks as HUMAN_REQUIRED.
