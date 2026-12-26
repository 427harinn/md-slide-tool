# Issue #159: D-stage operations report

## Branch

`codex/d-stage-ops` (based on `main` at `2a9305843475782306267f7c6428cb8f1822cebe`)

## Commit

Implementation commit: `3bbf2f1` (`Implement D stage operational tools`).

## PR

Not created. PR creation and merge are assigned to the department lead.

## Changes

- Added `warning_details` to render/update/preview responses while retaining legacy warning strings. Structured events carry code, message, page, slide ID, element ID, and warning severity. Legacy warnings are projected only when their fields are explicit.
- Replaced the freeform character-count overflow estimate with a shared East Asian Width based wrap estimate used in freeform and separated rendering. Overflow remains warning-only. Added `overflow_evaluation` to preview responses to list preserved elements whose final manual geometry was not evaluated.
- Added read-only `deck_assets` with normalized image keys, reference locations, reference and asset states, and required/unknown priority. Separated image references use the saved design source once, avoiding duplicate generated-QMD references.
- Added `deck_export` for PNG/PDF, all pages or validated page selections. It returns the actual PPTX SHA-256, sorted original page numbers, output paths, timestamp, status, design check, and missing-image state. Exports stage and validate outputs before publishing.
- Extended the isolated PowerPoint helper for selected-page PNG/PDF export and added `pypdf` for PDF assembly.
- Added focused tests and documented both tools and `warning_details` in README and `docs/AI_DECK_WORKFLOW.md`.

Changed files:

- `README.md`
- `docs/AI_DECK_WORKFLOW.md`
- `mcp/export_powerpoint.py`
- `mcp/requirements.txt`
- `mcp/server.py`
- `package.json`
- `scripts/freeform_pptx.py`
- `scripts/separated_content_design.py`
- `tests/test_freeform_pptx.py`
- `tests/test_mcp_server.py`
- `tests/test_separated_content_design.py`
- `tests/test_template_selection.py`

## Verification

- `npm test`: Python 447 tests passed, 67 skipped; VS Code extension 23 tests passed, 0 skipped. A temporary `python3` shim selected the workspace virtual environment because the Windows `python3` command resolves to the Microsoft Store stub.
- Focused MCP/freeform/separated suite: 183 tests passed, 3 skipped.
- Dev Container full `npm test`: 510 Python tests passed, 1 skipped; extension 23 tests passed. This run preceded the final two review fixes, which were covered by the focused suite and the Windows full run above.
- `git diff --check`: passed.
- Live MCP server restart and `tools/list`: 14 tools. `deck_assets` and `deck_export` schemas were present.
- Live validation deck: `projects/mcp-D-stage-ops-validation--7a7ccbd6aab94c85b9ffb8c117896384`. `deck_assets` reported a registered required image on page 1, a missing required image on page 2, an unreferenced registered candidate, and an unfilled `hero` slot on page 2. Export status correctly reported `incomplete`; page 2 visibly showed the missing picture and the empty `hero` slot.
- Actual PPTX SHA-256 before and after export was unchanged: `0af9b8550ff1c46122eaff8d5131e22a15764fa5fb0f806935c81cc0563a5bbf`.
- Full-page PNG export produced pages 1–3. Selected PNG request `[3, 1]` returned sorted pages `[1, 3]`, with bytes matching those pages in the full export. Selected PDF contained pages 1 and 3 in that order; full PDF contained pages 1–3.

PNG paths:

- `projects/mcp-D-stage-ops-validation--7a7ccbd6aab94c85b9ffb8c117896384/exports/0af9b8550ff1/png/all/slide-0001.png`
- `projects/mcp-D-stage-ops-validation--7a7ccbd6aab94c85b9ffb8c117896384/exports/0af9b8550ff1/png/all/slide-0002.png`
- `projects/mcp-D-stage-ops-validation--7a7ccbd6aab94c85b9ffb8c117896384/exports/0af9b8550ff1/png/all/slide-0003.png`
- `projects/mcp-D-stage-ops-validation--7a7ccbd6aab94c85b9ffb8c117896384/exports/0af9b8550ff1/png/pages-0001-0003/slide-0001.png`
- `projects/mcp-D-stage-ops-validation--7a7ccbd6aab94c85b9ffb8c117896384/exports/0af9b8550ff1/png/pages-0001-0003/slide-0003.png`

## Verified / unmet / next

- **Verified:** implementation tests, live MCP tool registration, `deck_assets`, all-page and selected PNG/PDF exports, original-page ordering, stale/missing asset reporting, and source PPTX byte hash stability.
- **Unmet:** none identified in the requested automated or live checks. The validation deck intentionally contains one missing image and an unfilled slot; export is marked incomplete and this is recorded above.
- **Next:** department lead reviews the branch and creates/merges the PR. No PR was created by this implementation task.
