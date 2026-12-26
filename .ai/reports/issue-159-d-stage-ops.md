# Issue #159: D-stage review fixes report

## Branch / commit / PR

- Branch: `codex/d-stage-ops`
- Commit: final review-fix commit SHA is recorded in the Issue #159 completion comment after push.
- PR: not created; the department lead owns PR creation and merge.

## Changes

- Bound warning and overflow diagnostics to the QMD and PPTX SHA-256 values recorded by a successful render. Legacy warning strings remain present, while unknown or mismatched generations report stale/unavailable diagnostic state. Preview scope names preserved manual elements, legacy decks, and titles whose region/font cannot be proven.
- Invalidate diagnostic metadata after import changes the QMD or PPTX, and record the imported QMD/PPTX pair for export eligibility.
- Project image warnings to a known page/element only when the saved `missing_images` reference identifies the same event; unknown references remain null and repeated warning strings do not reuse one event.
- Share deck-local `images/` symlink/junction containment validation across upload, reference inspection, and asset enumeration. Return `unreadable`, `unsupported_format`, or `unsafe_path` for invalid assets. Legacy references expose a QMD slide ordinal and `page: null`.
- Keep the separated body cursor after the heading even when the heading overflows. Text remains present and overflow remains warning-only.
- Mark lock-timeout render attempts failed and require the current generation to succeed before clearing that state. Export rejects failed generations before staging.
- Strengthen tests for stale/manual/import/same-SHA diagnostic cases, overlap coordinates, invalid asset reasons, legacy page mapping, external symlinks, partial export failure with previous files, range/render-failed refusal, PDF selection order/count, and QMD/PPTX immutability.
- Correct separated overflow documentation and document `pypdf` plus reconnect/tools-list checks.

Changed files:

- `docs/AI_DECK_WORKFLOW.md`
- `mcp/server.py`
- `scripts/separated_content_design.py`
- `tests/test_freeform_pptx.py`
- `tests/test_mcp_server.py`
- `tests/test_separated_content_design.py`
- `.ai/reports/issue-159-d-stage-ops.md`

## Verification

- Focused tests: `python -m unittest tests.test_separated_content_design tests.test_freeform_pptx tests.test_mcp_server` — 192 passed, 5 skipped.
- Full `npm test` (Windows temporary `python3` shim to `.venv-mcp`): Python 456 passed, 69 skipped; VS Code extension 23 passed, 0 skipped.
- Skip reasons: platform-dependent symlink/junction creation and Windows-only junction cases; Dev Container `/work` integration unavailable in this Windows run; optional Commander dependency absent in the active Python runtime.
- `git diff --check`: passed.
- The repository npm suite does not run the render/DOCX regression scripts. Their existing known failure is not represented as a pass here.
- No tracked file under `projects/mcp-test-20261226-*` was changed. Existing untracked user files were left untouched.

## Verified / unmet / next

- Verified: code-level review fixes and the automated assertions listed above. Automated tests use mocked PowerPoint export where noted; the PDF test reads back the produced PDF and verifies selected page count/order markers and source-file hashes.
- Unmet: the connected md-slide-tool plugin exposes 10 tool wrappers and has no `deck_assets` or `deck_export` entry. A read-only `decks_list` call failed with MCP SSE probe HTTP 429. The service could not be restarted from this session, so post-fix `tools/list` 14-tool verification and real `deck_assets`/`deck_export` calls could not be performed. Earlier live results on the pre-review SHA are not evidence for this final SHA. No final-SHA PNG paths or source-PPTX hash-preservation claim is made.
- Next: the department lead reviews the pushed branch and creates the PR. Before merge, restore MCP connectivity (the current probe returned 429), reconnect the client, confirm 14 tools, run `deck_assets` and `deck_export` on a separate validation deck, inspect every PNG including the problem page, and record the original PPTX SHA before/after.
- Merge: not performed.
