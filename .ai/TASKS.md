# TASKS

## Freeform MCP image, arrow, and output path correction (2026-12-15)

- **State:** Implementation and focused automated verification complete; real-deck preview remains HUMAN_REQUIRED.
- **Scope:** Correct image `src` resolution and warning behavior, render freeform arrows as block arrows, return QMD/PPTX saved paths from `deck_render` and `deck_update`, and constrain client instructions in MCP descriptions and `docs/AI_DECK_WORKFLOW.md`.
- **Boundary:** Preserve tool names/arguments, legacy `slidegen render`, DOCX, templates, and managed import behavior. Add no PDF retrieval tool; PDF retrieval stays undecided. Do not encode user-specific preferences. Preserve unrelated existing worktree changes.
- **Acceptance:** `.ai/FREEFORM_FOLLOWUP_CRITERIA.md`.
- **Verification:** Focused image/arrow/MCP tests, a rendered representative deck with image and arrow visual confirmation, legacy and DOCX regression checks, Python compile, and `git diff --check`. Record any unavailable environment gates.
- **Delivery:** Create a branch and commit, then open a PR without merging.
- **Verified:** Focused freeform/MCP selection 30/30 passed in the Docker image using an isolated copy with Git HEAD templates; Python compile and `git diff --check` passed. 76/77 tests passed in the broader 2-module run. The single M3 asset-generation failure reproduces unchanged against Git HEAD code.
- **Unmet:** Connected MCP preview returned HTTP 429, so no real-deck visual preview could be inspected. Host Python lacks PyYAML/FastMCP; tests therefore ran in Docker. Existing worktree template deletions were preserved.
- **Next:** Open a Draft PR. After MCP reconnects, create one test deck via `deck_render`, upload a PNG, `deck_update` with its returned `src` and a block arrow, then inspect every `deck_preview` image. MCP descriptions changed; consumers must refresh/reconnect and retrieve the tool list.

## AI deck authoring workflow (2026-12-14)

- **State:** Implementation and independent verification complete; PR pending.
- **Scope:** Establish one QMD-backed MCP workflow for freeform deck design, same-deck revisions, all-slide presenter notes, uploaded images, and API-only preview/verification. Put the full instructions in `docs/AI_DECK_WORKFLOW.md`, link from README, keep AGENTS.md aligned, and put key constraints in tool descriptions and successful render guidance.
- **Boundary:** Preserve existing MCP tool names and arguments, templates, standard `slidegen render`, and DOCX. Do not create or commit generated PPTX decks or secrets. New decks use `deck_render` once with complete content and `generation_mode='freeform'` to obtain `deck_id`; all revisions use `deck_update` on that id, which saves and renders.
- **Acceptance / test plan:** AC-DECK-01–04 and the matching section in `.ai/TEST_PLAN.md`.
- **Verification:** Focused `tests.test_mcp_server` assertions cover descriptions, successful response guidance, and PPTX notes-coverage metadata; also run Python compile and `git diff --check`.
- **Verified:** `tests.test_mcp_server`: 51 tests, 0 failures, 2 existing environment-dependent skips. `python -m py_compile mcp/server.py` and `git diff --check` PASS. Independent Test, Review, and Architecture gates PASS.
- **Unmet:** After this source change is merged and the MCP server is refreshed/restarted, the consuming client must reconnect and retrieve the tool list. This refresh requirement is documented in README and the full guide.
- **Next:** Review and merge the PR; then refresh/reconnect the consuming MCP client and retrieve the updated tool list.
## Local Windows VS Code workflow (2026-12-14)

- **State:** Implementation and focused checks complete; Windows task-list and template-launch gates remain HUMAN_REQUIRED.
- **Scope:** Run manual project/template creation and QMD-to-PowerPoint build from a locally opened Windows VS Code workspace. Keep QMD editing and PowerPoint on Windows; run render and MCP generation in Docker without requiring Dev Containers.
- **Boundary:** Preserve `slidegen render` behavior, current templates, DOCX, and the existing MCP launcher endpoint. Do not add save-triggered builds or a VS Code preview implementation. PR #68 remains separate.
- **Acceptance / test plan:** `.ai/LOCAL_WINDOWS_WORKFLOW.md`.
- **Verification:** Built-in Run Task visibility; template creation and PowerPoint opening; QMD Docker render and PowerPoint opening; focused MCP tests; README / task consistency; full available checks and `git diff --check`. Mark unavailable host GUI or Docker checks HUMAN_REQUIRED.
- **Verified:** Template/task tests 6/6 PASS; MCP server tests in Docker 48/48 PASS; PowerShell 5.1 parser, Python compile, task JSON parse, and `git diff --check` PASS. A temporary QMD under a Japanese/space-containing path rendered in Docker and opened as a PowerPoint window. A failed HTML-only fixture did not open PowerPoint.
- **Unmet:** VS Code was not running, so Run Task list visibility and the template task's real PowerPoint launch are unverified. The generated test deck remains open in PowerPoint and its locked temporary folder could not be removed. Full `npm test` is blocked by the unchanged base `tests/test_m7_generate.py` NUL bytes before it reaches the extension suite; the extension suite was run separately and passed.
- **Next:** Close the temporary PowerPoint deck and remove `projects/local workflow検証/`; verify Run Task visibility and the template task on Windows. Draft PR #69 is open against PR #67's branch. Keep PR #68 separate and preserve its README instructions during eventual rebase/merge conflict resolution.

## Slidegen Template New task distribution fix (2026-12-14)

- **Scope:** Replace the extension-contributed `mdSlideToolTemplate` task with a built-in VS Code shell task that runs the existing `slidegen template new <id>` command and opens the created `template.pptx` in Windows PowerPoint after successful creation.
- **Acceptance:** DS-06 in `.ai/ACCEPTANCE_CRITERIA.md`.
- **Verification:** Distribution Setup task checks in `.ai/TEST_PLAN.md`, including task discoverability, successful creation/open, and duplicate-ID failure without overwrite or open. Preserve existing templates and direct CLI behavior.
- **Status:** Implementation and focused automated checks pass: Python template tests 5/5, VS Code extension tests 22/22, PowerShell parser, CLI help, duplicate-ID rejection with unchanged PPTX hash, and `git diff --check`. Full `npm test` remains blocked by a NUL byte in the unchanged base file `tests/test_m7_generate.py`. Actual Run Task picker visibility and PowerPoint opening remain HUMAN_REQUIRED because computer-use denied VS Code control and the shell process has no interactive desktop session. This helper is for a local Windows workspace; it does not run in the Dev Container.

## Distribution setup slice (2026-12-12)

- **State:** Draft PR #63 is open from `codex/distribution-launcher`; full `npm test` is blocked by unchanged base test-file NUL bytes described below.
- **Scope:** Add a manually clicked Windows launcher that waits for Docker Desktop / Docker Engine and starts the local MCP server once. Add `slidegen template new <id>` to copy the waves_blue PPTX and style assets into `mcp/templates/<id>/`. Update first-run README instructions for local AI, dependencies, tool-list refresh, status, and common failures.
- **Boundary:** Do not add automatic startup. This repository has no tunnel provider, authentication, or endpoint configuration, so do not guess at a public tunnel; keep local MCP on loopback. Do not store secrets. Preserve `slidegen render`, DOCX, and existing MCP templates. Treat the PR #60 sample PPTX as read-only source material.
- **Acceptance:** DS-01 through DS-05 in `.ai/ACCEPTANCE_CRITERIA.md`.
- **Verification:** Distribution Setup in `.ai/TEST_PLAN.md`: focused CLI/template checks, CLI help, launcher idempotency/status/error checks, README-command consistency, `npm test`, actual Windows launcher run, create/inspect/delete a test-only template, Python compile, and `git diff --check`. If Docker daemon access is denied, report that as HUMAN_REQUIRED rather than passing it.

- **Verified:** 52 focused tests (50 pass / 2 skipped); skips are Windows directory symlink privilege and Dev Container `/work` mount requirements. `tests/test_launcher.ps1` (4 identity/parser cases), PowerShell parser, Python compile, CLI help, `npm pack --dry-run` (sample deck included / Python cache excluded), and `git diff --check` pass. Windows launcher reused existing MCP PID 15880 without a second start. A separate-port launcher copy started a new MCP server and `initialize` / `tools/list` passed. A temporary four-slide template was created, appeared in `templates_list`, and was removed.
- **Unmet:** Full `npm test` stops before the suite because unchanged `tests/test_m7_generate.py` in base `60e72d5` contains two NUL bytes (`SyntaxError: source code string cannot contain null bytes`); the extension test stage was not reached. No tunnel provider/auth/endpoint is configured, so only local loopback is implemented.
- **Next:** Review PR #63. Resolve the pre-existing NUL test file in a separate task before claiming a full-suite pass. Specify a tunnel provider and access control if remote AI access is required.
## M6b: パターン生成器

- **状態**：実装・ローカル検証済み（Issue #122、`codex/m6b-generator`）。
- **範囲**：QMD の cols3v / cols3h / flowv / triangle / flowh / compare / band / grid を M6a style.css に基づき、既存 PPTX 後処理で標準 PowerPoint 図形へ変換する。未知・不完全なスタイルと収まり警告を含む。`slidegen new` はテンプレートフォルダの付属ファイルを一式コピーする。
- **受入条件**：`.ai/ACCEPTANCE_CRITERIA.md` の AC-M6B-01〜07。
- **検証**：`.ai/TEST_PLAN.md` の grid / cols3v / flowv / compare / band / stack / warning / missing-style coverage、既存 M6a focused tests、`npm test`。VS Code 拡張と同期基盤は変更しない。
- **制約**：`manual-check*` と未追跡 `projects/sampledayo/` は変更しない。通常は M6a style schema を維持する。push は行わない。
- **M6 修正ラウンド1（2026-12-09）**：ユーザー確定仕様に従い、M6a 抽出の代表要素一貫性と theme 色表記を追加し、M6b の selector 判定、cols3h、triangle、折り返しずらし、自動帯条件を修正する。このラウンドは style schema に `theme:<scheme>` / `theme:<scheme>@<brightness>` を追加する例外である。受入は AC-M6A-06 / AC-M6B-07、テストは `.ai/TEST_PLAN.md` の M6 correction round 1 を参照。実装・抽出側テストを先に検証してから生成側を検証し、`npm test`、compile、diff check、独立 Test / Review / Architecture を記録する。既存の `manual-check*` / `projects/*` 未追跡データは変更しない。
- **M6 修正ラウンド1 実行結果（2026-12-09）**：集中テスト 55/55 PASS。`npm test` PASS — Python 175 total / 111 passed / 64 skipped、VS Code extension 23/23 passed / 0 skipped。64 skip は Quarto、Bash、Pandoc を要する実レンダー統合テスト（`real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`）。Python compile、`git diff --check` PASS。独立 Test / Review / Architecture PASS。実レンダー統合64件はこの Windows 環境では未実施。
- **M6b execution record (2026-12-09)**：`tests.test_m6_generate` 20/20 PASS。`npm test` final run: Python 165 total / 101 passed / 64 skipped; VS Code extension 23/23 passed / 0 skipped. The 64 skips require Quarto, Bash, and Pandoc (`real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`). Python compile and `git diff --check` PASS. Independent Test, Review, and Architecture gates PASS. No VS Code extension or sync/watcher/checkpoint code changed. Real render integration remains unverified in this Windows environment.
- **M6 修正ラウンド2（2026-12-09）**：四辺クランプを card/bar/triangle/compare/band と最終パーツ割当領域に適用し、折り返しシフト後の compare image と自動 band も切り詰める。テキストボックスは `anchor="t"`、`MSO_AUTO_SIZE.NONE` とする。`tests.test_m6_generate` 30/30 PASS。`npm test` exit 0 — Python 180 total / 116 passed / 64 skipped、VS Code extension compile + 23/23 PASS。64 skip は Quarto、Bash、Pandoc が必要な実レンダー統合（Dev Container は Docker pipe access denied のため未実施）。Python compile、`git diff --check`、独立 Test / Review / Architecture PASS。commit は `codex/m6b-generator` に作成、push は行わない。

## M6a: スタイル抽出と読み込み

- **状態**：実装・自動検証済み（`codex/m6a-style-extract`）。
- **範囲**：見本 PPTX とスライド対応表から CSS 風スタイルを抽出し、決定的に読み書きする。`slidegen template extract`、`docs/M6_STYLE.md`、単体テストを追加する。生成器（M6b）、QMD フェンス文法、往復対応（M6c）、VS Code 拡張は対象外。
- **制約**：`slidegen render`、docx、同期基盤・プロトコルを維持する。実見本デッキをコミットしない。
- **検証**：`tests/test_m6_style.py`、`tests/test_m6_extract.py`、既存を含む `npm test`、Python compile、CLI help、`git diff --check`。件数・skip と理由を記録する。

### M6a 実デッキ照合後の修正要件

- gap は同一スライド上の `card` / `bar` インスタンス間だけで計算する。同じ行・列は y/x の差 0.5cm 以内、隣接ペアのみを使い、負値は除外する。値が丸め後に異なる場合は最小値と警告を出す。
- `cover` / `toc` 以外では全プレースホルダをロール推定から除外する。テキストロールも全インスタンスを集約し、全ロール共通の代表は y 最小、同点なら x 最小とする。
- frame は `cover` / `toc` 以外のパーツ型スライドにある、ロール割当済みかつスライド内に完全に収まる図形から算出する。範囲外の割当図形名をレポートする。
- band は塗りまたは枠線があり、スライド幅の半分を超える四角形のうち最大面積を選ぶ。
- cols3h のバー内画像を含む画像ロール集約を回帰テストで確認する。

### M6a 実デッキ照合後の修正記録（2026-12-09）

- **検証**：M6a 集中テスト 18/18 PASS。`npm test` は Python 138件中74 PASS・64 skip、VS Code extension 23/23 PASS。64 skip は `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)` によるもので、Dev Container の実レンダー統合は未実施。
- **補助確認**：Python compile、CLI help、`git diff --check` PASS。
- **独立レビュー**：PASS。隣接ペアの許容差判定、同一ロール画像集約、実見本のgap/frame値を確認した。タイトル・本文プレースホルダ除外とcoverタイトル例外もテスト済み。

### M6a 抽出修正2（2026-12-09）

- テキストロールは、名前 `<part>.<role>`、文言マーカー（「タイトル」または大文字小文字を区別しない `title`、次に「文章」「内容」）、位置推定の順で決める。
- `card` / `bar` の矩形内に中心がある未割当テキストは枠ごとに y 順で集め、最上部を `title`、残りを `body` とする。`band` 内の未割当テキストは `text`、`compare` は divider の左右端とスライド端で確定した列範囲内かつ対応見出しより下の未割当テキストを `body` とする。divider で列範囲を確定できない場合は未割当として報告する。
- frame は `card` / `bar` / `band` / `divider` / `underline` の割当済み図形だけから算出する。全てスライド内に完全に収まること。テキスト・画像ロールは frame に含めない。
- 回帰テスト：`Title` マーカー、枠内テキストの上下順、compare 見出し下の本文、枠より広い本文が frame 余白に影響しないこと（実見本の期待値 left 0.62 / right 0.88 / top 1.85）。
- `tests/test_m6_extract.py` と `npm test` を実行し、Python / extension の件数、skip と理由を記録する。VS Code 拡張コードは変更しない。
- **実行記録**：M6a 集中テスト 18/18 PASS。`npm test` PASS — Python 142 total / 78 passed / 64 skipped、VS Code extension 23/23 PASS / 0 skipped。64 skip は実レンダー統合で Quarto、Bash、Pandoc が必要なため（suite skip marker: `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`）。Python compile、CLI help、`git diff --check` PASS。独立 Test / Review / Architecture PASS。
- **制約**：比較スライドは既存 divider から左右列範囲を確定できる場合だけ位置による本文推定を行う。divider がない場合、列境界を確定できないテキストは未割当のままレポートする。

### M6a 抽出修正3（2026-12-09）

- 画像の位置推定対象は `cols3v` / `cols3h` / `compare` とする。`toc` はページ型で包含判定に使う枠や列がないため対象外とし、`toc.image` と明示された場合も含めて picture または画像塗りの図形だけを `image` に割り当てる。
- `cols3v` / `cols3h` の `card` / `bar` 内で確定画像がなく、未割当・無文字の四角形または角丸四角形が枠内に完全に含まれる場合、位置推定で `image` に割り当てる。compare は確定済み divider の左右列範囲を使う。
- 同じ枠／列に候補が複数ある場合は最も左、同位置なら最も上の1つだけを採用する。残りは未割当として報告し、推定で割り当てた図形名を「位置推定で image に割り当て」とレポートする。
- 回帰テスト：cols3h のバー内無地四角形を画像として抽出し、同じ枠に picture 画像がある場合は四角形を推定しない。toc は通常名および明示名 `toc.image` の無文字四角形を割り当てず、実画像判定だけを使う。
- `tests/test_m6_extract.py` と `npm test` を実行し、Python / extension の件数、skip と理由を記録する。VS Code 拡張コードは変更しない。
- **実行記録**：`tests.test_m6_extract` 21/21 PASS。Python 3.12 の `python3` PATH shim 経由で `npm test` PASS — Python 145 total / 81 passed / 64 skipped、VS Code extension 23/23 PASS・0 skipped。64 skip は `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)` によるもの。Python compile、CLI help、`git diff --check` PASS。
- **Gate**：確定事項を反映。実装の位置推定対象は `cols3v` / `cols3h` / `compare` のみであり、`toc` はpictureまたは画像塗りでの判定に限定する。自動名と `toc.image` 明示名の無文字四角形が割り当てられない回帰テストを追加する。
- **独立 gate**：Test PASS、Review PASS、Architecture PASS。
- **未実施**：Dev Container が必要な実レンダー統合64件（skip理由：Quarto、Bash、Pandoc が必要）。`toc` 規則未確定による保留は本指示で解消。

### M6a execution record

- **変更**：`scripts/m6_style.py`、`scripts/m6_extract.py`、`slidegen template extract`、M6a docs and tests.
- **検証**：M6a 集中テスト 9/9 PASS。WindowsApps の `python3.exe` が起動できないため、一時 PATH shim 経由の `npm test` は Python 129 total / 65 passed / 64 skipped、VS Code extension 23/23 PASS。skip は Quarto、Bash、Pandoc が必要な実レンダー統合テストで、Dev Container では未実行。
- **独立 gate**：Test、Review、Architecture PASS。
- **未実施**：Dev Container 上の実レンダー統合テスト。PowerPoint GUI は本タスクの必須確認外。

## M4: Docker Sync Engine（v3）

T-401〜T-410 は v1 前提のため本タスクリストから削除した。履歴は Git と PR #20 を参照する。

## 未確定事項

1. PowerPoint の open / dirty 検出の保証範囲の境界（手段は T-412 で確定。COM に届かない環境での扱いと、ホスト側の状態通知コンポーネントの具体設計が残る）。
2. 置換（publish）時のロールバックの方法と範囲。
3. 同期チェックポイントの保持項目、保存場所、形式（本文を複製しない原則は維持）。
4. Diff の範囲（M3 が扱える要素の具体的な線引き）。
5. QMD が VS Code 上で open-dirty のときに PPTX → QMD 同期をどう扱うか。
### T-411: v3 設計整理

- **やること**：M4 v3 の設計を `docs/M4_SYNC_ENGINE.md`、`.ai/MILESTONE.md`、本ファイル、`.ai/TEST_PLAN.md` に反映し、Draft PR レビューへ出す。
- **完了の目安**：4文書が v3 方針で一貫し、未確定事項を明記した設計レビュー可能な Draft PR になる。

### T-412: PowerPoint open / dirty 検出の実機実験

- **状態**：実施済み（2026-12-05）。結果は `docs/M4_T412_OPEN_DIRTY_DETECTION.md`。open はロックファイル＋排他オープンで、dirty は同一セッションの COM 照会（`Presentation.Saved`）でのみ検出できた。

- **やること**：対象 PPTX の open / dirty 状態を検出する候補手段と保証範囲を Windows 実機で調べる。
- **完了の目安**：状態別の観測結果、検出限界、失敗時に同期を止める動作を記録する。保証方法は未確定事項に依存する。

### T-413: 未保存編集の保全実機実験

- **状態**：実施済み（2026-12-05）。結果は `docs/M4_T413_UNSAVED_EDIT_PRESERVATION.md`。未保存編集がある状態での render は commit 時に Permission denied で安全に失敗し、正式 PPTX と未保存編集の両方が保全された。

- **やること**：PowerPoint に未保存編集がある状態で同期要求を発生させ、編集の上書き・消失が起きないことを確認する。
- **完了の目安**：未保存編集を保全できる条件と失敗条件の証拠を記録する。open / dirty 検出と停止動作の確定に依存する。

### T-414: チェックポイント比較と片側変更の実機実験

- **状態**：実施済み（2026-12-05）。結果は `docs/M4_T414_ROUNDTRIP.md`。チェックポイント機構は未実装のため、その前提となる片側変更の手動往復（PPTX 編集 → import → 再ビルド → QMD 編集 → render）を確認し、すべて成立した。チェックポイント方式の確定は T-415 に委ねる。

- **やること**：チェックポイント後の QMD のみ変更、PPTX のみ変更を作り、比較と PPTX → QMD import → 再ビルドを確認する。
- **完了の目安**：両片側ケースの判定、変更保護、生成結果を記録する。チェックポイント方式と Diff 範囲の確定に依存する。

### T-415: 同期チェックポイント／変更検出の実装

- **状態**：実装済み（2026-12-05）。`.md-slide-tool/checkpoints/<document-id>.json` に全QMD/PPTX/assets fingerprintを保存し、render/import transactionと`slidegen status`の比較へ接続した。単体分類、checkpoint置換後のtransaction rollback、render → status → QMD編集 → render → PPTX編集 → importの結合シナリオをDev Containerで確認。

- **やったこと**：QMD全体（front matterを含む）/PPTX/assetsのSHA-256を保存し、statusで片側・両側変更を表示。本文は複製しない。
- **完了確認**：render/import transactionと同じcommit/recovery境界でチェックポイントを更新する。render中にQMDが変わった場合はstale候補をcommitしない。

### T-416: watcher / debounce と自己生成書き込み抑制の実装

- **状態**：実装済み。polling watcher、2回連続判定によるdebounce、document lock中の評価抑制、JSON Linesイベントを追加。
- **やること**：QMD / PPTX の保存イベントを監視し、重複を coalesce し、同期が生成した書き込みを再トリガーとして扱わない。
- **完了の目安**：保存1回あたりの有効処理が重複せず、同期ループが起きない。変更 fingerprint の確定に依存する。

### T-417: QMD → PPTX 自動同期の実装

- **状態**：実装済み。`slidegen watch <file> --sync`、PPTX open lock-file 停止、同期イベント、episode 単位の失敗抑止を追加。Dev Container で実レンダー統合テスト4件と `npm test`（77件）を実行し、すべて PASS。
- **やること**：QMD 保存時に判定を行い、安定した QMD のみ変更の場合に既存 render 経路を実行する。PPTX open 時は停止して保存・終了を案内し、PPTX 側の未取込変更を保護する。
- **完了の目安**：QMD 変更が安全に PPTX へ反映され、保護条件では同期が停止し、render 失敗を無限再試行しない。T-417 の結合テストと `npm test` が通る。

### T-418: PPTX → QMD 自動同期の実装

- **状態**：実装済み・自動検証済み（2026-12-05、T-421 回帰で再確認）。PPTX のみの変更を import → render し、QMD/assets へ反映する。QMD open-dirty 受入 gate は未完了であり、T-418 全体の受入完了とは扱わない。
- **やること**：PPTX 保存時に PPTX のみ変更と判定した場合、M3 import 後に PPTX を再ビルドする。
- **完了の目安**：import / 再ビルドが既存 transaction recovery と整合し、QMD 側の未保存編集を失わない。QMD open-dirty の扱いと import 対象の確定に依存する。
- **未解決 gate**：今回の実装はQMD open-dirtyを検出しないため、QMD側の未保存編集を失わない受入条件は未確認。判断・検証完了までゲートを未完了として保持する。import対象は既存M3対応範囲に限定する。

### T-419: 両側変更の競合検出と停止の実装

- **状態**：実装済み（2026-12-05、T-421 回帰で再確認）。`slidegen watch --sync` の安定した `conflict` を競合 episode ごとに一度 `sync_conflict` として通知し、変更側・matches 内訳・手動解決メッセージを含める。競合中は render/import をせず、解消後の通常同期と再競合通知を統合テストで確認する。
- **やること**：QMD / PPTX の両側変更を検出し、同期を停止して状態を示す。解決 UI は M5 に委ねる。
- **完了の目安**：どちら側も自動上書きされず、M3 が扱える範囲の競合として記録される。Diff 範囲の確定に依存する。

### T-420: 状態表示と pause / resume の実装

- **状態**：実装・検証済み（2026-12-06）。`.md-slide-tool/sync-paused` によるプロジェクト単位の停止、`slidegen pause/resume`、`status` の Sync 表示、停止中の `sync_paused` 通知と再開後の通常同期を追加。Dev Container の T-421 `npm test`（87件）と PPTX/DOCX render regression が PASS し、結合シナリオでも pause → QMD 編集 → 保留 → resume/render → `in_sync` を確認済み。
- **やること**：同期状態、停止理由、利用者に必要な案内を表示し、自動同期の pause / resume を提供する。
- **完了の目安**：停止・再開後に状態を再評価し、誤った方向への同期を行わない。open / dirty の失敗状態表示は検出設計に依存する。

### T-421: テストと regression

- **状態**：実装・検証済み（2026-12-06）。`tests/test_sync_watch.py` に初回 `in_sync` から QMD render、PPTX import/render、両側変更の無書き込み競合停止、pause 中の保留と resume 同期までを通す実 render 結合シナリオを追加。Dev Container の `npm test` 87件 PASS、`tests/m2-render-regression.sh` の PPTX / DOCX 回帰 PASS。
- **やること**：M4 の自動テストを追加し、M1〜M3 と DOCX の既存 regression を確認する。実機必須項目は別途実施する。
- **完了の目安**：自動検証が通り、実機必須項目と未検証事項が明示される。未確定事項に依存するテストは設計確定後に具体化する。
- **未完了 gate**：QMD open-dirty 保護は HUMAN_REQUIRED のまま。T-421 では実装・検証せず、AC-T418-05 の受入条件を閉じない。

### T-422: 同期成功後の PowerPoint 自動再オープン

- **状態**：実装・自動検証済み。Dev Container の `npm test` は 89 件 PASS。Windows PowerShell 5.1 の構文チェックも PASS。追加分として、再オープン直前に Yes/No 確認（60秒タイムアウト）を表示し、No / タイムアウトでは開かず依頼を消費する。期限切れ・ロック中依頼がダイアログなしで消費されることを Windows PowerShell 5.1 で再確認済み。ダイアログ表示自体は遥との実機確認待ち。
- **やること**：`qmd_changed` / `pptx_open` の後に render が成功した場合だけ `.md-slide-tool/reopen-request.json` と `sync_reopen_requested` を出す。PPTX 起点同期、通常 render、競合、失敗では出さない。
- **完了目標**：指定4ケースの Dev Container 結合テスト、Windows PowerShell 構文チェック、`npm test` が PASS。PowerPoint デスクトップでの起動は実機確認として未実施。

### T-423: blocked 時点の確認と承認時の PowerPoint 保存・クローズ

- **状態**：実装・自動検証済み（2026-12-06）。T-422 を基礎に、QMD 起点 episode が PowerPoint open で blocked になった時点にホスト確認 prompt を発行する。本人の Yes がある場合だけ PowerPoint 側ヘルパーが対象 presentation を COM で保存・終了し、同期成功後の再オープンを二度目の確認なしで許可する。
- **方針改訂**：開いている PPTX は本人の明示的な Yes がある場合に限り保存・終了してよい。無言で PowerPoint を操作しない原則は維持する。
- **やること**：`reopen-prompt.json` の episode 単位発行・状態変化時の掃除・警告のみの書込失敗、ヘルパーの prompt / approval 処理、承認後の再オープンを実装する。`pptx_changed`、conflict、pause 中には prompt を出さない。
- **自動検証**：Dev Container `npm test` は 90 件 PASS。`tests/test_sync_watch.py` で blocked prompt の一度だけの発行、解除時の消費、PPTX 起点での非発行、prompt 書込失敗時に同期が継続することを確認した。Windows PowerShell 5.1 の `PSParser.Tokenize` は PASS。期限切れ・ロック無し prompt はどちらもダイアログなしで消費され、承認ファイルを作らないことを実機 smoke で確認した。prompt 書込失敗テストは、同期成功後に既存フローが発行する `sync_reopen_requested` を待つよう期待イベントを補正した。
- **未実施事項**：ダイアログ表示と COM の保存・クローズは実機で未確認。独立レビューでは basename による presentation 照合のため、別フォルダーにある同名 PPTX を誤認する可能性が指摘された。今回の修正範囲外としてコードは変更せず、要確認事項として報告する。

### T-424: VS Code QMD open / dirty gate と PPTX import 承認

- **状態**：実装済み。自動テスト・VS Code 型チェック・VSIX 化の結果は完了報告に記録する。Windows 実機でのダイアログ／保存／ステータスバー確認は HUMAN_REQUIRED。
- **やること**：VS Code の新鮮な open/dirty 状態で QMD の render/import を保護し、open-clean QMD への PPTX import は相関した明示承認を要求する。watcher の判定をステータスバーへ出し、ローカル VSIX を Dev Container セットアップからインストール可能にする。
- **範囲**：ファイル通信は `.md-slide-tool/vscode-state.json`、`import-prompt.json`、`import-approved.json`、`sync-state.json`。M5 競合解決 UI および T-423 の PowerPoint 側確認フローは変更しない。
- **検証**：`tests/test_sync_watch.py` に prompt 発行・承認後 import・dirty block と再開・pause 中の prompt 非発行を追加する。状態ファイルが無い場合の既存自動 import テストも維持する。拡張は `tsc --noEmit` と `npx @vscode/vsce package` を実行する。
- **未実施事項**：Windows VS Code で通知表示、QMD 保存後の承認、status bar 更新を実際に操作確認する。実機確認までは AC-M4-08 を全面 PASS としない。

### T-425: 部分 render による同期の時差短縮調査

- **状態**：調査・記録済み（2026-12-06）。結果は [`docs/M4_T425_PARTIAL_RENDER_INVESTIGATION.md`](../docs/M4_T425_PARTIAL_RENDER_INVESTIGATION.md)。1 / 5 / 20 枚の全体 render 中央値は約1.43 / 1.48 / 1.52秒。Quarto / Pandoc に公式のスライド単位 render 指定は見つからず、限定条件の PPTX package part 差し替え実験は成立したが、本番導入の短縮効果は確認できず見送りを推奨する。
- **やったこと**：Dev Container の使い捨て `/tmp` fixture で render を計測し、stable slide ID による差し替え、media / relationship / assets / layout 参照を検証した。実験スクリプトはリポジトリに残していない。本体コードは変更していない。
- **次の候補**：T-426 として、ホストヘルパーの2秒ポーリングを500ミリ秒にした際の end-to-end 遅延と CPU / I/O を測定する。

### T-426: ポーリング間隔の短縮による同期時差の削減調査

- **状態**：調査・既定値変更済み（2026-12-06）。計測と結論は [`docs/M4_T426_POLLING_INVESTIGATION.md`](../docs/M4_T426_POLLING_INVESTIGATION.md)。ホスト helper の期限切れ依頼検出中央値は1,131ms（2秒）から164ms（500ms）へ、Dev Container watcher の安定検出中央値は1,390ms（1,000ms）から660ms（500ms）へ短縮した。画像入り20枚 fixture の fingerprint は CPU 約1.3ms/回で、500ms polling 時の読み取り量は約3.43MB/s。物理読み取りは OS cache により観測されなかった。
- **変更**：helper と `slidegen watch` の既定 polling interval を500msに変更した。安定判定、同期分類、安全性のロジックは変更していない。
- **検証**：Dev Container `npm test` 全94件 PASS、Windows PowerShell 5.1 parser PASS。PR CI の結果は完了報告に記録する。
- **次**：PR を作成し、CI PASS を確認してマージする。
### T-427: 開いたまま取り込み（PowerPoint を閉じずに保存のたびに取り込む）

- **状態**：実装・自動検証済み（2026-12-06）。Dev Container の T-427 実 render 7件、比較器回帰5件、`npm test` 105件が PASS。独立 Review / Architecture PASS。
- **やること**：ロック中の PPTX を一時 snapshot にコピーし、コピー安定性・ZIP・python-pptx 読み込みを検証する。事前 import で同一内容の再保存を判定し、QMD が checkpoint と一致する場合だけ PPTX checkpoint を静かに進める。実変更は T-424 の承認／自動 import を snapshot 入力で行い、ロック中の render を省く。
- **範囲外**：QMD → PPTX の open 時動作、T-423 helper、競合解決 UI、PR 作成、push。
- **検証**：ロックありの変更承認、byte-only 再保存、未承認後の新変更、画像差し替え、両側競合、壊れた snapshot の再試行、およびロックなし・T-422/T-423/T-424 回帰をコンテナ統合テストと `npm test` で確認済み（105件 PASS）。
- **ドキュメント**：`docs/M4_SYNC_ENGINE.md` に「開いている PPTX の読み取りは snapshot 経由で許可、上書きは禁止」を記載する。
- **未実施事項**：Windows PowerPoint 実機で開いたままの保存・ロック維持・未保存編集保持を確認する。PR 作成・push は行わない。


### M5a: 競合もどきの自動解消（内容レベル比較による競合の再判定）

- **状態**：実装・自動検証済み（2026-12-06）。最終 Dev Container `npm test` 113件 PASS（155.619秒）。独立 Review / Architecture PASS。
- **やること**：T-427 の QMD AST/assets/参照画像比較を安定した byte-level `conflict` の再判定へ広げる。全成功チェックポイント経路に `contentHash` と `frontMatterHash` を保存し、本文や front matter の文字列は保存しない。旧 checkpoint は書き換えず従来の競合扱いにする。再分類結果は既存の同期・pause・open/dirty・VS Code 承認ゲートへ合流させる。
- **受入**：QMD のみ実変更、PPTX のみ実変更、両側同内容、本物の競合、旧 checkpoint、指紋計算失敗をコンテナ統合テストで確認する。前者2つは通常フローで同期後 `in_sync`、同内容は import/render なしで `in_sync`、本物の競合と旧 checkpoint・計算失敗は無書き込みで停止する。
- **範囲外**：競合差分 UI、勝者選択、PR 作成、push。
- **検証**：Dev Container の `npm test` 113件 PASS（実行時間155.619秒）。構文確認、`git diff --check`、focused regression PASS。Test Agent は環境アクセス制約により独立全件実行できず、coverage audit を実施した。
- **ドキュメント**：`docs/M4_SYNC_ENGINE.md` に M5a の contentHash 仕様、再分類表、旧 checkpoint 後方互換を追記する。
- **未実施事項**：Windows + Dev Container + PowerPoint の実機確認はまとめて行う。PR 作成・push は行わない。

### M5b: 本物の競合の差分表示と解決
- Status: Implemented and automated checks passed (2026-12-06). Issue #99; branch `codex/m5b-conflict-ui`; independent Review, Test, and Architecture passed.
- **範囲**：M5a 再判定ロジックは変更せず、本物の競合の slide-id 差分を `conflict.json` に記録する。VS Code 拡張は5秒ポーリングで一度だけ通知し、QMD を既定にした差分表示とスライド単位の採用選択を提供する。解決選択は `conflict-resolution.json` に書き、watcher が一致する conflictId の解決だけをM3 transactionと既存 pending-render 経由で適用する。
- **受入条件**：`.ai/ACCEPTANCE_CRITERIA.md` の AC-M5B-01〜05 を参照。
- Not done: Windows VS Code and desktop PowerPoint manual gate H-M5B-01 remains. No PR or push.

### Issue #108: Recoverable trial-import failure conflicts

- **状態**：自動実装・Pandocあり全件検証済み。Pandocなしでは実レンダー統合55件をskip（理由：Quarto / Bash / Pandoc不足）したため、その実行は全件PASSとして扱わない。
- **Scope:** Preserve failed trial-import exception messages in empty conflict records and `sync_conflict` events; show the reason in the VS Code panel and provide a separate conflictId-bound QMD-whole-deck resolution request handled by Watcher/Core.
- **Compatibility:** Keep ordinary slide-diff conflict and `conflict-resolution.json` protocol unchanged. Do not offer PPTX adoption when the deck cannot be imported. Bump the extension from 0.2.3 to 0.2.4.
- **Verification:** Add documentId-mismatch watcher integration coverage for reason persistence and QMD whole resolution through `in_sync`, plus extension coverage for empty-diff reason and whole-resolution request. Run full suites with Pandoc available and unavailable; report skips/reasons and do not call a run complete if required integration coverage is skipped.
- **Restrictions:** Keep branch `codex/fix-round-2`; do not commit, push, close Issue #108, or touch any `manual-check*` directory.

### Issue #109: Three-way merged conflict resolution

- Add T-428 for Issue #109: store the exact synchronized QMD bytes beside the unchanged checkpoint JSON on every checkpoint advance; generate per-slide `mergedText` from baseline/QMD/trial-import PPTX text using the specified line-based three-way rules; accept validated `merged` choices and `mergedTexts`; expose the editable merge proposal in the VS Code panel and bump its package/VSIX version to 0.2.5.
- Keep this task within the existing M5 conflict-resolution path. Do not change the checkpoint JSON schema, add dependencies, or alter existing QMD/PPTX choices and #108 whole-document resolution.
- Run the required three-way merge unit cases, baseline lifecycle cases, merged resolution integration and invalid-payload rejection cases, no-baseline fallback, extension tests, and full `npm test` in Pandoc-present and Pandoc-absent environments. Record exact test totals and skip reasons; Pandoc-absent integration skips are not a full pass.
- Update `docs/M4_SYNC_ENGINE.md`, acceptance criteria, and test plan with baseline storage and the merged-resolution protocol.

### T-428 execution record (2026-12-07)

- **状態**：実装・自動検証済み。Docker Dev Container の Pandocあり `npm test` は Python 155/155、VS Code extension 16/16、skip 0 で PASS（334.648秒）。Pandoc/Quarto を PATH から隠した `npm test` は Python 155 total、59 skipped、96 pass、extension 16/16。59件は実レンダー統合テストで、理由は `real render integration requires Quarto, Bash, and Pandoc (run in Dev Container)`。この実行は利用可能なチェックの PASS であり、全件PASSとは扱わない。
- **追加確認**：影響する5 watcher統合テスト PASS。Python merge rule 10件 PASS。VSIX `md-slide-sync-0.2.5.vsix` package、TypeScript compile、`git diff --check` PASS。独立 Review / Test / Architecture は自動範囲 PASS。
- **未実施事項**：Windows VS Code Webview の結合編集・marker操作は H-M5B-01 HUMAN_REQUIRED。push と Issue close は行わない。

### Issue #110: Preserve QMD formatting in trial imports

- Format imported candidate QMD inside the shared `preflight_snapshot_import` path so regular import, conflict PPTX text/resolution, #109 merge PPTX proposals and buffer-diff candidates all receive the same behavior.
- Match only body text in slides paired by stable slide ID. Restore a candidate line from the longest unused contiguous QMD line run when existing Pandoc AST comparison treats the joined run and candidate as equivalent. Structure lines, non-paragraph lines and hard breaks delimit/exclude runs; changed text and unmatched slides remain untouched.
- Add deterministic unit tests and real-render watcher integrations for import and conflict PPTX resolution, including preservation of PPTX edits alongside QMD paragraph formatting, #100 and #109 regressions, and Pandoc-present/absent complete `npm test` runs with exact skip reporting.
- Update `docs/M4_SYNC_ENGINE.md`, acceptance criteria and this test plan. No VS Code extension change is expected; do not bump its version unless extension code changes.
- Keep branch `codex/fix-round-2`; do not push, close Issue #110 or touch any `manual-check*` directory.

### T-429 execution record (Issue #110, 2026-12-07)

- **状態**：実装と Pandoc 有り全スイート検証済み。通常 import、PPTX 競合選択、#109 結合案、buffer-diff を同じ preflight 候補へ接続した。
- **検証**：Dev Container の Pandoc / Quarto 有り `npm test` は Python 170/170、拡張16/16、skip 0で PASS。Pandoc / Quarto を PATH から隠した実行は Python 170 total、107 passed、63 real-render integration skips、拡張16/16 PASS。この実行は全件PASSではない。対象4 watcher 統合は4/4 PASS。
- **変更**：`scripts/m3_entry.py`、`scripts/m3_content.py`、`scripts/import-pptx.py`、watcher tests、M4 sync docs、AC / TEST_PLAN。
- **VS Code**：拡張コード変更なし、version 0.2.5 のまま。
- **状態**：PR #45 用の `codex/fix-round-2`。push と Issue close は未実施。`manual-check*` は変更していない。

### Issue #111: 状態ターミナル、ヘルパー全体監視、新規デッキ自動監視

- **範囲**：拡張の疑似ターミナルへ既存状態ファイル由来の遷移ログを出す。ホスト PowerPoint ヘルパーに repository-root 再帰監視を追加し、projects 配下の新規 PPTX デッキに `watch --sync` を起動する supervisor を追加する。
- **制約**：既存 watcher 状態ファイル形式・ステータスバー・`slidegen render`・DOCX 機能を維持する。`manual-check*` と既存の未追跡 fixture には触れない。`codex/fix-round-2` を維持し、push / Issue close はしない。
- **受入条件**：`.ai/ACCEPTANCE_CRITERIA.md` の AC-111-01〜06。
- **検証**：純粋関数と supervisor の単体テスト、PowerShell helper の複数デッキと互換モード、拡張テスト・VSIX、Pandoc 有無での全 `npm test`、skip 数と理由の記録。

#### T-430 execution record (Issue #111, 2026-12-07)

- **状態**：実装・自動検証済み。拡張状態ログは既存 JSON ファイルのみを読み、競合 marker と judgment の到着順に依存しない。helper は repository-root / 単一 deck 両モードに対応し、supervisor は `projects/` の正規 deck のみを追跡する。
- **検証**：Pandocあり `npm test` は Python 176/176、拡張25/25、skip 0。Pandoc/Bash/Quarto なしでは Python 176 total、113 passed、63 render integration skipped、拡張25/25。これは全件PASSではない。supervisor 6/6、PowerShell helper、拡張 compile、VSIX 0.2.6、`py_compile`、PowerShell parser、`git diff --check` は PASS。
- **独立 gate**：Review / Architecture PASS。
- **未実施**：Windows VS Code terminal と PowerPoint dialog / COM の実機確認。push と Issue close は未実施。
- **レシート**：verified — 自動 suite と focused checks 上記 PASS。unmet — Windows VS Code / PowerPoint 実機確認。next — Windows で端末の close / 再表示、QMD/PPTX/競合遷移、および複数 deck の reopen を確認する。

## M7: Freeform Generation (追加指示 2026-12-11)

- **状態**：実装・AI側自動検証済み。Dev Container統合確認と人間の目視Gateは未完了。ユーザー指定の `assignment-freeform.md` に基づく作業用スコープ。`.ai/MILESTONE.md` は既存M4履歴のまま維持し、この追加指示でM4完了を宣言しない。
- **範囲**：明示された `md-slide-tool-format: freeform-v1` のみをpython-pptx直接生成へ分岐する。QMD heading / bullet / `.notes` と `slide-elements` (shape/text/image/line/arrow)、意味色・テーマフォント、画像警告、MCP template_info とPNG upload、deck_render/deck_update接続を対象とする。
- **制約**：既存Quarto render、旧形式デッキ、DOCX、M3 managed metadata / transactionを維持する。自由配置shapeのPPTX→QMD完全往復と旧ブロック移植は未決定・対象外。Issue #139の入力サイズ制限は指示がないため追加しない。
- **受入条件**：`.ai/ACCEPTANCE_CRITERIA.md` の AC-FREEFORM-01〜07。
- **検証**：`.ai/TEST_PLAN.md` の Freeform Generation。Dev Container `npm test`、focused generator/MCP tests、template実物調査、waves_blue年表/4-boxesのPPTXおよびPNG確認を記録する。
- **作業記録**：verified / unmet / next とコマンド出力を作業完了時に追記する。

### M7 Freeform Generation execution record (2026-12-11)

- **verified:** New-format marker is read only from QMD front matter. `slidegen render` keeps its existing M3 transaction boundary and direct-generates only after the explicit marker. Legacy Quarto render and DOCX path remain unchanged.
- **verified:** Waves Blue and Company Blue layouts/master shapes/theme fonts/colors/text placeholder styles were inspected from the template PPTX files. A new text box measured `font.name=None` and `font.size=None`; master body styles are 32pt + • + 342900 / -342900 EMU for Waves Blue and 28pt + • + 228600 / -228600 EMU for Company Blue. The generator explicitly resolves font, bullet character, indent, spacing, and theme color tokens.
- **verified:** Final focused Python suite: 137 run, 135 passed, 2 skipped. Full feasible Python suite: 306 run, 240 passed, 66 skipped. This uses in-memory FastMCP/TextContent/ImageContent stubs; 64 skips require Quarto/Bash/Pandoc/Dev Container render integration, and 2 require Windows symlink permission or the Dev Container `/work` mount. `py_compile` and `git diff --check` PASS. Pipeline routing test confirms template staging followed by one postprocess/M7 generation.
- **verified:** `freeform_pptx.generate` produced both fixture PPTX files; timeline has one slide / 4 shapes / no warnings, four-box has one slide / 6 shapes / no warnings.
- **unmet:** Dev Container `npm test` could not run because Docker daemon access is denied. Host `npm test` cannot launch the configured `python3` shim; extension tests lack `tsc` / `node_modules`. PNG export / visual inspection is HUMAN_REQUIRED (H-M7-FREEFORM-01): the host has no registered PowerPoint COM server.
- **unmet:** GitHub issue API returned 404 for #123 and #139, so no issue status comments were posted from this session. Push / Draft PR and CI remain for Root Agent.
- **next:** Draft PR #59 is open from `codex/freeform-generation` (`cc9b673`). Run Dev Container `npm test` when Docker is available; complete H-M7-FREEFORM-01 visual review on Windows. GitHub issue APIs returned 404 for #123 and #139, so no status comments were posted.

## Freeform template materials and design hierarchy follow-up (2026-12-16)

- **State:** In progress.
- **Scope:** Apply active template materials as freeform drawing defaults; preserve explicit QMD styles; return advisory structured mismatch/design warnings; update design/workflow/MCP instructions and page review checklist.
- **Boundary:** Preserve legacy render, DOCX, and existing explicitly styled QMD output. Do not fix color/weight preferences globally. Do not touch `.worktrees/`, `mcp/templates/blue-wave/`, `projects/garden-deck-repro-output/`, or `projects/progress-report-2026-12-15/`. No branch, commit, push, or PR in this workspace task.
- **Acceptance:** AC-FREEFORM-08 through AC-FREEFORM-12 in `.ai/ACCEPTANCE_CRITERIA.md`.
- **Verification:** `.ai/TEST_PLAN.md` follow-up section; focused tests, full Python tests, VS Code extension tests, compile and diff check, plus independent Test / Review / Architecture gates.
- **Delivery:** Report Branch / Commit / PR / changed files / verification / unmet items. Branch, commit and PR are handled by the parent workflow.
