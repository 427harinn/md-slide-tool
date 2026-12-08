# M4: Docker Sync Engine — v3 設計

## 目的とコア要件

M4 v3 は、QMD と正式な PPTX を保存起点で往復させ、QMD を Git で管理しながら PowerPoint の手動編集を QMD 側へ戻せるようにするための設計である。制作フローは、AI とラフを考えて QMD にし、レンダリング後に PowerPoint でデザインを加える流れを想定する。手動編集後も QMD が有効な制作物であり続けることをコア要件とする。

同期はフィールド単位の双方向マージではなく、保存された側を入力にしてもう一方を再生成する。

- QMD を保存したら PPTX をビルドする。
- PPTX を保存したら import して QMD / assets に反映し、その結果から PPTX を再ビルドする。
- PowerPoint 側に未反映の変更があれば、QMD からのビルドで上書きしない。
- 両側に変更があれば同期を停止する。M4 は競合の検出までを担い、解決は M5 に引き渡す。
- M2 stable IDs、M3 import / transaction / recovery を再利用する。
- DOCX 等の既存機能を維持する。

同期は保存単位で行い、キー入力ごとの live sync は行わない。変換、監視、変更判定、transaction の中心は Docker / Dev Container 側に置く。VS Code と PowerPoint 側は必要最小限の UI と状態通知を担う。

## 全体フロー

### QMD 保存 → ビルド

1. QMD の保存を検出し、debounce 後に QMD / PPTX の状態を評価する。
2. 対象 PPTX の隣に `~$<PPTXファイル名>` があれば同期を止め、PowerPoint 側のヘルパーが保存して閉じるか確認する。本人が明示的に Yes を選んだ場合に限り、対象 presentation を保存して閉じる。
3. 前回同期チェックポイントと現在の変更を比較する。PPTX 側に未取込変更があれば、QMD 起点の上書きをしない。
4. QMD 側のみの変更と判定できた場合に `slidegen render` 相当のビルドを行う。
5. 成功した同期結果と新しいチェックポイントを整合する transaction 境界で確定する。

### PPTX 保存 → import → 再ビルド

1. PPTX の保存を検出し、debounce 後に QMD / PPTX の状態を評価する。
2. 対象 PPTX の隣に `~$<PPTXファイル名>` があれば同期を止め、保存して閉じるよう案内する。自動では閉じない。
3. チェックポイントと現在の変更を比較する。PPTX 側のみの変更であれば M3 の `slidegen import` 相当で QMD / assets へ取り込む。
4. import が成功した後、更新された QMD から PPTX を再ビルドする。
5. import / 再ビルドが途中で失敗または中断した場合は M3 transaction / recovery の境界と整合させ、チェックポイントだけが先行しないようにする。

## 状態判定と保護

状態判定は、QMD と PPTX の保存済み状態を前回チェックポイントと比較して行う。実装済みの `watch --sync` は、隣接する `~$<PPTXファイル名>` の有無で PowerPoint の open を簡易判定する。対象 PPTX は本人の明示的な Yes がある場合に限り、ホスト側ヘルパーが保存して閉じてよい。無言で PowerPoint を操作しない原則は維持する。T-424 では VS Code 拡張が報告する新鮮な open / dirty 状態を使い、QMD が dirty の間は自動 render / import を保留する。

PowerPoint の open / dirty をロックファイル、排他オープン、COM で調べた T-412 の結果と、未保存編集時に transaction が置換を拒否した T-413 の実験結果は、CLI の自動同期が PowerPoint の dirty 状態を識別・保護する保証を意味しない。未保存 PowerPoint 編集の比較経路も実装していない。T-424 の VS Code QMD dirty gate は実装したが、VS Code 実機での動作確認は HUMAN_REQUIRED として残す。

## チェックポイントと比較

チェックポイントは、前回同期が確定した QMD / PPTX 側の状態を識別する最小メタデータである。本文そのものを複製する中間 JSON は作らない。現在の QMD、PPTX、および必要な assets の変更をチェックポイントと比較し、次のように判定する。

| QMD 側 | PPTX 側 | M4 の動作 |
| --- | --- | --- |
| 変更あり | 変更なし | QMD → PPTX ビルド。ただし PowerPoint が開いている場合は停止・案内 |
| 変更なし | 変更あり | PPTX → QMD import → 再ビルド。開いている場合は T-427 の snapshot 経由で import し、render は閉じた後に行う |
| 変更あり | 変更あり | 競合として停止し、自動上書きしない。M5 へ引き渡す |
| 変更なし | 変更なし | 同期不要 |

T-415 で同期チェックポイントを次の通り決定・実装した。プロジェクトの `.md-slide-tool/checkpoints/<document-id>.json` に、documentId、schemaVersion、QMD 全ファイル・PPTX・同 stem `assets.json` の SHA-256、更新時刻、最後の操作（`render` / `import`）を保存する。本文は保存しない。`slidegen status <file.qmd|file.pptx>` は三つの fingerprint とチェックポイントを読み取り専用で比較し、`in_sync` / `qmd_changed` / `pptx_changed` / `conflict` / `no_checkpoint` と各ファイルの一致状況を表示する。assets は QMD 側の変更として分類する。status は render/import やチェックポイント作成を行わない。

T-416 で `slidegen watch <file.qmd|file.pptx> [--interval-ms <milliseconds>] [--emit-initial]` を追加した。watch は fs.watch を使わず、既定1秒間隔で同 stem の QMD / PPTX / assets.json とチェックポイントをポーリングする。起動時の判定は基準状態として扱い、イベントを出さない（`--emit-initial` 指定時のみ初期状態を出力）。起動後は同じ判定と全 fingerprint の組が連続2回得られた時に一度だけ JSON Lines イベントを出し、判定または fingerprint が変わると安定回数を数え直す。安定判定が別の判定から `in_sync` に遷移した場合もイベントを1回出す。document owner lock の保有中は評価を飛ばし、fingerprint / checkpoint 読み取りの前後にも lock を再確認する。lock 解放後は直前の安定判定を維持して debounce を再開するため、render/import 完了による安定した判定遷移は通知され、判定が変わらない自己書き込みは通知されない。起動時に lock が検出された場合は、最初の lock 解放後の状態を初期基準にする。lock ファイルは解放後も残るので、ファイルの存在ではなく OS の advisory lock を非ブロッキングで確認する。通常の judgment イベントは `timestamp`（UTC ISO 8601）、`target`、`judgment`、`matches`（`qmd` / `pptx` / `assets`）を含む。Ctrl+C は正常終了する。

T-417 で `slidegen watch <file.qmd|file.pptx> --sync` を追加した。`--sync` のない watch のイベント形式・挙動は変更しない。安定した `qmd_changed` は既存の `run_locked(..., ["render"])` 経路で同期する。render 直前に同じフォルダの `~$<PPTXファイル名>` を確認し、さらに document owner lock の内側で recovery 前後にも確認する。存在すれば render を止め、`type: "sync_blocked"` と `reason: "pptx_open"` を持つ JSON Lines 案内イベントを出す。案内には PowerPoint で保存して閉じるよう記載する。同じブロック episode 中は1回だけ通知し、ロックファイルが消えた後も状態が `qmd_changed` なら render を試みる。

T-418 当初は安定した `pptx_changed` を自動同期し、隣接する `~$<PPTXファイル名>` があれば同期せず `sync_blocked` / `pptx_open` を出していた。逆方向の open 動作は T-427 で snapshot import に更新した。ロックのない既存経路では、`run_locked(..., ["import", <PPTX>])` の成功後に `run_locked(..., ["render"])` を呼ぶ。失敗イベントは `phase: "import"` または `phase: "render"` と失敗理由を含み、失敗した PPTX fingerprint では再試行しない。import 成功後の render 失敗で QMD が `qmd_changed` のまま残った場合も、その import 由来の QMD fingerprint を同じ失敗 episode として抑止する。次の新しい安定変更では再評価する。`conflict`、`in_sync`、`no_checkpoint` は自動処理しない。

`--sync` の安定判定が `conflict` になった場合は `sync_conflict` を出力し、`matches` の内訳と `changed_sides`（`qmd` / `pptx`）および手動解決を求めるメッセージを含める。競合 episode 中は一度だけ通知し、`conflict` 以外へ遷移した後の再競合は新しい episode として通知する。競合中は render/import を実行せず、QMD / PPTX / assets.json / checkpoint を変更しない。通常の judgment イベントは引き続き出力する。

同期イベントは通常の judgment イベントと区別するため `type` を含む。開始・成功は `sync_started` / `sync_succeeded`、失敗は `sync_failed` とし、失敗には `reason` を含める。イベントには `timestamp`、`target`、`judgment`、`matches` も含む。render/import の標準出力は標準エラーへ流し、標準出力を JSON Lines のまま保つ。成功時は既存 transaction がチェックポイントを更新し、watch は `in_sync` への judgment 遷移を通知する。失敗した変更 fingerprint では再試行せず、次に別の安定変更が観測された時だけ再度試行する。

T-420 では同期停止をプロジェクト単位の `.md-slide-tool/sync-paused` マーカーで表す。`slidegen pause <file.qmd|file.pptx>` はマーカーを作り、すでにある場合も正常終了する。`slidegen resume <file.qmd|file.pptx>` はマーカーを削除し、存在しない場合も正常終了する。どちらもプロジェクトの `.md-slide-tool/` を使い、対象ドキュメントが複数あればすべての `watch --sync` に適用される。

`slidegen status <file.qmd|file.pptx>` は既存のチェックポイント分類とファイル一致内訳に加え、`Sync: paused` または `Sync: active` を表示する。`watch --sync` は停止中もポーリング、安定判定、通常の judgment、`sync_conflict` を続ける。安定した `qmd_changed` / `pptx_changed` は同期せず、`type: "sync_paused"` と保留中の `judgment` / `matches` を JSON Lines で出す。同じ停止中の同一 judgment・fingerprint では一度だけ通知する。マーカーを削除すると、watch は現在状態を再評価して保留中の変更を通常の同期経路で処理する。watch 起動時からマーカーがある場合も同じである。停止中の conflict 処理は通常時と同じで、自動同期しない。

この一時停止は保存時刻によるスケジュールではない。VS Code の open / dirty 状態連携は T-424 で追加した。

render は `m3_render_commit.py`、import は `import-pptx.py` の既存 `FileTransaction` にチェックポイントを最後の操作としてstageする。出力とチェックポイントは同じcommit/recovery境界で確定し、commit失敗時は同じtransactionでrollbackされる。初回チェックポイントはrenderまたはimport成功時にのみ作成する。本文を複製しない原則は維持する。比較対象となる要素の具体的な線引きは未確定であり、M3 が扱える要素に限定する方針のもとで後続設計に委ねる。

## T-422: QMD 同期成功後の PowerPoint 再オープン

`watch --sync` は、QMD 起点の render が成功し、対象 PPTX が閉じている場合にプロジェクト状態フォルダの `.md-slide-tool/reopen-request.json` を発行する。PPTX が開いておらず、QMD 起点 episode が PowerPoint open による blocked を経ていない場合は `autoOpen: true` を付け、ホストヘルパーが確認なしで開く。これにより初回 build と通常の QMD 変更の成功後も自動で開く。`autoOpen` の要求には既存の120秒期限とロック確認が適用される。

同じ QMD episode が PPTX open で blocked になった後、ロック解除後に成功した場合は `autoOpen` を付けず、T-422 の再オープン確認（または T-423 承認済みの直接オープン）を使う。PPTX 起点の同期、取り込み後の `pending-render` 正規化 render、競合、render 失敗では自動オープン要求を出さない。依頼ファイルの作成に失敗しても同期結果は成功のままとし、`sync_reopen_request_failed` を JSON Lines に記録する。発行成功時は `sync_reopen_requested` として `pptxFileName`、`requestedAt`（UTC ISO 8601）、`requestId` を出し、automatic open の場合は `autoOpen: true` も出す。依頼は episode ごとに1回。

Docker / Dev Container 内の watch はアプリを起動しない。Windows ホストでリポジトリ全体を監視するヘルパーを起動しておく。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\host\reopen-powerpoint.ps1 "C:\path\to\md-slide-tool"
```

ヘルパーは2秒間隔で配下の全 `.md-slide-tool/reopen-request.json` と `reopen-prompt.json` を探す。直下に `.md-slide-tool` があるデッキフォルダを渡した場合は、そのデッキだけを見る互換モードになる。同一 state-file と request ID は処理中・処理済み集合で重複実行しない。依頼時刻から120秒以上経過していれば削除して無視し、対象 PPTX の `~$<ファイル名>` があれば開かず依頼を消費する。`autoOpen: true` は即時に開き、それ以外は Windows PowerShell の `WScript.Shell.Popup` で確認する。No または60秒のタイムアウトでは開かず、依頼を消費する。承認・依頼 JSON の書き込みとこのスクリプトは UTF-8 BOM 付きにする。ダイアログ表示と Microsoft PowerPoint デスクトップでの起動確認は Windows 実機確認に含める。

新しい `slidegen new <name> --type pptx` デッキは、Dev Container 内で supervisor を常駐起動して監視する。既存の VS Code terminal / tmux などでリポジトリルートから実行する。

```bash
python3 scripts/watch_supervisor.py
```

supervisor は2秒間隔で `projects/<name>/<name>_pptx.qmd` だけを走査し、各 deck の `python3 scripts/m3_entry.py watch <qmd> --sync` を一度起動する。自身の管理外でも `/proc` の引数がこの script・QMD・`--sync` に完全一致する watcher がすでにあれば起動しない。deck フォルダが削除された watcher は SIGINT で停止し、タイムアウト時だけ terminate / kill へ進む。予期せず終了した watcher は再起動する。リポジトリ直下や `manual-check*` は走査対象ではない。Ctrl+C で管理下の watcher を停止する。

VS Code 拡張は watcher が `.md-slide-tool/status-events.jsonl` に追記する状態イベントを `md-slide-tool` 疑似端末に時刻・デッキ名・段階バー付きで表示する。各 JSON Lines イベントは `seq`（デッキ単位の連番）、UTC ISO 8601 の `at`、`stage`、`message` の4キーを持つ。watcher 再起動後も既存の最後の正常な `seq` から続ける。追記直前に既存行が1000行を超えていれば、最後の500行を残して追記する。拡張は初回観測時に末尾の `seq` を表示済みとして過去ログを再生せず、その後は1秒間隔の専用ポーリングで表示済み最大 `seq` より大きいイベントだけを読む。構成済みプロジェクト内の QMD 保存時は直ちに一度読み取り、続けて0.5秒間隔で10秒間の高速ポーリングを行う。同じプロジェクトで再保存された場合は高速ポーリングの終了時刻を10秒後へ延長する。ファイル watcher も早期表示のために併用する。壊れた JSON Lines は読み飛ばし、ターミナル表示にはイベントの `at` をローカル時刻へ変換して使う。既存の状態 JSON 形式、他の5秒ポーリング、ステータスバー表示は変えない。拡張の版は `0.2.8`。

## T-423: blocked 時点の確認と Yes 承認による保存・クローズ

Windows PowerShell 5.1 が日本語を正しく読み取れるよう、ホストヘルパーの `.ps1` は UTF-8（BOM つき）で保存すること。BOM がないと Shift-JIS と誤読され、日本語文言で ParserError になる。

QMD 起点の同期 episode が PowerPoint open により blocked になった時点で `.md-slide-tool/reopen-prompt.json` を原子的に作成し、`sync_reopen_prompt_requested` を一度出す。pause 中、PPTX 起点、競合では作成しない。episode の状態変化、pause、または同期開始時に、その episode が作った prompt が残っていれば削除する。書き込み失敗は `sync_reopen_prompt_failed` の警告を出して同期を継続する。

ホスト側ヘルパーは prompt の形式と120秒期限、`~$<PPTXファイル名>` を確認し、期限切れ・形式不正・ロック解消済みならダイアログなしで消費する。その他の場合は「'<pptxFileName>' は PowerPoint で開かれています。PowerPoint を保存して閉じ、QMD の変更を反映して開き直しますか？」をタイトル `PowerPoint`、60秒タイムアウト、種別36（Yes/No＋Question）で表示する。Yes の場合だけ COM で対象 presentation を `Save()` して `Close()` し、成功後に `.md-slide-tool/reopen-approved.json`（`pptxFileName`、`promptRequestId`、UTC の `approvedAt`）を記録する。COM 接続・対象特定・保存・終了のいずれかに失敗した場合や No / タイムアウトの場合は承認ファイルを作らず prompt を消費し、従来の手動クローズ後フローへ戻る。

T-423 の Yes は、一連の QMD 同期と再オープンへの明示的な許可である。PowerPoint を保存・終了した後、watcher は通常の同期経路で render し、T-422 の `reopen-request.json` を作る。ヘルパーは対応する PPTX 名と300秒以内の承認を確認できた場合に限って、二度目の確認なしで開き、request と approval の両方を消費する。承認がない・名前が異なる場合は T-422 の確認を表示し、承認ファイルはループごとに期限切れを掃除する。PowerPoint 側にも編集があれば保存によって両側変更となり、既存の競合検出で同期を停止する。

**方針改訂**：開いている PPTX は、本人の明示的な Yes がある場合に限り、保存して閉じてよい。無言で PowerPoint を操作しない原則は維持する。ダイアログ表示と COM による保存・終了は Windows 実機で確認する。

## T-424: VS Code QMD open / dirty gate と PPTX import 承認

同期 watcher と最小の VS Code Workspace 拡張は、プロジェクトの `.md-slide-tool/` 内の JSON ファイルで状態を交換する。VS Code 拡張は開いている `.qmd` ごとに親プロジェクトを追い、開閉・編集・保存のたびと5秒間隔で状態を原子的に更新する。

| ファイル | 書き手 | 内容・有効期限 |
| --- | --- | --- |
| `vscode-state.json` | VS Code 拡張 | `{ "documents": [{ "relativePath", "isDirty", "updatedAt" }] }`。`relativePath` はプロジェクトディレクトリ相対の `/` 区切り。watcher はパスが対象 QMD と一致し、時刻が15秒以内の状態だけを使う。 |
| `import-prompt.json` | watcher | `{ "pptxFileName", "requestId", "requestedAt" }`。PPTX 変更 episode につき一度だけ発行する。 |
| `import-approved.json` | VS Code 拡張 | `{ "pptxFileName", "promptRequestId", "approvedAt" }`。一致する request ID と300秒以内の承認だけを受理する。 |
| `sync-state.json` | watcher | `{ "judgment", "updatedAt" }`。判定が変わったときに更新し、拡張のステータスバーが `md-slide: <judgment>` と表示する。 |

新鮮な VS Code 状態で QMD が dirty の間は、watcher はその文書の render と import を保留し、`sync_blocked` / `reason: "qmd_dirty"` を episode ごとに一度出す。dirty が解消すると既存の同期判定へ戻る。新鮮な状態がない・古い場合は従来の自動同期を保つ。PPTX 側のみ変更かつ QMD が VS Code で開かれている場合、拡張は「'<ファイル名>' は PowerPoint 側で変更されています。QMD を保存して、変更を取り込みますか？」を「取り込む」「後で」で確認する。表示時に prompt を消費し、「取り込む」場合は dirty な QMD を先に保存してから相関した承認ファイルを書く。拒否・閉じる場合は承認しない。pause 中は prompt を出さず、エピソード解消時に残った prompt を掃除する。prompt 書き込み失敗は `sync_import_prompt_failed` として通知し、その episode の自動 import へフォールバックしない。

### ローカルインストール

拡張は Marketplace に公開せず、VSIX をローカル配布する。ホスト側 VS Code に手動で入れる場合は、リポジトリのルートから次を実行する。

```sh
cd extensions/vscode
npm install
npm run check
npx @vscode/vsce package
code --install-extension md-slide-sync-0.2.5.vsix
```

生成した `extensions/vscode/md-slide-sync-0.2.5.vsix` がある場合、Dev Container セットアップも `code --install-extension` を試す。インストール失敗は警告を出すが、セットアップは継続する。VS Code の確認ダイアログ、QMD 保存、ステータスバーの実挙動は Windows 実機で確認する。

## 両側変更時の扱い

両側に変更が確認された場合、M4 は競合として同期を停止し、どちらかを自動で上書きしない。競合の記録と状態表示を行い、M5 の差分確認・解決へ引き渡す。比較の対象は M3 が扱える要素に限る方針とし、未対応要素は保留する。Diff の具体的な範囲は未確定事項である。

M4 は Semantic Diff の表示や勝者選択を実装しない。解決 UI、Semantic Diff、利用者による採用側の選択は M5 の範囲とする。

## 再利用する既存資産

- **M2 stable IDs**：スライドと要素の同一性を QMD / PPTX 間で対応付ける。
- **M3 import**：managed PPTX から、M3 がサポートする内容を QMD / assets へ取り込む。
- **M3 transaction / recovery**：QMD、PPTX、assets 等の複数ファイル更新を保護し、異常終了後の回復に利用する。
- **既存 render 経路**：QMD から PPTX を再生成する。

M4 の同期状態・監視・オーケストレーションは Docker / Dev Container 側を中心に設計する。M3 が現時点で扱えない PPTX 要素の import や永続化は M4 の保証対象にしない。

## DOCX 等の既存機能への非干渉

M4 の変更範囲は同期設計に必要な範囲に限定する。`slidegen render` の既存動作、M1〜M3 の機能、および DOCX の正式機能を維持する。DOCX など他形式の生成経路へ M4 の監視・同期前提を持ち込まない。回帰確認は `.ai/TEST_PLAN.md` に定める。

## 対象外

- エディタ統合による destination freeze、QMD の自動 close / reopen、dirty-state 検出。T-423 は本人の明示的な Yes がある場合に限る PowerPoint の保存・終了を例外として追加する。無言で PowerPoint を操作しない原則は維持する。
- QMD と PPTX の内容をフィールド単位で自動マージすること。
- Semantic Diff と勝者選択、競合解決 UI（M5）。
- keystroke-level の live sync、差分ビルド最適化。
- M3 が扱えない PPTX 要素の同期保証。
- テキストボックスを第一級の永続対象にする方式、およびそれに必要な QMD 拡張。現行のテキストモデル（QMD の構造からプレースホルダへ生成）を維持し、同期成立後の後続マイルストーンで検討する。
- v2 の versioned disposable preview を必須経路にすること。
- DOCX など既存機能の変更。

## 実機で確認済みの事実と未検証事項

**確認済みの事実（2026-11-06、自己紹介プロジェクト）**：対象 PPTX を PowerPoint で開いたまま render すると、正式 PPTX の保存（commit）時に Permission denied となり、ファイルは置換されなかった。PowerPoint を閉じて再実行すると成功した。

**T-412 で確認済み（2026-12-05、PowerPoint 16.0）**：対象 PPTX が開かれている間はロックファイルが存在し、排他オープンは失敗する。閉じればどちらも解消する。未保存編集の有無（dirty）は COM 照会の `Presentation.Saved` でのみ区別できた。詳細は `docs/M4_T412_OPEN_DIRTY_DETECTION.md`。

**T-413 で確認済み（2026-12-05、PowerPoint 16.0＋Dev Container）**：PowerPoint に未保存編集がある状態で render を実行しても、transaction の commit が Permission denied で失敗し、正式 PPTX は置き換わらず、未保存編集も失われなかった。その後の PowerPoint での保存は正常に完了した。詳細は `docs/M4_T413_UNSAVED_EDIT_PRESERVATION.md`。

**T-414 で確認済み（2026-12-05、PowerPoint 16.0＋Dev Container）**：PPTX 側だけの変更（画像の移動・拡縮）は、実際の PowerPoint 保存を経ても import が成立し、assets.json に正確に取り込まれた。import 後の再ビルドでも配置は保持され、続く QMD 側のテキスト編集＋render でもテキスト反映と配置保持が両立した。詳細は `docs/M4_T414_ROUNDTRIP.md`。チェックポイント比較そのものは未実装（T-415）であり、確認したのはその前提となる手動往復である。

**T-415–T-420 の自動検証**：チェックポイント比較、render/import transaction との更新、watch の QMD → PPTX / PPTX → QMD、競合停止、pause / resume は `npm test` の実レンダー統合テストで確認する。M1–M3 / DOCX 回帰は `tests/m2-render-regression.sh` で確認する。個別実行結果は `.ai/TASKS.md` とタスク完了報告を参照する。

**未検証 gate**：T-424 の自動テスト・VS Code 型チェック・VSIX 化を記録する。Windows VS Code での通知表示、保存、ステータスバー更新は実機確認が必要であり、AC-M4-08 はその確認まで全面 PASS としない。T-412 / T-413 の実機実験結果は PowerPoint の dirty detection や一般保証として扱わない。

## 未確定事項

以下は設計・実機実験で確定するまで未確定とする。

1. PowerPoint の open / dirty 検出の保証範囲の境界。検出手段自体は T-412 で確定した（open はロックファイル＋排他オープン、dirty は同一セッションの COM 照会）。残る未確定は、COM に届かない環境での扱いと、ホスト側の状態通知コンポーネントの具体設計。
2. 置換（publish）時のロールバックの方法と範囲。
3. **T-415 で決定・実装済み**：同期チェックポイントの保持項目、保存場所、形式、M3 transaction 内のcommit境界。詳細は「チェックポイントと比較」を参照。
4. Diff の範囲（M3 が扱える要素の具体的な線引き）。
5. VS Code 拡張が状態ファイルを更新できない場合（停止・切断等）の扱い。T-424 は15秒より古い状態を open とみなさず、従来の自動同期経路に戻す。

## T-427: 開いた PPTX から snapshot 経由で取り込む

開いている PPTX の**読み取り**は許可する。ロックファイルがある場合も、保存済みの PPTX を `.md-slide-tool/` 配下の一時作業領域へコピーし、その snapshot を検査してから import する。開いている PPTX の**上書き**は従来どおり禁止する。これにより、T-418 の「open 中は PPTX → QMD import を停止する」動作は置き換わる。

対象は `watch --sync` の逆方向（`pptx_changed`）だけ。QMD → PPTX の render は対象外であり、open 中は引き続き `pptx_open` で止める。ロックがない場合の既存 import → render は変更しない。

コピー前後に元 PPTX のサイズと更新時刻を読み、両方が変化していないことを確認する。snapshot 自体も ZIP として開け、python-pptx で Presentation を読み込めることを確認する。コピー中の保存や破損によりいずれかの検査が失敗した回は、prompt・import・checkpoint 更新をせず、同じ fingerprint の失敗として抑止せずに次の poll で再試行する。

QMD と PPTX の両方がチェックポイントから変わって `conflict` の場合は既存どおり停止し、事前 import や静かな checkpoint 前進を行わない。`pptx_changed` では、snapshot に対する import を一時領域で試し、候補 QMD と assets JSON、および候補で参照する画像データを現在のものと比較する。QMD が checkpoint と一致し、候補 QMD/assets/画像データも現在と同じなら、PowerPoint の byte-only resave と判定する。prompt / import をせず、PPTX fingerprint だけ snapshot の値へ進めて `sync_checkpoint_advanced` を出す。

候補内容が変わる場合は T-424 の VS Code prompt または既存の自動 import 経路へ進み、実際の import 入力にも snapshot を使う。未承認なら QMD、assets、checkpoint は変更しない。次回保存では最新 snapshot から再判定する。pause 中は prompt を出さず、QMD open-dirty gate も従来どおり import 前に適用する。

承認後も PPTX lock が残る間は再 render しない。import transaction で QMD、assets、import に必要な metadata と checkpoint を更新し、checkpoint の PPTX fingerprint には snapshot（現在ディスク上の PPTX）の値を記録して `in_sync` にする。PPTX は読み取り元のまま保つ。PowerPoint を閉じた後は、次の通常フローで従来どおり render する。


## M5a: 内容指紋による競合の再判定

M5a は byte fingerprint が `conflict` を返した場合だけ、T-427 の内容比較を用いて判定をやり直す。チェックポイントには `contentHash` と `frontMatterHash` を記録する。`contentHash` は QMD の Pandoc AST 正規化表現、assets の正規化表現、QMD から参照する画像ファイルのバイトハッシュ、および front matter の SHA-256 を組み合わせた指紋である。`frontMatterHash` は front matter のバイト列の SHA-256 だけを保存し、front matter の文字列自体は保存しない。PPTX 試行取り込みでは front matter を生成できないため、PPTX 側の内容指紋にはチェックポイントの `frontMatterHash` を使う。これにより、front matter だけを変えた QMD 編集は QMD 側の変更として検出しつつ、PPTX byte-only save を誤って別内容と判定しない。render、import、snapshot checkpoint advance の各成功経路は、同じ候補状態の QMD/assets/参照画像から両ハッシュを計算し、document lock 内で対象状態の一致を再確認してから checkpoint を置き換える。AST や front matter の JSON／文字列自体はチェックポイントへ保存しない。

| 現在の PPTX 内容 | 現在の QMD 内容 | 判定と動作 |
|---|---|---|
| checkpoint と同じ | checkpoint と異なる | `qmd_changed`。通常の QMD → PPTX フローへ進む（PPTX open 時の既存 block を維持） |
| checkpoint と異なる | checkpoint と同じ | `pptx_changed`。通常の PPTX → QMD フローへ進む（VS Code 承認、dirty、pause の既存ゲートを維持） |
| checkpoint と異なる | checkpoint と異なるが、両側が互いに同じ | すでに内容が揃っているため、現ファイル群の byte fingerprint と contentHash で checkpoint を進めて `in_sync` にする。import/render は行わない |
| checkpoint と異なる | checkpoint と異なり、両側も異なる | 本物の `conflict`。自動書き込みを行わず停止 |

どちらかの内容指紋が計算できない場合も再判定しないで従来の競合扱いとする。古いチェックポイントに `contentHash` または `frontMatterHash` が存在しない場合は安全のため再判定せず、その checkpoint を移行目的で書き換えない。再判定に使う PPTX 試行取り込みは T-427 の一時 snapshot／一時領域で行い、実 QMD、assets、PPTX を変更しない。

競合から `qmd_changed`、`pptx_changed`、または `in_sync` に再分類できた場合は `sync_conflict_resolved` を出し、結果の judgment を含める。再分類後の処理は対応する既存フローに合流する。本物の競合、旧 checkpoint、比較失敗は従来の `sync_conflict` を出す。M5a は差分 UI、勝者選択、競合解決画面を追加しない。

## M5b: 本物の競合の差分表示と解決

M5a の再判定後も `conflict` のまま残った場合、watcher は既存 QMD と PPTX の試行取り込み結果を `slide-id` で対応づけ、`.md-slide-tool/conflict.json` に差分を保存する。1つの安定した競合 episode につき一度だけ作り、同一の差分で watcher が再起動した場合は既存の `conflictId` を保つ。

```json
{
  "conflictId": "<uuid>",
  "detectedAt": "<ISO 8601 UTC>",
  "slides": [
    {
      "slideId": "slide-<uuid>",
      "heading": "QMD 側の見出し（なければ PPTX 側）",
      "qmdText": ["QMD側の行"],
      "pptxText": ["PPTX側の行"],
      "mergedText": "## 見出し\n結合案",
      "kind": "text"
    }
  ]
}
```

`qmdText` / `pptxText` は見出し行と本文行の配列で、片側にだけあるスライドはもう一方を空配列にする。`mergedText` はベースラインを祖先とする行単位の3方向マージ案である。片側だけの変更と同一変更は採用し、同じ位置に異なる行を挿入しただけなら QMD 側、PPTX 側の順に並べる。それ以外の重複変更には `<<<<<<< QMD` / `=======` / `>>>>>>> PPTX` を置き、利用者が編集欄で解決してから適用する。見出しも通常の行としてマージする。ベースラインまたは対象スライドがない場合は QMD 行を案として使う。画像は slide-id / element-id ごとの画像バイトハッシュで比較し、画像自体は保存・表示せず `kind: "image"` またはテキストと画像の両方が異なる `kind: "both"` で示す。安全な試行取り込みに失敗して比較元が得られない場合も競合を記録し、`slides: []` として選択 UI を無効にする。

3方向マージの祖先は `.md-slide-tool/checkpoints/<document-id>.baseline.qmd` に同期済み QMD のバイト列そのままで保存する。render、import、競合解決適用、snapshot / content checkpoint 前進で checkpoint と同じ transaction 境界に保存する。既存の checkpoint JSON 形式は変えない。

VS Code 拡張は既存の5秒ポーリングで conflict.json を読み、`conflictId` ごとに一度だけ「差分を見る」「後で」を通知する。「差分を見る」では QMD 側を先に表示し、競合したスライドごとに QMD / PPTX の採用を選ぶ。選択の初期値は QMD。パネルを閉じるだけではファイルを書かない。

「結合する」を選ぶと編集欄に `mergedText` が入り、編集できる。`<<<<<<<` で始まる行または `>>>>>>>` で始まる行が残る間は適用できず、理由を表示する。「解決を適用」を押した場合だけ、拡張は `.md-slide-tool/conflict-resolution.json` を原子的に作る。

```json
{
  "conflictId": "<上記と同じUUID>",
  "resolvedAt": "<ISO 8601 UTC>",
  "choices": {
    "slide-<uuid>": "qmd",
    "slide-<uuid>": "pptx",
    "slide-<uuid>": "merged"
  },
  "mergedTexts": { "slide-<uuid>": "## 見出し\n編集済み結合本文" }
}
```

`mergedTexts` のキー集合は `choices` で `merged` を選んだ slide-id 集合と一致し、値は文字列で unresolved marker 行を含まない。古い形式の解決ファイルは merged 選択がなければ引き続き有効。`merged` のスライド本文は入力された文字列を使い、画像・assets は `qmd` 選択と同じ扱いにする。

watcher は現在の `conflictId` と一致する選択だけを受け入れる。選んだ側の QMD セクションと assets / 参照画像を組み立て、M3 の回復可能 transaction 内で QMD、assets、checkpoint、pending-render marker、競合ファイルを更新する。適用前の読み取り・検証・transaction が失敗した場合は同期ファイルと checkpoint を変えず、`sync_failed`（`phase: "conflict_resolution"`）を出して競合を残す。適用できたら `sync_conflict_resolved` を出す。

VS Code 拡張は Apply の成功後、該当 QMD の既存 editor refresh を開始する。watcher によるディスク更新後、エディタが clean でディスクと内容が異なる場合だけ既存の revert 経路で再読み込みする。再度 dirty になった場合は再読み込みを中止し、古い buffer で解決結果を上書きしない。

PPTX が閉じていれば watcher は pending-render 経由で再 render する。PPTX が開いていれば開いたファイルを上書きせず、解決済み QMD と checkpoint だけを更新する。`pending-render/<document-id>` は watcher が `in_sync` を維持するため、M5a の内容再判定で競合へ戻らない。PPTX の lock が消えた後に既存 T-427 の遅延 render が一度動き、PowerPoint 側へ反映する。

競合解決を適用した時点で PPTX が開いており、`render_deferred` となった場合は、既存の `.md-slide-tool/reopen-prompt.json` を使って保存・終了を尋ねる。prompt には `reason: "conflict_resolved"` を記録し、通常の QMD 変更 prompt と区別する。helper は競合解決結果を伝える文面を表示し、前面化フラグ 4132 を保つ。Yes の場合は既存の COM 保存・終了と承認記録を使う。watcher は lock 解除後、pending render の前に通常の fingerprint／judgment と QMD dirty gate を再評価する。まだ承認済みの解決状態である場合だけ render し、成功後に既存 `reopen-request.json` を発行する。保存で追加の PowerPoint 編集が書き出されて `in_sync` でなくなった場合は pending render を実行せず、通常の import approval／競合判定へ戻す。No の場合は何も変更せず、後から手動で閉じたとき既存 watcher が再判定・反映する。

lock がユーザー回答前に解けた場合は、次の watcher 評価で競合解決由来の prompt を取り消す。prompt は既存ヘルパーの有効期限 120 秒にも従う。自動テストは prompt の一度だけの発行、lock 解除時の取消、Yes 承認後の遅延 render と再オープン要求、および追加保存時に通常判定へ戻る動作を確認する。実際の Windows PowerPoint COM とダイアログ操作は実機確認の対象とする。

## M5b dirty-QMD buffer-diff acceptance checks

1. `sync-state.json` reports a stable `blockedReason: qmd_dirty` and PPTX fingerprint while the QMD is dirty.
2. The extension prompts only once per blocked fingerprint; Later suppresses repeats until the QMD is saved or the fingerprint changes.
3. A buffer capture is bound to the authorized PPTX fingerprint; stale captures are discarded and cannot produce a diff.
4. Buffer-diff generation uses captured unsaved text as its QMD side and the trial-import result as its PPTX side.
5. Buffer Apply uses WorkspaceEdit, leaves the editor dirty, and writes a receipt without writing the QMD file.
6. Receipt consumption waits until QMD is clean/saved and requires matching diff ID, PPTX fingerprint, and exact saved slide text.
7. Post-Apply edits and changed PPTX fingerprints invalidate the matching choice; image/mixed rows remain unresolved conflicts.
8. PPTX choice advances the checkpoint only after complete content and asset equality; dirty state never writes QMD or advances a checkpoint.

Required evidence: watcher integration tests for blocked-state stability and buffer-diff generation; unit tests for exact capture schema, prompt dedupe, WorkspaceEdit text composition, saved receipt consumption, post-edit invalidation, changed-fingerprint invalidation, and image/mixed-row preservation. Run the full suite with Pandoc present and absent; do not count skipped sync-render integration tests as passing.
## M5b buffer-diff record schema and editor application

`vscode-buffer.json` is `{relativePath, text, updatedAt, pptxFingerprint}`. The fingerprint binds the captured text to the specific dirty-QMD prompt; the watcher discards a capture whose fingerprint does not match the current blocked PPTX.

`buffer-diff.json` keeps the required conflict-shaped `slides` array (`slideId`, `heading`, `qmdText`, `pptxText`, `kind`) plus only `diffId`, `detectedAt`, `relativePath`, `bufferUpdatedAt`, `bufferHash`, and `pptxFingerprint`. It does not persist another full copy of QMD/PPTX section maps or their prefixes. The extension verifies `bufferHash`, locates section ranges by their stable `slide-id` in the live buffer, and builds one WorkspaceEdit from only the selected slide text. Front matter and untouched slide sections come directly from the verified live buffer.

When the watcher observes a stable PPTX fingerprint different from a saved buffer-diff episode, it deletes that episode. The decision cannot become active again if PPTX bytes later return to the earlier fingerprint. A PPTX choice advances the checkpoint only after a full candidate import comparison of QMD content, assets, and referenced image bytes.

## M5c: QMD段落改行を使った試行 import 候補の整形（Issue #110）

すべての試行 import 候補は `preflight_snapshot_import` を通る。通常 import、競合の `pptxText` と PPTX 選択、#109 の結合案に使う PPTX 本文、buffer-diff の候補を組み立てる共通地点で、返却前に現在の QMD と候補 QMD を整形する。スライドは既存の `slide-id` で対応付け、見出しと front matter は変更しない。片側だけにあるスライドはそのままにする。

整形対象はスライド本文の通常段落行だけ。候補の1行を、QMD側の同一スライド内にある未使用の連続した本文行（2行以上）を半角スペースで連結した値と比較する。比較基準は M5a と同じ Pandoc AST 正規化で、段落の `SoftBreak` と `Space` を同一視する。Pandoc が使えない場合も、既存比較ヘルパーの安全な完全一致 fallback を保つ。候補行ごとに QMD を先頭から探索し、最長一致を採用する。同じ長さなら先に現れる QMD 行列を採り、一度採用した QMD 行は再利用しない。

空行、見出し、リスト項目、コードフェンスと内部、画像またはリンクだけの行は連結範囲を区切る。末尾2スペースまたはバックスラッシュによるハード改行も対象外で、内容差として扱う。内容が異なる候補行は PPTX 側のまま残る。整形後に QMD と完全一致した候補は、既存の内容再チェックにより `in_sync` へ収束させる。特別な収束処理は追加しない。

必須検証は、2行復元、変更行の維持、構造境界とハード改行、複数段落、貪欲な最長一致と非再利用、および slide-id 対応を含む formatter 単体テストとする。実レンダー統合では PPTX 選択の競合解決と通常 import を通し、同じ段落の改行を QMD から保ちながら編集行は PPTX の内容にする。#100 の改行だけの差による非競合、#109 の結合、buffer-diff、render / docx 回帰を維持する。Pandoc あり・なしの全 `npm test` 結果を個別に記録し、skip があれば理由と件数を示す。
