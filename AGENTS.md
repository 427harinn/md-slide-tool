# AGENTS.md

## スライド制作タスク

スライド制作・更新タスクでは、開発タスクの実行順ではなく、MCPの `get_creation_guide` と [`docs/AI_DECK_WORKFLOW.md`](docs/AI_DECK_WORKFLOW.md) 冒頭の制作手順に従ってください。ラフや決定済みの構図がない場合は、制作側がデザイン担当として各ページの構図を決めます。

このリポジトリで作業する Codex は、作業開始前に以下を確認してください。

1. `.ai/PROJECT_RULES.md`
2. `.ai/PROJECT_CONTEXT.md`
3. `.ai/MILESTONE.md`
4. `.ai/TASKS.md`
5. `docs/ROADMAP.md`
6. `.ai/REVIEW_CHECKLIST.md`
7. `.ai/AGENT_WORKFLOW.md`
8. `.ai/ACCEPTANCE_CRITERIA.md`
9. `.ai/TEST_PLAN.md`
10. `.ai/HUMAN_GATES.md`

問題発生時は `.ai/DEBUG_SCENARIOS.md` を確認してください。

## Subagent / Gate 運用

- 実際のsubagent機能が利用できる場合、Root / Lead Codex は `.ai/AGENT_WORKFLOW.md` に従って実装・テスト・レビューを独立したAgentへ委譲する。
- ユーザーに複数チャットや複数Agentを手動で作らせない。
- 実装前にAcceptance CriteriaとTest Planを確認する。
- Gateは `PASS / FAIL / UNVERIFIED / HUMAN_REQUIRED` を明確に区別する。
- HUMAN_REQUIRED項目は、AI側で可能な確認を終えた後にまとめてユーザーへ報告する。
- FAILまたはUNVERIFIEDの必須Gateが残る状態で「完了」と報告しない。

## 基本ルール

- `.ai/TASKS.md` を上から順番に実行する。
- 変更は現在のマイルストーンに必要な範囲へ限定する。
- 停止条件に該当しない限り、小タスクごとの承認を求めず進める。
- 各タスク後に関連テストと簡易セルフレビューを行う。
- 不明点や未確認事項を推測で仕様として確定しない。
- 既存の正式機能を「整理のため」という理由だけで削除しない。
- 過去の実験コードは現在の方針に不要なら Git 履歴へ任せ、production tree に残さない。

## 現在の重要な設計判断

- Docker / Dev Container を変換・同期ロジックの中心にする。
- VS Code / PowerPoint は UI と最小限の状態通知に留める。
- QMD と PPTX は差分同期せず、保存された側からもう一方を再生成する方針。
- 文字情報を中間 JSON に永続化しない。
- 将来永続化する JSON は主に画像レイアウト情報を対象とする。
- docx は現在利用中の正式機能であり、削除・縮小しない。
- PowerPoint 系が安定した後、PPTX/QMD を利用した Word 変換機能も検討する。

## MCP でのデッキ制作手順

- MCPの制作手順は [`docs/AI_DECK_WORKFLOW.md`](docs/AI_DECK_WORKFLOW.md)、一般的なデザイン方針は [`docs/SLIDE_DESIGN_GUIDE.md`](docs/SLIDE_DESIGN_GUIDE.md) に従う。MCP API・プログラム経由だけで制作し、computer-use / GUIでPowerPointを直接操作しない。
- QMDを書く前に `get_creation_guide` → `templates_list` → `template_info` の順で取得し、`sample_deck_path` があれば見本デッキも確認する。使用するカード塗り・枠線色と太さ・角の処理・矢印・区切り線・色と文字の役割を先に素材一覧へ固定する。原則としてテンプレート材料から選び、QMD要素へ値を明示する。材料に必要な役割が無い場合だけ不足分を追加し、既存材料の色の役割・線幅・角の処理・文字の扱いに寄せる。逸脱は目的を名指しし必要範囲に限定する。
- 新規デッキ作成時だけ `deck_render` を使い、全内容を含むQMDを `generation_mode='freeform'` で作成して `deck_id` を得る。同じ資料の更新は同じ `deck_id` に `deck_update` でQMDを書き込み、再生成する。修正のたびに別デッキを作らない。
- 既定では、デザインする資料に通常QMDの箇条書き・表形式だけを使わず、`slide-elements` の図形、カード、画像要素で自由配置する。依頼者がリストや表を明示した場合は、その構造を保つ。ノートは依頼者が指定した範囲に書き、指定がなければ各スライドに `.notes` を書く。
- 画像を使う場合は、初回QMDに予定ファイル名を `src` とするimage要素を含める。`deck_render` で `deck_id` を得た後に `deck_upload_image` でPNGを登録し、同じ `deck_id` の `deck_update` に完全なQMDを渡して再生成する。初回の画像未登録警告は中間状態として扱う。
- 完了報告の前に `deck_get_qmd` と `deck_preview` で保存内容と全ページの見た目を確認する。`presenter_notes.slides` のノート有無が依頼者の指定範囲と一致することを確認し、全ページにノートを付ける場合（指定がない場合の既定を含む）は `presenter_notes.complete` が `true` であることも確認する。器・仮スライド、指定されたノートの欠落、未確認プレビューが残る場合は完了としない。
- 別確認者は監査開始時に自分で `template_info`、見本デッキ、`get_creation_guide` の返却、およびデザインガイドと制作手順を参照し、作成者の自己申告に依存せず、保存QMDと全ページプレビューを材料・ルールに照合する。問題はページ番号・要素・根拠・実際の状態・修正方法を示し、同じ `deck_id` で修正後に全ページを再監査する。
- MCP tool description を変更した後は、利用側でMCP接続を更新または再接続し、ツール一覧を取り直すよう案内する。

## レビュー時に特に確認すること

- `slidegen render` の既存動作を壊していないか。
- docx の正式機能を壊していないか。
- Docker/Core にあるべきロジックが VS Code / PowerPoint 側へ漏れていないか。
- マイルストーン外の将来機能を先回り実装していないか。
- 削除したコードに現在利用中の経路が含まれていないか。
- tests / CI で機械的に確認できる事項を AI review だけに任せていないか。

Codex Code Review を使う場合、このセクションを repository-specific review rules として利用してください。

指示が矛盾する場合は、より新しく、現在のマイルストーンに具体的な指示を優先してください。
