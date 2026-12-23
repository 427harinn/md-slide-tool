# 「意味のある枠の使い方」ガイド修正

## 作業報告

- Branch: `codex/frame-meaning-guide`
- Commit: `47abef6` (`Clarify meaningful frame guidance`)
- PR: 未作成（push/PR は親側で補完予定）
- 状態: Issue #83 を `status:確認待ち` に更新済み

## 変更内容

- `docs/SLIDE_DESIGN_GUIDE.md`: Decision sequence 3 を Cards, frames, and dividers への参照に整理。関係性を起点に視覚表現を選び、枠を省く場合も所属・読み順・強弱を保つ判断手順と、現物で確認する独立監査項目を追加。Whitespace の記述も再構成前提に統一。
- `docs/AI_DECK_WORKFLOW.md`: §2 の設計記録を視覚表現の根拠まで明記する形に変更。§3 の shape 省略例は機能説明であり推奨構図ではないと明記。§4 で設計記録とプレビュー上の関係を照合する手順を追加。
- `mcp/server.py`: MCP_INSTRUCTIONS を関係性の明確さに沿って枠や他の視覚手掛かりを選ぶ説明に変更。ツール数は12のまま。
- `tests/test_mcp_server.py`: MCP入口文と canonical guide の期待を新しい文面へ追随。

## 検証結果

- PASS — `.venv-mcp\Scripts\python.exe -m unittest tests.test_mcp_server`（88件、2件スキップ）
- PASS — `.venv-mcp\Scripts\python.exe -m unittest discover -s tests`（405件、66件スキップ）
- PASS — `.venv-mcp\Scripts\python.exe -m py_compile mcp/server.py tests/test_mcp_server.py`
- PASS — `git diff --check`
- PASS — 独立差分レビュー、独立アーキテクチャレビュー
- Python 全体テスト中に一時ディレクトリへの status-event 書き込み権限警告が出たが、テストコマンドは終了コード0。

## 未実施事項

- 既知の render regression は文面のみの変更のため実行対象外。main 側でも失敗する既知事象として本変更の結果から切り分け。
- push と PR 作成は未実施。
- 既存の未追跡ファイル群は本作業では変更していない。

## 独立レビュー用差分要約

変更ファイルは `docs/SLIDE_DESIGN_GUIDE.md`、`docs/AI_DECK_WORKFLOW.md`、`mcp/server.py`、`tests/test_mcp_server.py`。詳細は上記の変更内容を参照。
