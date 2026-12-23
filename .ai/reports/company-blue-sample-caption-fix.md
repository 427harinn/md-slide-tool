# Company Blue sample caption fix

## verified

- 対象SHA: `36047de` (`main`, PR #100 merge commit)。作業開始時点の作業ツリーには既存の未追跡ファイルがあり、触れていない。
- `mcp/templates/company_blue/sample_template.pptx` の3枚目にある指定4要素だけを更新した。平行四辺形の塗り・形状、水平仕切り棒の色・形状、両キャプションの Noto Sans JP 11pt を維持した。
- アクセントキャプションを指定の2行へ変更し、両キャプションを幅3.00inで指定位置へ配置した。全スライド図形の宣言ボックスとの交差をテストし、重なりがない。
- `template_info` の `contrasting_accent_shape` は固定色なし・必要な区別のみの追加例、`divider_bars` は縦横・幅0.19cmであり、現行の見本と一致するため `mcp/server.py` は変更していない。
- PPTX ZIP内の保存前後差分は `ppt/slides/slide3.xml` のみ。スライド、マスター、レイアウト、その他のパッケージ部品は不変。
- `python -m unittest discover -s tests -p test_mcp_server.py`（`.venv-mcp`）: 88件、86 passed、2 skipped。
- `python -m unittest discover -s tests`（`.venv-mcp`）: 405件、成功、66 skipped。内訳は Quarto/Bash/Pandoc が必要な実レンダー統合テスト64件、Windows のディレクトリsymlink権限による1件、Dev Container `/work` mount が必要な1件。
- 独立差分レビュー: PASS。Blocker なし、Major なし、Minor なし。4要素の仕様一致、既存部品の保持、PPTXの差分範囲を確認。
- `git diff --check`: PASS。
- ai-playbook の INDEX と `rules/development-preferences.md` を確認。自己精査: 問題なし。変更範囲は見本3枚目と対象テストに限定。
- Branch: `codex/company-blue-sample-caption-fix`。3ファイルを同一コミットに記録。

## unmet

- 通常権限では `.git/index.lock` の作成が Windows ACL で拒否された。依頼済みのローカルブランチ作成とコミットに限り ACL の追加許可を得て完了した。
- Quarto/Bash/Pandoc を必要とする実レンダー統合64件と Dev Container 専用1件は、このホスト環境では未実行扱い（skip）。既知 render regression はこの変更の対象外。
- PowerPoint GUIでの目視確認は未実施。PPTXの宣言ボックス検証とパッケージ部品比較はPASS。

## next

- push / PR は親側の手順で行う。
- 必要なら Dev Container で Python 全体テストを再実行し、実レンダー依存テストを確認する。push / PR は親側の手順で行う。
