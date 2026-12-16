# REVIEW_CHECKLIST

## AI deck material and visual audit

- 制作工程と完了条件は [AI_DECK_WORKFLOW.md](../docs/AI_DECK_WORKFLOW.md)、独立視覚監査は [SLIDE_DESIGN_GUIDE.md](../docs/SLIDE_DESIGN_GUIDE.md#final-visual-review) に照合する。

## 共通

- `MILESTONE.md`の目的と確定仕様を満たしているか。
- `TASKS.md`の各完了条件を満たしているか。
- 依頼範囲外の機能追加やリファクタリングがないか。
- 不要な依存関係や設定変更がないか。
- 既存CLI、テンプレート、レンダリング処理を壊していないか。
- 正常系と必要な異常系を確認しているか。
- エラーメッセージが利用者に理解できるか。
- 一時ファイルや生成物が適切に管理されているか。
- WindowsとmacOSのパスやプロセス実行差異を考慮しているか。
- READMEやヘルプ表示が実装と一致しているか。
- 秘密情報がコード、ログ、画像へ含まれていないか。

## CLI変更時

- `slidegen --help`の表示が実装と一致しているか。
- 引数不足、不正なパス、不正なファイル形式を適切に扱うか。
- 終了コードが成功と失敗で適切に分かれているか。
- `slidegen new`の既存ファイル保護を壊していないか。
- `slidegen render`の既存動作を壊していないか。

## レンダリング処理変更時

- QMD前処理、Quartoレンダリング、PPTX後処理の順序を壊していないか。
- 一時QMD、画像配置JSON、中間PPTXを適切に処理しているか。
- 処理成功時と失敗時の後始末を確認したか。
- Quarto、Python、Node.jsなどの外部依存を明記したか。
- ファイル名やパスに空白や日本語がある場合を考慮したか。

## VS Code拡張・GUI変更時

- コマンドが正しく登録されているか。
- 対象ファイルやワークスペースがない場合を適切に扱うか。
- Webviewの初期状態、処理中、成功、エラーを確認したか。
- Webviewから任意のローカルファイルへアクセスできない構成か。
- Content Security Policyを設定しているか。
- HTMLへ埋め込む文字列を適切にエスケープしているか。
- Webview破棄時にプロセスやリソースを解放するか。
- 更新操作で古いプレビューが混在しないか。
- スライドの表示順が正しいか。
- 読み込み完了後のスクリーンショットがあるか。
- 必要な操作結果をassertionで確認しているか。

## テスト・CI

- 変更に対応するテストを追加または更新したか。
- `python3 -m unittest tests/test_postprocess_place.py`が成功するか。
- `bash scripts/smoke-test.sh`が成功するか。
- 新しい検証コマンドを追加した場合、READMEまたは`PROJECT_CONTEXT.md`へ反映したか。
- ローカルで実行できない検証を未実行のまま成功と報告していないか。

## PR最終確認

- PRの目的が1つの機能群に収まっているか。
- 変更ファイル一覧が目的と一致するか。
- 完了条件ごとの結果がPR本文に記載されているか。
- テスト結果とGUI確認結果が記載されているか。
- 未解決事項と既知の制限が記載されているか。

## Freeform template material and design hierarchy follow-up (2026-12-16)

- Inspect `template_info` materials and the sample deck, choose relevant forms and colors, state them in QMD, and give any departure a clear purpose.
- Verify bold hierarchy, role-based alignment, meaningful composition, and template material choices on every page.
- [ ] **Typography hierarchy:** Are main points and supporting details distinguished by size/weight, with headings, key numbers, or keywords bold where emphasis is needed?
- [ ] **Role-based alignment:** Is alignment chosen for each element's role and length, rather than using left alignment everywhere?
- [ ] **Meaningful composition:** Does each region communicate a role such as main point, context, flow, or comparison, with area and scale reflecting importance and information amount?
- [ ] **Template materials:** Do freeform shapes use forms and colors chosen from `template_info` and the sample deck, with a clear purpose for departures?
