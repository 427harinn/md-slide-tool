# MILESTONE

## マイルストーン名

M4: Docker Sync Engine（v3）

## 背景

M0〜M3 で QMD → PPTX、stable IDs、画像 layout、managed PPTX → QMD import、recoverable transaction が完了した。M4 v1 の destination freeze 設計は PR #20 で main にマージ済みだが、実装しない。v1 は履歴として保持し、M4 を v3 方針で組み直す。T-401 の実機検証（PR #21）と v2（PR #22）は Close 済み・未マージであり、実験コードは採用しない。

詳細設計は `docs/M4_SYNC_ENGINE.md` を参照する。

## 目的

QMD を Git で管理しつつ、PowerPoint で加えた手動編集を QMD 側へ戻せる保存ベースの往復を成立させる。QMD で文章・構成を作り、ビルドした PPTX に PowerPoint でデザインを加え、その結果を再び QMD / assets に取り込めるようにする。

```text
QMD 保存 → PPTX ビルド
PPTX 保存 → QMD / assets へ import → PPTX 再ビルド
```

## v3 方針

- QMD 保存を起点に PPTX をビルドする。
- 対象 PPTX が PowerPoint で開かれている場合、同期を止め、利用者に保存して閉じるよう案内する。自動で閉じたり上書きしたりしない。
- 前回同期チェックポイントと現在を比較し、PPTX 側の未取込変更があれば保護する。
- PPTX 側だけの変更は import 後に再ビルドする。
- 両側変更は競合として停止し、自動上書きしない。M4 は検出まで、Semantic Diff と勝者選択は M5。
- M2 stable IDs、M3 import / transaction / recovery を再利用する。
- v2 の versioned disposable preview は必須経路に含めない。

## 設計原則

- Docker / Dev Container を監視・変更判定・変換・transaction の中心にする。VS Code / PowerPoint 側は UI と最小限の状態通知を担う。
- QMD と PPTX の内容をフィールド単位で差分同期せず、保存された側から相手側を再生成する。
- 文字情報の中間 JSON は永続化しない。同期チェックポイントは本文を複製しない。
- 現行のテキストモデル（QMD の構造からプレースホルダへ生成）を維持する。
- DOCX 等の既存機能を壊さない。
- 不確かな open / dirty 状態や変更は安全と推測せず、未確定事項と検証課題として扱う。

## 対象外

- destination freeze、同期目的の自動 close / reopen、lease 方式（v1 で検討したが採用しない。履歴は PR #20 と Issue #23）。
- テキストボックスを第一級の対象にする方式や QMD 拡張。同期成立後の後続マイルストーンで検討する。
- Semantic Diff、勝者選択、競合解決 UI（M5）。
- M3 が扱えない PPTX 要素の同期保証。
- v2 versioned disposable preview を必須経路にすること。
- DOCX など既存機能の変更。

## 完了条件

- QMD 保存で自動 render が走る。
- 対象 PPTX が開かれている場合は自動で閉じず、同期が停止して利用者への案内が出る。
- PPTX 保存で import → 再ビルドされる。
- チェックポイント比較により、PPTX 側の未取込編集を QMD 起点の同期で上書きしない。
- 両側変更では競合として停止し、自動上書きしない。
- 自己生成書き込みによる同期ループが起きない。
- crash 後の recovery が M3 transaction と整合する。
- M1〜M3 と DOCX の regression が維持される。

## 未確定事項

1. PowerPoint の open / dirty 検出の保証範囲の境界（手段は T-412 で確定。COM に届かない環境での扱いと、ホスト側の状態通知コンポーネントの具体設計が残る）。
2. 置換（publish）時のロールバックの方法と範囲。
3. 同期チェックポイントの保持項目、保存場所、形式（本文を複製しない原則は維持）。
4. Diff の範囲（M3 が扱える要素の具体的な線引き）。
5. QMD が VS Code 上で open-dirty のときの PPTX → QMD 同期の扱い。

## 状態

設計中：v3 設計整理中。
