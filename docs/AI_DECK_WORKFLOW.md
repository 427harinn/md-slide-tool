# AI向けデッキ制作ガイド

このガイドは、md-slide-tool MCPを使うAIが資料の器だけを作る、別々のデッキへ内容を分散する、発表者ノートを落とす、またはGUIで書き出すといった誤った経路を避けるための手順です。

## 固定する制作経路

PowerPointを直接組み立てたり、computer-useでPowerPoint・ファイル選択画面などを操作したりせず、md-slide-tool MCP APIを使います。デッキ生成と更新はQMDを正本にして行います。

1. 制作前に `templates_list` と対象テンプレートの `template_info` を呼び、サイズ、配色、フォント、図形、要素の指定方法を確認します。
2. **新しい資料を始めるときだけ** `deck_render` を一度呼びます。全スライドの完成したQMD本文を渡し、`generation_mode='freeform'` を指定します。この呼び出しがデッキと `deck_id` を作り、PPTXを生成します。空の器だけを作る目的で呼ばないでください。
3. 生成後の修正や追加は、新しいデッキを作らず、取得した同じ `deck_id` に `deck_update` を呼び、完成したQMD本文を書き込みます。`deck_update` が保存と再生成を行います。更新のたびにQMD本文全体を渡し、モードは `freeform` を維持します。
4. 画像を使う場合は `deck_upload_image` でデッキへPNGをアップロードし、返された `src` を `slide-elements` の `image` 要素で参照します。画像をローカルパスや別の添付PPTXから直接差し込みません。
5. 完了前に保存されたQMDと全スライドのプレビューを読み、内容・デザイン・ノートを確認します。問題があれば同じ `deck_id` を `deck_update` で直し、再度確認します。

この順序はMCPの引数に沿っています。`deck_render` が新規デッキの `deck_id` を返し、`deck_update` は既存の `deck_id` を必要とするため、新規作成前に `deck_update` を呼ぶことはできません。資料の内容は最初の `deck_render` からQMDに入れ、以後の編集を `deck_update` に集約してください。

## デザインするスライドの作り方

- デザインを伴うスライドには、通常QMDの見出し以下に箇条書きや表を並べるだけの構成を使いません。通常QMDでは素の箇条書きスライドになります。
- `generation_mode='freeform'` を指定し、各スライド本文は `slide-elements` fenced block の図形・テキスト・矢印・画像要素で配置します。形、位置、幅、高さ、色、文字を要素ごとに指定し、カードや構成図など内容に合ったレイアウトを組みます。
- テンプレートの色とフォントを使い、カードを含む構図は資料の説明に必要な場合だけ使います。全ページを同一のカード構成にせず、内容に合わせて配置を変えます。
- テンプレート材料や要素スキーマは `template_info` と `docs/FREEFORM_MANUAL_IMPORT.md`、`tests/fixtures/freeform/` のQMD例で確認できます。

## 発表者ノート

- すべてのスライドに `::: {.notes}` と `:::` で囲んだ `.notes` ブロックを1つ書きます。ノート本文は発表者が口頭で補う説明にします。
- 生成後は `deck_get_qmd` で保存QMDを読み、各スライドにノートが記述されていることを確認します。
- `deck_preview` を呼び、返るJSONの `presenter_notes.complete` が `true`、`slides_with_notes` と `slide_count` が一致していることを確認します。`presenter_notes.slides` で欠落ページも確認できます。falseまたは枚数不一致なら、同じ `deck_id` に `deck_update` し、再生成後に確認し直します。

記法例:

````markdown
## 施策の流れ {slide-id="slide-123e4567-e89b-42d3-a456-426614174000"}

::: {.notes}
各段階の判断理由と、聞き手に伝える具体例を説明します。
:::

```slide-elements
- id: step-card
  type: shape
  shape: round_rect
  x: 2
  y: 4
  width: 13
  height: 8
  fill: surface
  line_color: outline
  text: "現状を確認"
  font_size: 26
```
````

## 完了前の必須確認

1. `deck_get_qmd` を呼び、意図した全スライド、各スライドの `slide-elements`、全スライド分の `.notes` が保存されたことを確認します。
2. `deck_preview` を呼び、返されたすべてのプレビュー画像をページ順に見ます。文字や図形の欠け・重なり・小さすぎる文字、デザインの単調さ、内容の抜けがあれば修正します。
3. `presenter_notes.complete` が `true` であり、スライド枚数とノート入り枚数が一致することを確認します。
4. QMDやプレビューが器・仮スライドのまま、必要なページが欠けている、ノートがない、またはプレビューを未確認の状態では完了を報告しません。

プレビューとQMDの確認を終えてから、変更内容と未解決点を報告します。PowerPoint GUIを使った書き出し先探しや画面操作は制作工程に含めません。

## MCP説明文を変更したとき

MCPサーバーのツール説明を変更したら、利用側でMCP接続を更新または再接続し、ツール一覧を取り直します。説明文が更新される前の一覧を前提に作業を続けないでください。
