# 内容とデザインの分離試作

この試作では、QMD に文章と意味上の見出し・強調を置き、配置・図形・色・文字設定を隣接する `deck.design.yaml` に置きます。入力の選択は `scripts/separated_content_design.py` を直接実行した場合だけ有効です。既存の `slidegen render`、freeform-v1、legacy、MCP の生成契約は変更しません。

## 入力と合成

- QMD は `## タイトル {slide-id="..."}`、`::: {#block-id}` ブロック、標準 Markdown の `###` と `**...**` を使います。
- デザイン YAML は同じ `slide_id` とブロック ID を持ち、配置と role style を定義します。寸法は cm、左上原点です。
- 合成器は一時的な freeform QMD を組み立て、既存 `scripts/freeform_pptx.py` の `generate()` へ渡します。中間 QMD は保存せず、元のQMDも書き換えません。
- 生成結果は JSON で `status`、出力先、警告を返します。契約違反は `status: incomplete` と位置付きエラーを返し、PPTX生成を止めます。
- 部分行の `**...**` は記号を除去して通常スタイルで描き、警告にスライドIDとブロックIDを含めます。行全体が強調の場合は strong role を使います。

## PowerPoint からの戻し先

- 文言の修正は QMD に戻します。
- 移動・拡大縮小・色の修正はデザイン YAML に戻します。
- 文言とデザインの競合、または未対応の PowerPoint 編集がある場合は警告として報告し、QMD とデザイン YAML の正本を自動で書き換えません。
- PowerPoint 手動編集の取り込みは、この試作では実装しません。

## 1ページ例

`docs/separation-prototype/three-cards.qmd` と `three-cards.design.yaml` に、3カードの分離入力があります。生成例:

```powershell
python scripts/separated_content_design.py `
  --qmd docs/separation-prototype/three-cards.qmd `
  --design docs/separation-prototype/three-cards.design.yaml `
  --output .\three-cards.pptx
```
