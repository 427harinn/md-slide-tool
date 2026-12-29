# PPTX image placement

## 現在の契約

このページは `slidegen render` が作る PPTX の QMD と assets の現行仕様を説明します。画像を置く場所は、QMD の slot ブロックで指定します。

```qmd
## 市場の変化

::: {.slot name="market-chart" description="市場規模の推移を示すグラフ"}
:::
```

`name` は slot を識別する名前、`description` は slot の用途を示す説明です。slot の位置や大きさは QMD の他の要素との関係から生成処理が決めます。空の slot は画像枠として扱われます。

## Markdown 画像行

単独行の Markdown 画像（例: `![市場規模](img/market.png)`）は、現行の render では未対応です。前処理は行を一時 render 用 QMD から除き、MCP の生成結果に警告を含めます。元の QMD から画像行を削除することはありません。画像を表示するには画像行を slot として書き直し、AI に QMD を再生成してもらってください。

## assets ファイル

成功した render は QMD と同じ場所に `<qmd-stem>.assets.json` を保存します。現行形式は `schemaVersion` 2 で、`elements` は空配列です。

```json
{
  "schemaVersion": 2,
  "documentId": "…",
  "slideSize": {
    "width": 12192000,
    "height": 6858000,
    "unit": "emu"
  },
  "elements": []
}
```

このファイルには stable document ID とスライド寸法を記録します。画像の配置・crop 情報は保存しません。過去の assets に画像 layout 情報があっても、後処理はそれを読み込まず、出力は空の `elements` にします。

## 困ったとき

| 状況 | 確認すること |
| --- | --- |
| QMD に画像行があるのに PPTX に画像がない | 単独行 Markdown 画像は未対応です。render の警告を確認し、slot ブロックに直して AI に再生成を依頼します。 |
| slot が見つからない、または警告が出る | ブロックの綴りと閉じ `:::` を確認し、slot に名前と説明を付けて再生成します。 |
| 古い layout が再利用されると思った | 現行 assets は `schemaVersion: 2` で `elements` が空です。layout は永続化・再利用されません。 |

MCP デッキの画像 slot への画像投入は、[AI deck workflow](AI_DECK_WORKFLOW.md) と MCP ツール説明に従ってください。これは QMD の slot 記述とは別に、デッキの slot 名を指定して画像を埋め込む操作です。
