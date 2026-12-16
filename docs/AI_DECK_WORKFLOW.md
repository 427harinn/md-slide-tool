# AI向けデッキ制作ガイド

このガイドは、md-slide-tool MCPを使うAIが資料の器だけを作る、別々のデッキへ内容を分散する、指定された発表者ノートを落とす、またはGUIで書き出すといった誤った経路を避けるための手順です。

## 固定する制作経路

PowerPointを直接組み立てたり、computer-useでPowerPoint・ファイル選択画面などを操作したりせず、md-slide-tool MCP APIを使います。デッキ生成と更新はQMDを正本にして行います。

## 制作側が決めるデザインと構図

- デザインラフがない場合は、制作側（Codex）がデザイン担当として、素材にない事実を加えずに各ページの主題・構図・主要要素を決めます。デザイン要件を質問せず、素材と既定ガイドから合理的に判断します。
- `get_creation_guide` → `templates_list` → `template_info` の順に確認した後、QMDを書く前に発表全体の流れと各ページの役割を決めます。各ページの構図、主役、文字の強弱（太字・大きさ）、揃え（中央・左など）、配置の意味も先に決め、その設計に基づいてQMDを書きます。要素を並べながら場当たり的に決めません。決定済みデザインが明示されている場合は再設計せず再現します。
- 見本やテンプレートを参照するときは、色・フォント・余白・図形・配置など、参考にする属性を明確にします。
- デザインするスライドは通常QMDの箇条書き・表だけで構成せず、`slide-elements` の図形・テキスト・矢印・画像で自由配置します。依頼者が箇条書きや表を明示した場合は、その構造を保ちます。

1. QMDを書く前に `get_creation_guide` → `templates_list` → 対象テンプレートの `template_info` をこの順に取得し、返された `sample_deck_path` があれば見本デッキも確認します。サイズ、palette、theme palette、semantic styles、standard card outline、shape/color samples、fonts、text box defaults、要素指定方法を確認します。
2. ページ設計の前に、このデッキで使う素材一覧を固定します。カードの塗り・枠線色・枠線太さ・角の処理、矢印、区切り線、色と文字の役割を含めます。素材が少ない場合は、マスター・テーマ・見本デッキから不足する役割だけを判断し、一覧へ記録します。
3. 原則として、スライド図形と文字スタイルはテンプレート材料から選び、対応する `shape`、`fill`、`line_color`、`line_width`、`arrow_style`、`color`、`font_family`、`font_size`、`bold` などの値をQMD要素に明示します。角の処理は対応済みの `shape` 値で示し、未対応プロパティを追加しません。材料にある項目を描画既定値や推測した意味色に任せません。必要な役割の素材が無い場合だけ不足分を追加し、色の役割・線幅・角の処理・文字の扱いを既存素材に寄せます。材料で足りる部分は置き換えません。逸脱は階層、コントラスト、単調さの解消、決定済みデザインの再現など目的を名指しできる場合だけ、必要範囲に限ります。目的のない逸脱は監査不合格です。
4. 発表全体の流れと各ページの役割、構図・主役・文字の強弱・揃え・配置の意味を決めてから、設計に基づいてQMDを書きます。決定済みデザインが明示されている場合は再設計せず再現します。
5. **新しい資料を始めるときだけ** `deck_render` を一度呼びます。全スライドの完成したQMD本文を渡し、既定の `generation_mode='freeform'` を使います。この呼び出しがデッキと `deck_id` を作り、PPTXを生成します。空の器だけを作る目的で呼ばないでください。
6. 画像を使う場合、QMDの `src` には `hero.png` または `images/hero.png` を指定できます。PNG/JPG/JPEG の画像バイト列を `deck_render` の任意 `images` 引数（`{filename, content_base64}` の配列）に含めれば、初回レンダーからデッキ内に保存されます。既存デッキでは `deck_upload_image` で登録し、返された `src` をQMDで使う方法もあります。SVGはPNGへ変換してください。ローカル絶対パスで画像を参照しません。
7. 生成後の修正や追加は、新しいデッキを作らず、取得した同じ `deck_id` に `deck_update` を呼び、完成したQMD本文を書き込みます。`deck_update` が保存と再生成を行います。更新のたびにQMD本文全体を渡し、モードは `freeform` を維持します。
8. 完了前に保存されたQMDと全スライドのプレビューを読み、内容・デザイン・ノートを確認します。問題があれば同じ `deck_id` を `deck_update` で直し、別確認者が同じ監査表で全ページを再確認します。

画像がQMDで参照されているのに見つからない場合、`deck_render` / `deck_update` は `missing_images` にスライド、要素またはスロット、`src`、理由を返します。完成前にこの配列が空であることを確認してください。

## デザイン方針の参照

デザイン判断の優先順位、AIお任せ／決定済みの制作パターン、情報選択、余白、素材、ノートの一般ルールは [`SLIDE_DESIGN_GUIDE.md`](SLIDE_DESIGN_GUIDE.md) を正本として参照します。QMDの要素例は `slide-elements` fenced block を使い、実装の要素スキーマは `template_info` と `FREEFORM_MANUAL_IMPORT.md` で確認します。

文字の強弱は主役と補足の役割に応じて太さ・サイズ・色を使い分け、揃えも見出し・短いラベル・説明文の役割で選びます。完成後は制作側と別の確認者が全ページを点検します。確認者は監査開始時に自分で `template_info` と見本デッキ、`get_creation_guide` の返却、[`SLIDE_DESIGN_GUIDE.md`](SLIDE_DESIGN_GUIDE.md)、本書を参照し、作成者の自己申告を証拠にしません。監査資料・項目・指摘形式・同じ `deck_id` での修正後再監査は [`SLIDE_DESIGN_GUIDE.md`](SLIDE_DESIGN_GUIDE.md) に従います。

この文書ではMCP制作手順として、既定のfreeformを使い、QMDの各ページを `slide-elements` で実装します。形、位置、幅、高さ、色、文字を要素ごとに指定し、カードや構成図など内容に合ったレイアウトを組みます。依頼者が箇条書きや表を指定した場合は、その構造を保ちます。
- 画像の縦横比は変えず、枠に合わせる場合は引き伸ばさずトリミングで調整します。
- `type: arrow` はレンダラーの実装既定値として、太い右向きブロック矢印（`thickness_cm: 1.2`）を描きます。この既定値はデザイン上の指定ではありません。矢印を使うか、形や色をどうするかは、実際の関係、テンプレート、依頼者の好みに合わせて選びます。`x` / `y` は始点、`w` / `h` は終点までの差分をcmで指定します。太さは必要に応じて要素ごとに上書きし、線矢印にする場合は `arrow_style: line` を指定します。
- 既存のfreeform QMDを再生成すると、太さを明示していないブロック矢印は以前の `0.55 cm` から `1.2 cm` になり、見た目が変わります。
- テンプレートの色とフォントを使い、カードを含む構図は資料の説明に必要な場合だけ使います。全ページを同一のカード構成にせず、内容に合わせて配置を変えます。
- テンプレート材料や要素スキーマは `template_info` と `docs/FREEFORM_MANUAL_IMPORT.md`、`tests/fixtures/freeform/` のQMD例で確認できます。

## 発表者ノート

- [`SLIDE_DESIGN_GUIDE.md`](SLIDE_DESIGN_GUIDE.md) のノート指定に従います。指定がなければ既定は全ページです。
- ノートを書くページでは `::: {.notes}` と `:::` で囲んだ `.notes` ブロックを1つ置き、発表者が口頭で補う説明にします。
- ノートの要否にかかわらず、保存QMDとプレビューを確認するMCP手順は以下の通りです。
- 生成後は `deck_get_qmd` で保存QMDを読み、指定されたページにノートが記述されていることを確認します。
- `deck_preview` を呼び、返るJSONの `presenter_notes.slides` で利用者が指定したノート範囲と一致するか確認します。全ページが指定範囲の場合（指定がない場合の既定を含む）は、`presenter_notes.complete` が `true` で `slides_with_notes` と `slide_count` が一致することも確認します。不一致なら、同じ `deck_id` に `deck_update` し、再生成後に確認し直します。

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

1. `deck_get_qmd` を呼び、意図した全スライドと各スライドの `slide-elements` が保存されたことを確認します。ノートを指定したページには `.notes` が保存されていることも確認します。
2. `deck_preview` を呼び、返されたすべてのプレビュー画像をページ順に見て、制作指示と掲載文章・図形・画像・構図が一致しているか確認します。各ページで、文字の欠けやはみ出し、日本語の単語途中での不自然な改行、注釈や補足条件と対象要素との距離、図形や画像が指定されたまとまり・関係を表しているか、指定されていない枠や装飾がないかを確認します。必要な画像が実際に表示され、縦横比と切り取り範囲が適切かも確認します。制作側とは別の確認者も、全ページについて単調さ、余白、文字の強弱、揃え、アクセントを使う理由、要素の重なりを点検します。問題を直したら、別の確認者が全ページを再確認します。
3. `presenter_notes.slides` のノート有無が利用者の指定と一致することを確認します。全ページにノートを指定した場合、または既定のノート scope の場合は `presenter_notes.complete` が `true` で、ノート入り枚数とスライド枚数が一致することを確認します。ノート不要または一部ページのみの指定では、その指定範囲との一致を確認します。
4. QMDやプレビューが器・仮スライドのまま、必要なページが欠けている、指定されたノートがない、またはプレビューを未確認の状態では完了を報告しません。問題があれば同じ `deck_id` に `deck_update` し、再度全ページを確認します。修正できない問題は、ページ番号、内容、修正できない理由を報告します。

プレビューとQMDの確認を終えてから、変更内容と未解決点を報告します。PowerPoint GUIを使った書き出し先探しや画面操作は制作工程に含めません。

## MCP説明文を変更したとき

MCPサーバーのツール説明を変更したら、利用側でMCP接続を更新または再接続し、ツール一覧を取り直します。説明文が更新される前の一覧を前提に作業を続けないでください。

## Template materials, typography, and composition

Use the required sequence `get_creation_guide` then `templates_list` then `template_info`, then inspect the returned palette, theme palette, semantic styles, standard card outline, shape and color samples, fonts, text box defaults, and sample deck. Before writing QMD, record the materials selected for this deck: card fill, outline color and width, corner treatment, arrows, dividers, color roles, fonts, and text roles. For sparse materials, use the master, theme, and sample deck to decide only missing roles and include those decisions in the inventory. Build slide shapes and text styles from template materials by default, and state selected values explicitly in supported QMD properties such as `shape`, `fill`, `line_color`, `line_width`, `arrow_style`, `color`, `font_family`, `font_size`, and `bold`. Use supported shape values for corner treatment; do not invent unsupported properties. Do not rely on renderer defaults or guessed semantic colors when materials define the property. Add only a role missing from the materials, matching its color role, line weight, corner treatment, and typography to the nearest existing material. Retain materials wherever they fit. Deviate only for a named purpose such as hierarchy, contrast, relief from monotony, or reproduction of a decided design, and only as much as that purpose requires. Decide the overall flow and each page's role, composition, main element, text hierarchy, alignment, and the meaning of placement before authoring pages. Give main points and supporting details different visual weight through size and bold. Choose alignment by role and size regions by their importance and information amount.
