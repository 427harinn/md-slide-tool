# AI向けデッキ制作ワークフロー

本書はMCP制作工程・完了条件の正本です。デザイン判断と視覚監査の基準は [SLIDE_DESIGN_GUIDE.md](SLIDE_DESIGN_GUIDE.md) を参照します。

## 1. 制作開始
- MCP APIで制作する。PowerPoint GUI / computer-useで別のPPTXを組み立てない。
- QMDを書く前に get_creation_guide → templates_list → template_info の順に取得する。既存デッキでは対象テンプレートと保存QMDも確認する。
- template_info の facts には実測したスライド寸法、マスター、各マスター内のレイアウト index、placeholder 種別とタイトル位置、テーマ色、フォント、マスター図形要約が含まれる。roles は既知3テンプレートの設計素材を返し、未知テンプレートでは null と理由を返す。未知テンプレートの facts を既知テンプレートの値で補わない。未知テンプレートで generic_style_defaults が使われる場合、その値はテンプレートの測定値や役割ではなく汎用レンダラー既定値として明示される。
- 特定のマスター／レイアウトを使うときは `deck_render` の `template_selection` に `master_index` と、そのマスター内の `layout_index` を指定する。`cover_layout_index` は最初のスライド専用で省略時は layout_index を全スライドに使う。任意の `master_name` と `layout_name` は index の検証に使われ、不一致や placeholder 不足はエラーになる。
- template_info の材料、要素指定、sample_deck_path を確認し、見本があれば実際に確認する。取得・確認できない資料は未確認として記録する。

## 2. 設計
SLIDE_DESIGN_GUIDE.md の Decision sequence と Template materials に従い、全体の流れ、各ページの設計、使用材料一覧をQMDを書く前に決める。材料一覧は監査者が参照できる形で保持する。保存形式は指定しない。
テンプレートの色と材料の役割を基本として設計する。既存の色や面塗りを変更する、または新しい色の用途を追加する場合は、その役割、既存の材料・配置等では不足する理由、採用材料の出典を記録する。材料を変更しない判断も必要に応じて残す。
各ページの設計記録には、主点、情報同士の関係、最初に視線を向けたい要素、構図と理由、最も大きく見せる要素、文字の強弱と並び、必要画像の目的・素材状況を短く残す。各ページで見せる情報のまとまり・比較・順序を先に決め、デザインガイドの Cards, frames, and dividers に従って視覚表現を選ぶ。枠を使う場合はどの情報単位を囲い、何を区別するか、枠を使わない場合はどの整列・近接・区切り・強弱等によってその関係を伝えるかを設計記録に残す。枠を省略することでまとまりや読み順が弱まる場合は、配置を組み直すか必要な境界表現を選び直す。順序・方向は位置・番号・矢印で示し、画像や数値が主点ならそれを主役にする。QMD作成前に全ページを通して構図の繰り返しに内容上の理由があるか、比較可能性が保たれるか、決めた文字量・見出しが収まるかを確認する。既存の材料一覧と一体で保持し、書式や保存場所は固定しない。

余白は、まとまり・視線・強弱が明確なときに生かす。行間を詰めて関連語と説明を近付ける、主点を大きくすることを候補にする。枠を調整・省略する場合は、残る配置で情報の所属・読み順・強弱が明確に伝わるよう組み直す。余白を埋める目的だけで文章・画像・枠を足したり要素を拡大したりしない。

画像は必要性、入手可能性、扱いを分けて決める。実物・操作画面・完成品・検証結果、使い方・位置関係・具体状況、または画像自体が説明対象の場合は候補にする。雰囲気だけの画像、文字で十分説明できる内容、意味のない再利用は選ばない。生成前に候補ごとにページ、見せる対象、素材種類、理由、配置、必要／任意、手元にあるかを記録する。必要な画像がなければ必要素材を具体的に示し、そのページを未完了として報告する。任意素材がなくても制作を止めず、文字で成立する構図にして提案だけ残す。重要な証拠画像を似たAI生成画像で代替しない。
各ページで何を伝えるか、画面に残す情報とノートで補足する情報を決め、QMDを書く前にデザインガイドの Select and organize information / Screenshots and titles / Presenter notes に照合して文面を精査する。全ページのタイトルを発表順に読み、ページ間の文型の反復と本文との重複を確認する。不要な文は言い換えず削除し、重要な条件・利用者の確定文言は維持する。

## 3. QMDと生成
- 新規制作の既定は freeform と有効な slide-elements。簡易経路を意図して使う場合だけ、利用者が指定した legacy を明示する。本文と配置を分けて管理する場合は、既定を変えず `generation_mode="separated"` を明示し、`deck_render` に本文QMDと `design_yaml` を渡す。
- separated の本文QMDは通常Markdownで記述する。ページは `## タイトル {slide-id="slide-id"}`、配置ブロックは `::: {#block-id}` から `:::` までで囲み、ブロック内では `### 見出し`、段落、`- 箇条書き`、`**強調**` を使う。ブロックの座標・寸法・図形・色・文字スタイルは `design_yaml` の同じ slide_id / block_id に割り当てる。本文外の可視テキスト、ID不一致、割り当て漏れは incomplete になる。
- separated の `design_yaml` ブロックは `shape` を省略でき、その場合は枠なしで文字を描画する。本文行はフォントサイズに応じた高さで上寄せし、残りの高さは下に残る。自然な行高がブロックに収まらない場合は生成を incomplete にして寸法や内容の見直しを促す。意味のある関係線や矢印、画像などページ全体に置く要素は `slides[].elements` に記述できる。図形がない見出し・本文、線でつなぐ順序、画像と説明文などを内容に合わせて組み合わせる。枠の有無やページ用途を固定の型にしない。テンプレート材料を確認し、必要な値を `styles.heading`, `styles.body`, `styles.strong` など個別の styles に指定する。実装の `DEFAULT_STYLES` はテンプレート固有値を自動適用するものではない。

```yaml
# 枠なしの見出しと本文。見出し・説明文は本文QMDに書く
slides:
  - slide_id: slide-intro
    blocks:
      point: {x: 2, y: 3, width: 8, height: 3, styles: {heading: {font_size: 28}, body: {font_size: 18}}}
```
この例は shape を省略できる機能の説明であり、枠なし構図の推奨を示すものではない。枠の選択と情報関係の伝え方はページごとに設計する。

```yaml
# 位置で順序を示し、意味のある矢印を追加
slides:
  - slide_id: slide-flow
    elements:
      - {id: next, type: arrow, x: 11, y: 4, w: 3, h: 0, color: accent}
```

```yaml
# 画像配置と説明文ブロックを同じページに置く
slides:
  - slide_id: slide-image
    blocks:
      explanation: {x: 15, y: 3, width: 8, height: 4}
    elements:
      - {id: subject-image, type: image, src: images/example.png, x: 2, y: 3, w: 11, h: 7}
```
- separated デッキの `deck_update` は保存済み `deck.design.yaml` を再利用する。配置を変えるときは `design_yaml` を明示して差し替える。本文だけを直す場合は design_yaml を省略する。
- 同じ資料の修正は同じ deck_id に deck_update で完全なQMDを渡す。既存モードを維持し、明示的な変更指示がある場合だけ変更する。
- `deck_update` で template_selection を省略すると保存済み選択を再利用する。選択オブジェクトを渡すと差し替え、`{"clear": true}` を渡すと解除して自動選択へ戻す。
- 修正前に deck_get_qmd で保存QMDを取得し、修正対象と維持する対象を判断する。完全QMDの置換では、ページID、必要な内容・ノート・画像・設計済みの slide-elements を確認してから送信する。目的に関係しないページや構図を消さない。構文や配置の不具合を直すために要素を削除した場合は、同じページの役割に沿った有効な構図へ置き換える。意図的なページ追加・削除・構図変更は、理由と影響範囲を記録する。
- 選択した材料の値を対応するQMDプロパティに明示する。スキーマは template_info と [FREEFORM_MANUAL_IMPORT.md](FREEFORM_MANUAL_IMPORT.md)、tests/fixtures/freeform/ を参照し、未対応プロパティを作らない。
- 構図のQMD実装例が必要な場合は [SLIDE_COMPOSITION_EXAMPLES.md](SLIDE_COMPOSITION_EXAMPLES.md) を参照する。MCPのみ利用できる環境では get_creation_guide(include_examples=True) で取得する。
- ノートの範囲と内容はデザインガイドに従い、対象ページに ::: {.notes} で始まり ::: で閉じるブロックを1つ置く。
- 画像は初回の images 引数による同時登録、または deck_id 取得後の deck_upload_image による登録と deck_update のどちらでもよい。src はファイル名または images/ファイル名。ローカル絶対パスを使わない。PNG/JPG/JPEG を使用し、SVGはPNGに変換する。未登録画像は中間状態として扱う。
- 生成結果の最初のJSONテキストから qmd_path と pptx_path を取得し、返されたデッキフォルダのPPTXを使用する。

## 4. 制作側の確認
- 生成・更新の status と design_check、warnings、design_warning を個別に確認し、確認記録に残す。警告キーがない場合は「返却なし」、未取得の場合は「未確認」、警告がある場合は値と処置を記録する。「警告なし」というまとめだけで warnings と design_warning 双方の確認を代替しない。incomplete の場合は対象ページの原因を修正し、同じ deck_id で再生成する。解消できない場合は未完了として保存先・対象ページ・理由を報告する。success は制作側確認と独立監査へ進む条件であり、資料の完成判定ではない。更新後は保存QMDと更新前のQMDを比較し、修正範囲外の要素や内容の欠落、簡易経路への意図しない退行がないか確認する。
- deck_get_qmd で全ページ、実装要素、指定されたノートの保存を確認する。保存された全ページのタイトル・本文・ノートを資料全体の順序で読み直し、デザインガイドの Content and wording / Titles and notes に照合する。問題はページ番号・該当文・根拠・修正方法を記録する。
- deck_preview の全ページを実際に確認し、デザインガイドの Final visual review に照合する。情報関係の点検では設計記録と現物を照合し、記録上の理由だけで合格にせず、想定したまとまり・比較・読み順・強弱と実際に読める関係が一致するか判断する。色の用途・変更理由と最終表示も照合する。
- missing_images が空であることを確認する。
- `warning_details` は `warnings` と同じ発生警告を構造化した一覧である。`code` で判定し、`page` は最終PPTXの1始まりページ、`slide_id` / `element_id` は値が確定できる場合だけ参照する。`null` は未確定を示し、IDを推測しない。`severity` は現時点では `warning`。既存クライアント向けの `warnings` 文字列は引き続き参照できる。
- `text_overflow_risk` はfreeform/separated要素の文字箱ごとに、East Asian Widthを使った幅と折返し、明示改行、箱余白、フォントサイズ、1.25倍の行高から出す注意である。タイトルplaceholderと手動保全後に寸法・フォントが変わった要素は実値を取れない限り判定対象外。返却の `overflow_evaluation` は保全要素を `unevaluated_preserved_elements` に列挙する。禁則、字間、フォント置換、自動縮小の表示結果は保証しない。警告は生成を止めず、自動縮小もしない。
- `deck_assets` はQMDの画像参照、`images/` 内の未参照ファイル、PPTXの未充填slotを一覧する。正規QMD参照は `priority=required`、未参照ファイルと未充填slotは `priority=unknown` で返る。`asset_status` の `invalid` は破損・非対応・安全でないパスを表し、単純な欠落と区別する。
- `deck_export` は保存済みPPTXからPNGまたはPDFを書き出す。`pages` は1始まりで、省略時は全ページ。返却の `pages`、`source_pptx_sha256`、`files` を確認する。`status=incomplete` はデザイン検査または画像参照に未完了があっても書き出した状態を示し、完成保証ではない。手動保存済みのPowerPointは再renderせず反映される。未保存のPowerPoint操作は対象外。
- 画像提案は `image_proposals` に page / subject / reason / priority / asset_status を記録する。任意素材は未登録の参照としてQMDへ残さず、文字で成立する構図を保つ。必要素材がないページは未完了理由と依頼する素材を具体的に報告する。
- presenter_notes.slides が指定範囲と一致することを確認する。全ページが対象なら presenter_notes.complete が true で slides_with_notes と slide_count が一致することも確認する。

## 5. 独立監査・修正・完了
- 制作側と別の確認者がデザインガイドの Final visual review に従って独立監査する。確認者自身が資料を取得する。
- 問題は同じ deck_id の deck_update で修正し、工程4と独立監査を全ページについて再実施する。
- 完成判定の前に、最終生成結果の識別情報（deck_id、生成日時、ページ数、プレビュー確認で代替する）と、制作側の確認・独立監査結果を一つの確認記録で対応づける。指摘ごとにページ、根拠、判定、修正内容、最終版での再確認結果を残す。最終版を独立確認者が全ページ再確認し、未解決の不合格がない場合に限り完成とする。不合格を制作側だけで助言扱いに変更して完了にしない。未解決の不合格、未確認ページ、未取得の警告確認結果、必要な監査の欠落がある場合は、保存先・残件・理由を添えて「未完了・確認待ち」と報告する。完了報告には保存先、deck_id、最終生成結果の識別情報、確認記録、残る助言事項を含める。
- 仮スライド、内容欠落、必要画像・ノートの欠落が残る状態を完了としない。独立確認者を利用できない環境での代替完了条件は未決定。独立確認を起動できない、または結果を受け取れない場合は「未監査・確認待ち」と報告し、制作側の自己確認を独立監査として扱わない。修正後の古い監査結果を流用しない。
- 構図検査が通過していること。

確認記録の例（形式は任意。項目と対応づけが分かる形で保持する）:

```yaml
deck_id: <id>
final_revision: <deck_id＋生成日時＋ページ数＋プレビュー確認>
production:
  status: success
  design_check: {state: passed, issues: [], disposition: checked}
  warnings: {checked: true, value: [], disposition: none}
  design_warning: {checked: true, value: null, disposition: none}
  pages: {expected: 10, previewed: 10}
  missing_images: []
  image_proposals:
    - {page: 2, subject: 操作画面, reason: 操作位置を具体的に示す, priority: optional, asset_status: not_available}
  notes: {expected: 10, present: 10}
independent_audit:
  reviewer: <制作担当と別の確認者>
  revision: <最終生成結果の識別情報>
  pages: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]
  findings:
    - {id: F1, page: 1, status: open, issue: タイトル重複}
  verdict: fail
completion: pending_review
```

## MCP説明文を変更したとき
利用側でMCP接続を更新または再接続し、ツール一覧を取り直す。


## ?????????freeform?

- `deck_import_freeform_edits` ?QMD??????????????????????????????????????????? `deck_get_qmd` / `deck_render` / `deck_update` / `deck_preview` ? `preserved_elements` ??????????
- `locked: true` ?????????????PPTX???????????AI???????????????????????????????????????
- ?????????? `deck_update` ? `unlock_preserved=["<slide_id>:<element_id>"]` ????????????????????????????
- `deck_update` ?????PPTX????????????? `deck_import_freeform_edits` ???????????????????????? `discard_manual_edits=true` ???????
- Separated / legacy ??????PPTX??????import?????????????
