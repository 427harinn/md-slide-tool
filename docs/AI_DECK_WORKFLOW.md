# AI向けデッキ制作ワークフロー

本書はMCP制作工程・完了条件の正本です。デザイン判断と視覚監査の基準は [SLIDE_DESIGN_GUIDE.md](SLIDE_DESIGN_GUIDE.md) を参照します。

## 1. 制作開始
- MCP APIで制作する。PowerPoint GUI / computer-useで別のPPTXを組み立てない。
- QMDを書く前に get_creation_guide → templates_list → template_info の順に取得する。既存デッキでは対象テンプレートと保存QMDも確認する。
- template_info の材料、要素指定、sample_deck_path を確認し、見本があれば実際に確認する。取得・確認できない資料は未確認として記録する。

## 2. 設計
SLIDE_DESIGN_GUIDE.md の Decision sequence と Template materials に従い、全体の流れ、各ページの設計、使用材料一覧をQMDを書く前に決める。材料一覧は監査者が参照できる形で保持する。保存形式は指定しない。
各ページで何を伝えるか、画面に残す情報とノートで補足する情報を決め、QMD を書く前にデザインガイドの Select and organize information / Presenter notes に照合して文面を精査する。不要な文は言い換えず削除し、重要な条件・利用者の確定文言は維持する。

## 3. QMDと生成
- 新規資料は全ページの内容を含むQMDを deck_render に渡す。既定は generation_mode='freeform' と slide-elements。明示された legacy は利用可能。空の器だけを作らない。
- 同じ資料の修正は同じ deck_id に deck_update で完全なQMDを渡す。既存モードを維持し、明示的な変更指示がある場合だけ変更する。
- 選択した材料の値を対応するQMDプロパティに明示する。スキーマは template_info と [FREEFORM_MANUAL_IMPORT.md](FREEFORM_MANUAL_IMPORT.md)、tests/fixtures/freeform/ を参照し、未対応プロパティを作らない。
- 構図のQMD実装例が必要な場合は [SLIDE_COMPOSITION_EXAMPLES.md](SLIDE_COMPOSITION_EXAMPLES.md) を参照する。MCPのみ利用できる環境では get_creation_guide(include_examples=True) で取得する。
- ノートの範囲と内容はデザインガイドに従い、対象ページに ::: {.notes} で始まり ::: で閉じるブロックを1つ置く。
- 画像は初回の images 引数による同時登録、または deck_id 取得後の deck_upload_image による登録と deck_update のどちらでもよい。src はファイル名または images/ファイル名。ローカル絶対パスを使わない。PNG/JPG/JPEG を使用し、SVGはPNGに変換する。未登録画像は中間状態として扱う。
- 生成結果の最初のJSONテキストから qmd_path と pptx_path を取得し、返されたデッキフォルダのPPTXを使用する。

## 4. 制作側の確認
- deck_get_qmd で全ページ、実装要素、指定されたノートの保存を確認する。保存された全ページのタイトル・本文・ノートを資料全体の順序で読み直し、デザインガイドの Content and wording / Titles and notes に照合する。問題はページ番号・該当文・根拠・修正方法を記録する。
- deck_preview の全ページを実際に確認し、デザインガイドの Final visual review に照合する。
- missing_images が空であることを確認する。
- presenter_notes.slides が指定範囲と一致することを確認する。全ページが対象なら presenter_notes.complete が true で slides_with_notes と slide_count が一致することも確認する。

## 5. 独立監査・修正・完了
- 制作側と別の確認者がデザインガイドの Final visual review に従って独立監査する。確認者自身が資料を取得する。
- 問題は同じ deck_id の deck_update で修正し、工程4と独立監査を全ページについて再実施する。
- 仮スライド、内容欠落、必要画像・ノートの欠落、未確認ページ、未実施の独立監査、未解決の不合格が残る状態を完了としない。確認できない項目は理由とともに報告する。独立確認者を利用できない環境での代替完了条件は未決定。
- 完了報告には変更内容、保存先、確認結果、未解決点を含める。

## MCP説明文を変更したとき
利用側でMCP接続を更新または再接続し、ツール一覧を取り直す。
