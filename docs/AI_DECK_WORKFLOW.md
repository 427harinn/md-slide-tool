# AI向けデッキ制作ワークフロー

本書はMCP制作工程・完了条件の正本です。デザイン判断と視覚監査の基準は [SLIDE_DESIGN_GUIDE.md](SLIDE_DESIGN_GUIDE.md) を参照します。

## 1. 制作開始
- MCP APIで制作する。PowerPoint GUI / computer-useで別のPPTXを組み立てない。
- QMDを書く前に get_creation_guide → templates_list → template_info の順に取得する。既存デッキでは対象テンプレートと保存QMDも確認する。
- template_info の材料、要素指定、sample_deck_path を確認し、見本があれば実際に確認する。取得・確認できない資料は未確認として記録する。

## 2. 設計
SLIDE_DESIGN_GUIDE.md の Decision sequence と Template materials に従い、全体の流れ、各ページの設計、使用材料一覧をQMDを書く前に決める。材料一覧は監査者が参照できる形で保持する。保存形式は指定しない。
各ページで何を伝えるか、画面に残す情報とノートで補足する情報を決め、QMDを書く前にデザインガイドの Select and organize information / Screenshots and titles / Presenter notes に照合して文面を精査する。全ページのタイトルを発表順に読み、ページ間の文型の反復と本文との重複を確認する。不要な文は言い換えず削除し、重要な条件・利用者の確定文言は維持する。

## 3. QMDと生成
- 新規資料は全ページの内容を含むQMDを deck_render に渡す。既定は generation_mode='freeform' と slide-elements。明示された legacy は利用可能。空の器だけを作らない。
- 同じ資料の修正は同じ deck_id に deck_update で完全なQMDを渡す。既存モードを維持し、明示的な変更指示がある場合だけ変更する。
- 修正前に deck_get_qmd で保存QMDを取得し、修正対象と維持する対象を判断する。完全QMDの置換では、ページID、必要な内容・ノート・画像・設計済みの slide-elements を確認してから送信する。目的に関係しないページや構図を消さない。構文や配置の不具合を直すために要素を削除した場合は、同じページの役割に沿った有効な構図へ置き換える。意図的なページ追加・削除・構図変更は、理由と影響範囲を記録する。
- 選択した材料の値を対応するQMDプロパティに明示する。スキーマは template_info と [FREEFORM_MANUAL_IMPORT.md](FREEFORM_MANUAL_IMPORT.md)、tests/fixtures/freeform/ を参照し、未対応プロパティを作らない。
- 構図のQMD実装例が必要な場合は [SLIDE_COMPOSITION_EXAMPLES.md](SLIDE_COMPOSITION_EXAMPLES.md) を参照する。MCPのみ利用できる環境では get_creation_guide(include_examples=True) で取得する。
- ノートの範囲と内容はデザインガイドに従い、対象ページに ::: {.notes} で始まり ::: で閉じるブロックを1つ置く。
- 画像は初回の images 引数による同時登録、または deck_id 取得後の deck_upload_image による登録と deck_update のどちらでもよい。src はファイル名または images/ファイル名。ローカル絶対パスを使わない。PNG/JPG/JPEG を使用し、SVGはPNGに変換する。未登録画像は中間状態として扱う。
- 生成結果の最初のJSONテキストから qmd_path と pptx_path を取得し、返されたデッキフォルダのPPTXを使用する。

## 4. 制作側の確認
- 初回生成・更新・再確認の返却JSONを読み、warnings と design_warning の双方、ページ数、画像、ノートの状態を確認する。更新後は保存QMDと更新前のQMDを比較し、修正範囲外の要素や内容の欠落、簡易経路への意図しない退行がないか確認する。freeform の意図した構図に対して design_warning が出た場合は、対象ページを特定して原因を修正し、同じ deck_id で再生成・確認する。意図的な簡素なページ・明示された legacy であれば理由を記録し、視覚監査で妥当性を判断する。レンダリング成功や warnings が空であることだけで制作完了としない。
- deck_get_qmd で全ページ、実装要素、指定されたノートの保存を確認する。保存された全ページのタイトル・本文・ノートを資料全体の順序で読み直し、デザインガイドの Content and wording / Titles and notes に照合する。問題はページ番号・該当文・根拠・修正方法を記録する。
- deck_preview の全ページを実際に確認し、デザインガイドの Final visual review に照合する。
- missing_images が空であることを確認する。
- presenter_notes.slides が指定範囲と一致することを確認する。全ページが対象なら presenter_notes.complete が true で slides_with_notes と slide_count が一致することも確認する。

## 5. 独立監査・修正・完了
- 制作側と別の確認者がデザインガイドの Final visual review に従って独立監査する。確認者自身が資料を取得する。
- 問題は同じ deck_id の deck_update で修正し、工程4と独立監査を全ページについて再実施する。
- 仮スライド、内容欠落、必要画像・ノートの欠落、未確認ページ、未実施の独立監査、未解決の不合格が残る状態を完了としない。確認できない項目は理由とともに報告する。独立確認者を利用できない環境での代替完了条件は未決定。
- 最終保存QMD・全ページのプレビュー・参照した材料に対する独立確認者の結果を受け取ってから完成判定する。監査対象がどの生成結果か識別できる情報と、確認者・対象ページ・判定・未解決点を報告に残す。修正後の古い監査結果を流用しない。独立確認を起動できない、または結果を受け取れない場合は「未監査・確認待ち」と報告し、制作側の自己確認を独立監査として扱わない。
- 完了報告には変更内容、保存先、確認結果、未解決点を含める。

## MCP説明文を変更したとき
利用側でMCP接続を更新または再接続し、ツール一覧を取り直す。
