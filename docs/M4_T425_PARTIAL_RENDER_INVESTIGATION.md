# T-425: 部分 render による同期の時差短縮調査

調査日：2026-12-06
対象：M4 `slidegen render` / QMD → PPTX 同期
ブランチ：`codex/t425-partial-render`
Issue：会社ボード [#94](https://github.com/harinn-works/harinn-company/issues/94)

## 結論

部分 render は、PPTX パッケージをスライド単位で差し替える小規模実験では成立した。ただし Quarto / Pandoc に公式な「このスライドだけを PPTX に render する」指定は見つからず、実験では変更スライドの抽出後も全 deck を一時 PPTX に render した。スライド part に加えて relationship、画像 media part、`assets.json` を整合させる必要があり、現状の証拠だけでは本番同期経路に導入する利点と安全性を示せない。

今回の単純な 1 / 5 / 20 枚デッキでは全体 render の中央値が 1.43 / 1.48 / 1.52 秒で、20 枚に増やしても差は約 0.09 秒だった。全体の固定処理が支配的であり、部分 render による実用的な短縮は確認できなかった。差分ビルド最適化は M4 対象外のままとし、現時点では実装を見送る。

次の作業候補は **T-426** として、ホストヘルパーの 2 秒ポーリングを 500 ミリ秒へ下げた場合の保存→再オープン時間と CPU / I/O を測ること。理論上、ヘルパーの待ち時間は最大約 1.5 秒、平均約 0.75 秒短くなる。次に watch の `--interval-ms` を 1000 ミリ秒から 500 ミリ秒へ調整する候補を測る。現行の2回連続安定判定を保つ場合、検出待ちの上限は概ね2秒から1秒へ縮むが、PPTX / QMD の fingerprint 読み取り回数は倍になる。

## 1. 現状計測

### 方法と環境

- 開発用 Dev Container 内で実行。Quarto 1.9.36、python-pptx 1.0.2。
- 各デッキは同じ参照 PPTX、短いテキスト、1枚目の PNG 画像を使用。YAML の title slide を含めず、PowerPoint での実スライド数が 1 / 5 / 20 であることを python-pptx で確認した。
- 各スライド数で新しい作業ディレクトリを用意し、`bash scripts/render-current.sh <deck.qmd>` の開始から終了までを3回計測した。作業ファイルは Dev Container の `/tmp` に置き、実験後に破棄した。
- 20枚デッキの1回は一時的な計時ラッパーで段階ごとの時間も採取した。ソースコードやリポジトリ内の生成物は変更していない。

### 全体時間

| スライド数 | 3回の計測値 | 中央値 | 範囲 |
|---:|---|---:|---:|
| 1 | 2.018 / 1.375 / 1.433 秒 | 1.433 秒 | 1.375–2.018 秒 |
| 5 | 1.376 / 1.476 / 1.661 秒 | 1.476 秒 | 1.376–1.661 秒 |
| 20 | 1.481 / 1.529 / 1.518 秒 | 1.518 秒 | 1.481–1.529 秒 |

1枚の初回値 2.018 秒は同じ条件の後続2回より遅く、初回起動などの揺れを含む。1枚と20枚の中央値差は0.085秒で、範囲にも重なりがある。これは短いテキスト中心の fixture に対する結果で、重い図表、コード実行、大きな画像、複雑なテンプレートを含む資料の性能を代表しない。

### 20枚デッキの段階時間

全体1.485秒の同一実行で測った内訳は次のとおり。端数差を含む残り約0.24秒は、候補 PPTX のコピー、QMD hash、ロックとスクリプト起動などである。

| 段階 | 時間 |
|---|---:|
| QMD 前処理（stable ID / 画像情報抽出） | 0.078 秒 |
| Quarto / Pandoc render | 0.775 秒 |
| assets seed 作成 | 0.060 秒 |
| 画像後処理 | 0.244 秒 |
| transaction commit | 0.090 秒 |
| コピー、hash、ロック、起動など | 約0.24 秒 |
| **全体** | **1.485 秒** |

このデッキでは Quarto / Pandoc が全体の約52%を占める。部分レンダーが Quarto 呼び出しを省略できない設計なら、短縮余地は後処理や transaction 周辺に限られる。

## 2. 保存から反映までの遅延要因

- `slidegen watch` の既定ポーリング間隔は **1000ミリ秒**（`cli/slidegen.js`、`scripts/m3_entry.py`）。
- watcher は同じ判定と fingerprint の組を **2回連続**で観測して安定とする。間隔が1秒なら、保存状態が落ち着いた後の検出待ちは通常およそ1〜2秒となる。これは2秒固定の debounce timer ではなく、2回の観測による安定確認。
- QMD → PPTX 同期は、安定した変更判定の後に既存の `slidegen render` 経路全体を呼ぶ。今回の fixture では約1.5秒。
- Windows ホストの PowerPoint ヘルパーは `Start-Sleep -Seconds 2` で依頼ファイルを確認する。依頼が書かれてから次の確認までの待ちは0〜2秒、平均は約1秒。
- したがって QMD の保存から PPTX ファイル更新完了までの主な待ちは watcher 約1〜2秒＋render 約1.5秒。PPTX を再オープンする経路では、render 完了後にさらにヘルパーの0〜2秒が加わる。実際の同期イベント時刻を使った end-to-end 実測は今回行っていない。

## 3. Quarto / Pandoc の部分 render

公式の Quarto CLI `render` は入力ファイルまたはプロジェクトを対象にできるが、公開されている CLI / PPTX format options にスライド番号や slide ID を指定して一部のスライドだけを PPTX 出力するオプションは見つからなかった。PPTX のスライドは見出し階層などから一つの presentation として構成される。

Pandoc の `--slide-level` はどの見出しレベルをスライド境界にするかを指定するオプションで、render 対象スライドの絞り込みではない。したがって現行の公式 Quarto / Pandoc 経路には、部分 render のサポートはないと判断する。

参照：

- [Quarto: PowerPoint](https://quarto.org/docs/presentations/powerpoint.html)
- [Quarto CLI: render](https://quarto.org/docs/cli/render.html)
- [Pandoc User’s Guide: slide-level / slide shows](https://pandoc.org/MANUAL.html)

## 4. スライド単位差し替え実験

### 手順

1. 5枚の QMD を通常の `render-current.sh` 経由で PPTX 化し、stable slide ID と image element ID を持つ基準 deck を作る。
2. QMD と `assets.json` を複製して document ID / stable ID を保持し、2枚目のテキストと1枚目の画像だけを変え、候補 deck も通常どおり全体 render する。
3. PPTX ZIP 内のスライド XML の `p:cSld/@name` から stable slide ID で対象 part を探す。2枚目と1枚目の slide XML / `.rels` を差し替え、画像 relationship が指す media part と候補 `assets.json` も反映する。
4. 差し替え後および media を更新しない対照版を `python-pptx` で開き、枚数、順序、テキスト、ID、画像、layout relationship、assets を確認する。

### 結果

- **python-pptx で開く**：PASS。基準、候補、差し替え後、media を欠く対照版はいずれも開けた。
- **枚数と順序**：PASS。同じ5枚の並びを維持。
- **stable slide ID**：PASS。差し替え後は全5枚の slide ID と順序が基準 deck と一致し、2枚目のテキストだけが候補の内容になった。
- **element ID / assets**：PASS。基準・候補の document ID と assets の element ID が一致し、差し替え後 PPTX の picture shape 名にも同じ element ID が残った。`assets.json` を正式 PPTX と同時に transaction publish する動作は未検証。
- **メディアを含むスライド**：条件付き PASS。画像 slide の XML、relationship、参照先 media part を一緒に差し替えれば新しい画像が入る。media part を差し替えない対照版も PPTX としては開いたが、画像データは旧版のままだった。
- **layout / master**：この実験では同じ `reference-doc` と同じスライド構成を使い、slideLayout への relationship が一致し、既存 layout / master part をそのまま参照できた。異なるテンプレートやレイアウト選択を含む場合は未検証。

実験は同じ枚数・順序・参照テンプレートに限った ZIP part 差し替えであり、PowerPoint デスクトップでの表示確認ではない。追加・削除・並び替え、別 layout/master、notes、animation、chart / embedded object、共有 media、content type の追加変更、PowerPoint による再保存は検証していない。スライド XML だけの差し替えでは不十分で、関連 part の依存関係を正しく引き継ぐ package 操作が必要になる。

## 5. 安価な改善候補

| 候補 | 期待効果 | 主な副作用・確認点 |
|---|---|---|
| ホストヘルパーの2秒間隔を500ミリ秒にする | 再オープン依頼の待ちを最大約1.5秒、平均約0.75秒短縮 | ファイル確認回数が4倍。実測したCPU / I/O とユーザー操作への影響を確認する。 |
| `watch --interval-ms` を1000から500ミリ秒にする | 2回安定判定を保ったまま検出待ちの上限を概ね1秒短縮 | fingerprint の読み取り・hash 回数が倍になる。PPTX が大きい場合の I/O を測る。既存 CLI は間隔指定を受け付ける。 |
| `fs.watch` 等のイベント監視へ変更する | 通知が即時になる可能性 | Docker Desktop の bind mount / Windows 保存時のイベント伝播、atomic replace、重複通知、欠落イベントの再同期設計を検証する必要がある。今回未検証。 |

実装候補の優先順位はヘルパー間隔の測定・調整を先とする。同期状態の分類と既存2回 debounce を変えず、待ち時間の効果を単独で評価しやすいため。

## 6. 推奨判断と次のタスク

- **部分 render の技術的可否**：固定された枚数・順序・テンプレートで、slide part と依存 relationship / media を揃えて差し替える小実験は可。
- **本番実装の可否**：現時点では見送り。公式のスライド単位 render がなく、通常経路の全体 render を省略できない。固定 fixture の全体 render は1枚と20枚でほぼ同じ時間であり、実測で有効な短縮を示せていない。パッケージ依存関係を保つ保守コストと破損リスクが高い。
- **期待短縮量**：今回測定できたのは全体時間であり、部分方式との直接比較ではない。単純 deck で1枚中央値1.433秒、20枚中央値1.518秒（差0.085秒）。実装の根拠にできる短縮量は確認できず、定量的な保証値は置けない。Quarto自体を省略する仮想上限は同一実行の約0.78秒だが、部分入力を作る手段や全体の依存整合に追加時間がかかるため、期待値ではない。
- **次の実装タスク案**：**T-426「同期の待ち時間を安価に調整」**を提案する。まず helper poll を500ミリ秒にした前後の end-to-end 再オープン遅延・CPU / I/O を測り、許容できれば設定可能な値として実装する。その後、watch interval も別計測し、実測結果で採否を決める。

## 検証状態

- 1 / 5 / 20 枚の通常 render 計測：PASS（各3回、スライド数を python-pptx で確認）
- render 内訳の計測：PASS（20枚デッキ1回、段階ラッパー）
- Quarto / Pandoc 公開仕様の確認：PASS（公式 CLI / format docs / Pandoc manual）
- package 差し替え・python-pptx・ID・assets・media 実験：PASS（限定条件下の ZIP 実験）
- PowerPoint デスクトップでの開き直しと見た目：未実施。実験を使い捨てファイル内に限定し、デスクトップ確認を本調査の必須条件にはしていない。
- 本体コードの変更：なし
- 手動チェック・既存 regression suite：未実施（コード変更なしの調査タスクのため）

## 引き継ぎレシート

- **verified**：ブランチの起点 `ff1b38f`; 指定の測定・実験は Dev Container の `/tmp` のみで実行。作業ツリーにあった `manual-check/` は変更していない。
- **unmet**：実データ（複雑なレイアウト、大容量 media、PowerPoint 再保存）での package 差し替えと end-to-end 遅延の実測。
- **next**：T-426 として helper poll 500ミリ秒の効果を実測し、採用判断を記録する。
