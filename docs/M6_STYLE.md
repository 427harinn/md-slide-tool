# M6a スタイル抽出と読み込み

M6a は見本 PPTX から寸法・余白・線・色・フォントなどを抽出し、CSS 風スタイルファイルとして読み書きする機能です。QMD から図形を生成する処理と PPTX/QMD の往復対応は対象外です。

## スタイルファイル

スタイルファイルは次のブロックを繰り返します。

```css
frame {
  margin-left: 1.20cm;
}

cols3v.card {
  x: 1.00cm;
  y: 2.00cm;
  w: 5.00cm;
  h: 4.00cm;
  border-color: #336699;
  border-width: 1.0pt;
  fill: #FFFFFF;
  radius: 0.125;
}
```

セレクタは `frame`、パーツ名、または `<パーツ名>.<ロール名>` です。パーツとロールは次の組み合わせです。

| パーツ | ロール |
|---|---|
| `cover` | `title`, `subtitle`, `body` |
| `toc` | `title`, `body`, `image` |
| `cols3v` | `card`, `title`, `image`, `body` |
| `cols3h` | `bar`, `image`, `title`, `body` |
| `flowv` | `bar`, `title`, `body`, `arrow` |
| `triangle` | `card`, `title`, `body`, `arrow` |
| `flowh` | `card`, `title`, `body`, `arrow` |
| `compare` | `heading`, `underline`, `body`, `image`, `divider` |
| `band` | `band`, `icon`, `text` |
| `grid` | `card`, `icon`, `title`, `body` |

書き出すプロパティは次のとおりです。cm は小数第2位、線幅は小数第1位、radius は小数第3位に丸めます。フォントサイズは 0.5pt 刻みです。

| プロパティ | 値 |
|---|---|
| `x`, `y`, `w`, `h` | cm |
| `gap-x`, `gap-y` | cm（パーツセレクタ） |
| `margin-left`, `margin-right`, `margin-top`, `margin-bottom` | cm（`frame`） |
| `border-color` | `#RRGGBB`, `theme:<scheme>` または `theme:<scheme>@<brightness>` |
| `border-width` | pt |
| `fill` | `#RRGGBB`、`theme:<scheme>`、`theme:<scheme>@<brightness>` または `none` |
| `radius` | 単位なしの角丸調整値 |
| `font-name` | 引用符で囲んだ文字列 |
| `font-size` | pt |
| `font-bold` | `true` または `false` |
| `font-color` | `#RRGGBB`、`theme:<scheme>` または `theme:<scheme>@<brightness>` |
| `align` | `left`, `center`, `right` |

テーマ色の scheme 名は `accent1`〜`accent6`、`dk1` / `lt1` / `dk2` / `lt2`、`tx1` / `bg1` / `tx2` / `bg2`、`hlink`、`folHlink` です。明度指定は `@` の後に -1〜1 の値を記し、抽出時は 0.05 刻みに丸めます。未対応の色修飾子がある場合も scheme 色は記録し、明度は省略してレポートに警告します。

読み込みは空白の揺れを許容します。未知のセレクタと未知のプロパティは無視し、ブロックや宣言が壊れている場合はエラーにします。

## スライド対応表

JSON オブジェクトで、キーは1始まりのスライド番号、値はパーツ名です。

```json
{
  "1": "cover",
  "2": "toc",
  "3": "cols3v"
}
```

map にないスライドはスキップされ、標準出力に表示されます。パーツ名が一覧にない場合や、存在しないスライド番号を指定した場合はエラーです。

## 抽出とロール推定

実行コマンド:

```sh
python3 scripts/m6_extract.py <deck.pptx> --map <map.json> --out <style.css>
slidegen template extract <deck.pptx> --map <map.json> --out <style.css>
```

抽出対象は通常スライドの `slide.shapes` にある図形です。マスターやレイアウトの図形は含めません。

ロールは次の優先順で推定します。

1. 図形名が `<割り当てパーツ>.<ロール>` なら、そのロールを使います。
2. テキスト文言が「タイトル」または `title`（大文字小文字を区別しない）で始まる場合は `title`、「文章」または「内容」で始まる場合は `body` です。
3. テキストロールが未確定の場合、枠（`card` / `bar`）の矩形内に中心があるテキストを枠ごとに集め、最も上のテキストを `title`、残りを y 座標順で `body` とします。`band` の矩形内に中心があるテキストは `text` です。`compare` では上部の左右テキストを `heading` とし、左右の列は既存の `divider` の左右端とスライド端で区切ります。その列の見出しより下にあり、列の x 範囲内にあるテキストを `body` とします。divider から列範囲を確定できない場合は未割当のまま報告します。
4. 画像は、`icon` ロールがあり幅・高さがともに4cm以下なら `icon`、それ以外は `image` です。Arrow 系オートシェイプは `arrow` です。
5. 枠線のある角丸四角形または四角形のうち、最大面積の繰り返し図形群は `card` または `bar` です。`band` は、塗りまたは枠線があり、スライド幅の半分を超える四角形から最大面積のものを選びます。`compare` では縦長の塗り四角形を `divider`、横長の塗り四角形を `underline` として扱います。
6. `cover` のその他の最大テキストは `subtitle`、判定できない図形は未割り当てとして、名前とスライド番号をレポートします。

画像の位置推定は `cols3v` / `cols3h` / `compare` だけで行います。`cols3v` / `cols3h` では、`image` が未割当の `card` / `bar` 内に確定画像（picture または画像塗り）がない場合、未割当・無文字の四角形または角丸四角形が枠内に完全に含まれていれば画像プレースホルダ候補です。候補が複数ある場合は最も左、同位置なら最も上の1つを `image` とし、残りは未割当としてレポートします。`compare` では既存 divider の左右端とスライド端で区切られた列範囲を使い、同じ列に確定画像がない場合に同じ規則を適用します。divider がなく列範囲を確定できない場合は位置推定しません。位置推定で割り当てた図形名は「位置推定で image に割り当て」としてレポートします。`toc` はページ型で包含判定に使う枠や列がないため、位置推定の対象外です。`toc.image` と明示された場合も含め、`toc` の画像は picture または画像塗りの図形だけを `image` に割り当てます。

パーツ型スライド（`cover` / `toc` 以外）では、プレースホルダ図形はロール推定の対象外です。`cover` / `toc` は従来どおりタイトルプレースホルダを抽出します。代表値はロールごとに別々の図形から選びません。まず `card` / `bar` の中心を含む各枠を要素としてまとめ、枠のない `compare` は左右列、`band` は各 band 図形を要素としてまとめます。枠の読み順は、上から並べ、y の差が 1.0cm 以内なら同じ行として左から並べます。先頭要素に属する図形を各ロールの代表とし、その要素にそのロールがない場合にだけ、パーツ全体から最上位・最左の図形を選びます。座標・寸法と線・塗り・角丸・フォント・配置は、その代表図形から記録します。テーマ色は `theme:<scheme>` で記録し、明度を取得できる場合は `theme:<scheme>@<brightness>` とします。`lumMod` / `lumOff` の関係から求めた明度は 0.05 刻みに丸めます。未対応の修飾子がある場合は明度なしで記録し、レポートに警告します。複数の枠図形の w/h が小数第2位へ丸めた後に一致しないときは警告し、代表インスタンスの値を使います。

`card` / `bar` のインスタンス間だけで gap を計算します。`gap-x` は同じスライド内で y の差が 0.5cm 以内にある同じ行を x 順に並べ、隣接ペアの「次の x − 現在の x − 現在の w」から求めます。`gap-y` は同じスライド内で x の差が 0.5cm 以内にある同じ列を y 順に並べ、隣接ペアの「次の y − 現在の y − 現在の h」から求めます。負の値は対象外です。値が小数第2位へ丸めた後に一致しない場合は最小値を採用し、警告します。該当する隣接ペアがない場合は gap を出力しません。

## frame 余白

`cover` / `toc` 以外のパーツ型スライドで、`card` / `bar` / `band` / `divider` / `underline` のロールが割り当てられた図形だけを対象にします。スライド範囲内に完全に収まる図形だけを使い、範囲外の枠図形は名前とスライド番号を「frame 算出から除外」としてレポートします。テキストや画像の位置・大きさは frame に影響しません。

- `margin-left`: 図形の左端の最小値
- `margin-right`: スライド幅 − 図形の右端の最大値
- `margin-top`: 図形の上端の最小値
- `margin-bottom`: スライド高さ − 図形の下端の最大値

## 再抽出

見本デッキを編集したら、同じ map を指定して抽出コマンドを再実行し、出力された CSS と標準出力レポートを確認します。出力先の既存スタイルファイルは新しい抽出結果で置き換わります。
