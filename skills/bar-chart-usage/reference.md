# 棒グラフの設定キーの一覧

<!-- 生成したファイル。手で直さない。作り直しは docs の usage-skill の手順（UPDATE_USAGE=1 で作品の usage の試験を走らせる） -->

## 書き方

visual.json の `visual.objects.<オブジェクト>` に、`[{ "properties": { "<キー>": { "expr": { "Literal": { "Value": "…" } } } } }]` の形で書く。値の書き方：

- 文字・選択：`'値'`（単引用符で囲む。中の単引用符は 2 つ重ねる）
- 真偽：`true` / `false`
- 数：`12D`（D を付ける）
- 色：`{ "solid": { "color": { "expr": { "Literal": { "Value": "'#RRGGBB'" } } } } }`（Literal の代わりにテーマの色 `ThemeDataColor` も書ける）
- 「適用先ごと」の欄は、`properties` と並べて `selector` を付けた要素に書く。`selector` の無い要素が、書式ペインの「すべて」。`selector` の書き方は SKILL.md の「設定の適用先」
- 書いていないキーは既定値。選べる値の表示名は書式ペインでの名前で、visual.json には左の値を書く

## フィールドの欄

visual.json の `visual.query.queryState.<キー>.projections` に、フィールドを並べる。

| 視覚化ペインの名前 | キー | 種類 | 説明 |
|---|---|---|---|
| カテゴリ | `category` | 列 |  |
| 値 | `measure` | 値 |  |
| 凡例 | `series` | 列 | 系列ごとに分ける。積み上げで「値」が 2 つ以上のときは、メジャーごとの棒の中を凡例の値で積み上げる |
| 比較値 | `compare` | 値 | 「値」の奥に重ねて比べる値（予定・見通しなど）。メジャーを 4 つまで入れられ、入れた順に奥へ重なる。同じ幅の棒を少しずつずらして前後に重ね、奥ほど薄くする |
| 比較の列 | `compareBy` | 列 | 予定・見通し・実績が 1 列に縦に並んでいるときは、その列を入れる。列の値ごとに、棒を同じ幅で少しずつずらして前後に重ねる（「比較値」の縦持ち版）。どの値を手前にするかは「比較」カードで選ぶ |
| 折れ線の値 | `lineMeasure` | 値 | 折れ線で描く値。棒と尺度が違えば右の第 2 Y 軸に出す |
| 折れ線の率の分子 | `lineRatioNumerator` | 値 | 率を折れ線で描くときの分子。分母と組で入れ、入れた順に組にする。凡例で分けても、系列をまたいで分子と分母をそれぞれ足してから割るので全体の率になる |
| 折れ線の率の分母 | `lineRatioDenominator` | 値 | 「折れ線の率の分子」と組で入れる。入れた順に分子と組にする |
| X 軸の定数線 | `categoryLine` | 値 | 線を引くカテゴリで、空白でない値を返すメジャー（文字を返すと線のラベルになる）。X 軸のカテゴリごとに計算されるので、期の境目などはメジャーの中で日付の表を使って決める。日付の欄は要らない。4 つまで（横棒では Y 軸） |
| Y 軸の定数線 | `valueLine` | 値 | 値の軸に横の線を引く値（目標・上限など）を返すメジャー。4 つまで。決まった数なら、書式設定の「Y 軸の定数線」カードの「値」に入れてもよい。カテゴリごとに違う値を返すと、先頭のカテゴリの値で引いて警告する（横棒では X 軸） |
| ラベルのタイトル | `labelTitle` | 値 | データ ラベルの「タイトル」で、コンテンツを「カスタム」にしたときに、値の上の行に出す値 |
| ラベルの値 | `labelValue` | 値 | データ ラベルの値の行に、棒の値の代わりに出す値（標準の「値 > フィールド」） |
| ラベルの詳細 | `labelDetail` | 値 | データ ラベルの「詳細」で、コンテンツを「カスタム」にしたときに出す値 |
| 棒の色 | `dataColor` | 値 | 棒を塗る色（#1AAB40 のような色の文字）を返す列かメジャー。列は集計を「最初」にする。凡例があれば凡例ごと、無ければカテゴリごとの値で塗り、書式ペインの色より優先する |
| ツールヒント | `tooltips` | 値 |  |

## グラフの種類

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 種類 | `chart.chartType` | 選択 | `clustered` | `clustered`（集合）、`stacked`（積み上げ）、`stacked100`（100% 積み上げ） |  |
| 向き | `chart.orientation` | 選択 | `vertical` | `vertical`（縦棒）、`horizontal`（横棒） |  |
| ドリルの位置 | `chart.drillPathShow` | 真偽 | `true` |  | ドリルダウンや絞り込みで、表示している項目の上の階層が 1 つに決まるとき、その位置（事業A ＞ 製品A1 など）を左上に出す |
| 画像のコピー | `chart.copyButton` | 真偽 | `true` |  | マウスを乗せたとき、右下に「画像としてコピー」のボタンを出す。押すと、スクロールで隠れた所も含めたグラフ全体を画像としてクリップボードに入れ（とても大きいグラフは見えている範囲）、PowerPoint などに貼れる |

## X 軸

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 種類 ＞ 種類 | `categoryAxis.axisKind` | 選択 | `categorical` | `continuous`（連続）、`categorical`（カテゴリ） | 連続にすると、日付・数値の X 軸を値の間隔どおりに描き、目盛りを切りのいい日付・数値に置く。並べ替えは効かない（値の小さい順） |
| 値 ＞ 値 | `categoryAxis.show` | 真偽 | `true` |  |  |
| 値 ＞ フォント | `categoryAxis.fontFamily` | 書式（fontFamily） | `Segoe UI` |  |  |
| 値 ＞ フォント | `categoryAxis.fontSize` | 書式（fontSize） | `9` |  |  |
| 値 ＞ フォント | `categoryAxis.bold` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `categoryAxis.italic` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `categoryAxis.underline` | 真偽 | `false` |  |  |
| 値 ＞ カラー | `categoryAxis.labelColor` | 色 | `#605E5C` |  |  |
| 値 ＞ 高さの最大値 (%) | `categoryAxis.maxHeight` | 数 | `25` |  |  |
| 値 ＞ ラベルの連結 | `categoryAxis.concatenateLabels` | 真偽 | `false` |  |  |
| 値 ＞ 階層の見せ方 | `categoryAxis.hierarchyStyle` | 選択 | `lines` | `lines`（区切り線）、`boxed`（帯） |  |
| 値 ＞ 段の高さ | `categoryAxis.levelRowHeight` | 選択 | `normal` | `normal`（標準）、`compact`（詰める）、`tight`（もっと詰める） | 縦棒で階層を段に重ねたとき、上のレベルの段の上下の余白を詰める（横棒の段の幅は変わらない） |
| タイトル ＞ タイトル | `categoryAxis.titleShow` | 真偽 | `false` |  |  |
| タイトル ＞ タイトル テキスト | `categoryAxis.titleText` | 文字 |  |  |  |
| タイトル ＞ スタイル | `categoryAxis.titleStyle` | 選択 | `showTitleOnly` | `showTitleOnly`（タイトルのみを表示）、`showUnitOnly`（単位のみを表示）、`showBoth`（両方を表示） |  |
| タイトル ＞ フォント | `categoryAxis.titleFontFamily` | 書式（fontFamily） | `DIN` |  |  |
| タイトル ＞ フォント | `categoryAxis.titleFontSize` | 書式（fontSize） | `12` |  |  |
| タイトル ＞ フォント | `categoryAxis.titleBold` | 真偽 | `false` |  |  |
| タイトル ＞ フォント | `categoryAxis.titleItalic` | 真偽 | `false` |  |  |
| タイトル ＞ フォント | `categoryAxis.titleUnderline` | 真偽 | `false` |  |  |
| タイトル ＞ カラー | `categoryAxis.titleColor` | 色 | `#252423` |  |  |
| レイアウト ＞ カテゴリの最小幅 (px) | `categoryAxis.minCategoryWidth` | 数 | `20` |  |  |
| レイアウト ＞ 初期スクロール位置 | `categoryAxis.scrollStart` | 選択 | `start` | `start`（開始）、`end`（終了） |  |

## Y 軸

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 範囲 ＞ 最小値 | `valueAxis.start` | 文字 |  |  |  |
| 範囲 ＞ 最大値 | `valueAxis.end` | 文字 |  |  |  |
| 範囲 ＞ 対数目盛り | `valueAxis.logarithmic` | 真偽 | `false` |  |  |
| 範囲 ＞ 範囲の反転 | `valueAxis.invertRange` | 真偽 | `false` |  |  |
| 範囲 ＞ 範囲を丸める | `valueAxis.roundRange` | 真偽 | `true` |  |  |
| 範囲 ＞ 目盛りの本数 (目安) | `valueAxis.tickCount` | 文字 |  |  | 空なら自動。数を入れると、その本数以内で切りのいい目盛りにする（数字が重なるなら減らす）。第 2 Y 軸も同じ上限。対数の軸では効かない（10 の累乗で決まる） |
| 値 ＞ 値 | `valueAxis.show` | 真偽 | `true` |  |  |
| 値 ＞ フォント | `valueAxis.fontFamily` | 書式（fontFamily） | `Segoe UI` |  |  |
| 値 ＞ フォント | `valueAxis.fontSize` | 書式（fontSize） | `9` |  |  |
| 値 ＞ フォント | `valueAxis.bold` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `valueAxis.italic` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `valueAxis.underline` | 真偽 | `false` |  |  |
| 値 ＞ カラー | `valueAxis.labelColor` | 色 | `#605E5C` |  |  |
| 値 ＞ 表示単位 | `valueAxis.unitType` | 選択 | `auto` | `auto`（自動）、`0`（なし）、`1`（十）、`2`（百）、`3`（千）、`4`（万）、`5`（十万）、`6`（百万）、`7`（千万）、`8`（億）、`9`（十億）、`10`（百億）、`11`（千億）、`12`（兆） |  |
| 値 ＞ 単位の表記 | `valueAxis.unitNotation` | 選択 | `japanese` | `japanese`（日本語（万・億））、`standard`（英語（K・M・bn）） |  |
| 値 ＞ 軸ラベルに単位を表示 | `valueAxis.showUnitOnAxis` | 真偽 | `false` |  |  |
| 値 ＞ 小数点以下の桁数 | `valueAxis.precision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） |  |
| 値 ＞ 軸の位置を切り替える | `valueAxis.switchPosition` | 真偽 | `false` |  |  |
| タイトル ＞ タイトル | `valueAxis.titleShow` | 真偽 | `true` |  |  |
| タイトル ＞ タイトル テキスト | `valueAxis.titleText` | 文字 |  |  |  |
| タイトル ＞ スタイル | `valueAxis.titleStyle` | 選択 | `showTitleOnly` | `showTitleOnly`（タイトルのみを表示）、`showUnitOnly`（単位のみを表示）、`showBoth`（両方を表示） |  |
| タイトル ＞ フォント | `valueAxis.titleFontFamily` | 書式（fontFamily） | `DIN` |  |  |
| タイトル ＞ フォント | `valueAxis.titleFontSize` | 書式（fontSize） | `12` |  |  |
| タイトル ＞ フォント | `valueAxis.titleBold` | 真偽 | `false` |  |  |
| タイトル ＞ フォント | `valueAxis.titleItalic` | 真偽 | `false` |  |  |
| タイトル ＞ フォント | `valueAxis.titleUnderline` | 真偽 | `false` |  |  |
| タイトル ＞ カラー | `valueAxis.titleColor` | 色 | `#252423` |  |  |
| 単位ラベル ＞ 単位ラベルの表示 | `valueAxis.unitShow` | 真偽 | `true` |  |  |
| 単位ラベル ＞ 単位の追加文字 | `valueAxis.unitText` | 文字 |  |  |  |
| 単位ラベル ＞ 位置 | `valueAxis.unitPosition` | 選択 | `valueAxisTop` | `valueAxisTop`（Y 軸の上 (左上)）、`plotTopRight`（プロット エリアの右上）、`none`（非表示） |  |
| 単位ラベル ＞ スタイル | `valueAxis.unitStyle` | 選択 | `parentheses` | `parentheses`（(百万円)）、`withPrefix`（(単位: 百万円)） |  |
| 単位ラベル ＞ 表示単位（百万など）を付ける | `valueAxis.unitIncludeDisplayUnit` | 真偽 | `true` |  |  |
| 単位ラベル ＞ 単位文字サイズ | `valueAxis.unitFontSize` | 書式（fontSize） |  |  |  |
| 単位ラベル ＞ 単位カラー | `valueAxis.unitColor` | 色 |  |  |  |

## 累計・パレート

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 計算 | `calculation.mode` | 選択 | `none` | `none`（なし）、`cumulative`（累計）、`pareto`（パレート） |  |
| 区切り | `calculation.cumulativeReset` | 選択 | `none` | データで決まる（書式ペインの一覧の値） |  |
| 切り替えボタンを出す | `calculation.cumulativeToggle` | 真偽 | `false` |  |  |
| A と B の境目 (%) | `calculation.boundaryAB` | 数 | `80` |  |  |
| B と C の境目 (%) | `calculation.boundaryBC` | 数 | `95` |  |  |
| ランクで色分け | `calculation.colorByRank` | 真偽 | `true` |  |  |
| A の色 | `calculation.colorA` | 色 | `#118DFF` |  |  |
| B の色 | `calculation.colorB` | 色 | `#74B9FF` |  |  |
| C の色 | `calculation.colorC` | 色 | `#C4E1FF` |  |  |
| 累積比の線の色 | `calculation.ratioColor` | 色 | `#E66C37` |  |  |
| 境目に線を引く | `calculation.showThresholds` | 真偽 | `true` |  |  |
| ランクの帯 | `calculation.showRankBand` | 真偽 | `true` |  |  |
| A の名前 | `calculation.labelA` | 文字 | `A` |  |  |
| B の名前 | `calculation.labelB` | 文字 | `B` |  |  |
| C の名前 | `calculation.labelC` | 文字 | `C` |  |  |

## 第 2 Y 軸

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 表示 | `valueAxis2.show` | 真偽 | `true` |  |  |
| 範囲 ＞ 最小値 | `valueAxis2.start` | 文字 |  |  |  |
| 範囲 ＞ 最大値 | `valueAxis2.end` | 文字 |  |  |  |
| 範囲 ＞ 対数目盛り | `valueAxis2.logarithmic` | 真偽 | `false` |  |  |
| 範囲 ＞ 範囲を丸める | `valueAxis2.roundRange` | 真偽 | `true` |  |  |
| 範囲 ＞ 0 を配置する | `valueAxis2.alignZeros` | 真偽 | `false` |  |  |
| 値 ＞ 値 | `valueAxis2.valueShow` | 真偽 | `true` |  |  |
| 値 ＞ フォント | `valueAxis2.fontFamily` | 書式（fontFamily） | `Segoe UI` |  |  |
| 値 ＞ フォント | `valueAxis2.fontSize` | 書式（fontSize） | `9` |  |  |
| 値 ＞ フォント | `valueAxis2.bold` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `valueAxis2.italic` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `valueAxis2.underline` | 真偽 | `false` |  |  |
| 値 ＞ カラー | `valueAxis2.labelColor` | 色 | `#605E5C` |  |  |
| 値 ＞ 表示単位 | `valueAxis2.unitType` | 選択 | `auto` | `auto`（自動）、`0`（なし）、`1`（十）、`2`（百）、`3`（千）、`4`（万）、`5`（十万）、`6`（百万）、`7`（千万）、`8`（億）、`9`（十億）、`10`（百億）、`11`（千億）、`12`（兆） |  |
| 値 ＞ 単位の表記 | `valueAxis2.unitNotation` | 選択 | `japanese` | `japanese`（日本語（万・億））、`standard`（英語（K・M・bn）） |  |
| 値 ＞ 軸ラベルに単位を表示 | `valueAxis2.showUnitOnAxis` | 真偽 | `false` |  |  |
| 値 ＞ 小数点以下の桁数 | `valueAxis2.precision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） |  |
| タイトル ＞ タイトル | `valueAxis2.titleShow` | 真偽 | `true` |  |  |
| タイトル ＞ タイトル テキスト | `valueAxis2.titleText` | 文字 |  |  |  |
| タイトル ＞ スタイル | `valueAxis2.titleStyle` | 選択 | `showTitleOnly` | `showTitleOnly`（タイトルのみを表示）、`showUnitOnly`（単位のみを表示）、`showBoth`（両方を表示） |  |
| タイトル ＞ フォント | `valueAxis2.titleFontFamily` | 書式（fontFamily） | `DIN` |  |  |
| タイトル ＞ フォント | `valueAxis2.titleFontSize` | 書式（fontSize） | `12` |  |  |
| タイトル ＞ フォント | `valueAxis2.titleBold` | 真偽 | `false` |  |  |
| タイトル ＞ フォント | `valueAxis2.titleItalic` | 真偽 | `false` |  |  |
| タイトル ＞ フォント | `valueAxis2.titleUnderline` | 真偽 | `false` |  |  |
| タイトル ＞ カラー | `valueAxis2.titleColor` | 色 | `#252423` |  |  |
| 単位ラベル ＞ 単位ラベルの表示 | `valueAxis2.unitShow` | 真偽 | `true` |  |  |
| 単位ラベル ＞ 単位の追加文字 | `valueAxis2.unitText` | 文字 |  |  |  |
| 単位ラベル ＞ スタイル | `valueAxis2.unitStyle` | 選択 | `parentheses` | `parentheses`（(百万円)）、`withPrefix`（(単位: 百万円)） |  |
| 単位ラベル ＞ 表示単位（百万など）を付ける | `valueAxis2.unitIncludeDisplayUnit` | 真偽 | `true` |  |  |
| 単位ラベル ＞ 単位文字サイズ | `valueAxis2.unitFontSize` | 書式（fontSize） |  |  |  |
| 単位ラベル ＞ 単位カラー | `valueAxis2.unitColor` | 色 |  |  |  |

## 凡例

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 表示 | `legend.show` | 真偽 | `true` |  |  |
| オプション ＞ 形式 | `legend.form` | 選択 | `standard` | `standard`（標準）、`totals`（表（合計））、`items`（表（項目ごと）） | 表（合計）：グラフの右に系列ごとの合計と構成比。表（項目ごと）：棒の位置にそろえて項目ごとの値（縦棒は下、横棒は右）。連続の日付の軸では月などの期間ごと。表が入らない大きさでは標準 |
| オプション ＞ 合計 | `legend.showTotal` | 真偽 | `true` |  | 凡例をまとめた値の行（横棒の項目ごとの表では列）。率・平均では「全体」と表示する |
| オプション ＞ 階層の合計 | `legend.levelTotals` | 選択 | `nearest` | データで決まる（書式ペインの一覧の値） | X 軸の階層ごとの合計（縦棒は表の下、横棒は表の右）。率・平均では、足さずに Power BI が計算した値を表示する |
| オプション ＞ 比較の並べ方 | `legend.compareLayout` | 選択 | `series` | `series`（凡例ごと）、`layer`（比較ごと） | 凡例ごと：製品 A の実績・予定、製品 B の実績・予定の順。比較ごと：実績の製品 A・製品 B、予定の製品 A・製品 B の順 |
| オプション ＞ 構成比 | `legend.showShare` | 真偽 | `true` |  | 率・平均のように足しても全体にならない値と、負の値があるときは、オンでも表示しない |
| オプション ＞ 位置 | `legend.position` | 選択 | `Top` | `Top`（上詰め (左)）、`TopCenter`（上詰め (中央)）、`TopRight`（上詰め (右)）、`Bottom`（下詰め (左)）、`BottomCenter`（下詰め (中央)）、`BottomRight`（下詰め (右)）、`Left`（左上）、`LeftCenter`（左中央）、`LeftBottom`（左下）、`Right`（右上）、`RightCenter`（右中央）、`RightBottom`（右下） |  |
| オプション ＞ 行数 | `legend.rows` | 選択 | `one` | `one`（1 行）、`two`（2 行） | 上・下に置いた凡例を並べる行の数。入りきらない項目は、この行数ずつページに分けて矢印で送る |
| オプション ＞ 棒の項目 | `legend.showBars` | 真偽 | `true` |  | 凡例に棒（系列）の項目を出す。切ると折れ線の項目だけ |
| オプション ＞ 棒の項目の出し方 | `legend.barItems` | 選択 | `series` | `series`（系列ごと）、`single`（1 つにまとめる） | 系列ごと：系列の色で 1 つずつ。1 つにまとめる：値の名前で灰色の 1 項目（凡例の欄の名前の見出しは出さない） |
| オプション ＞ 折れ線の項目 | `legend.showLines` | 真偽 | `true` |  | 凡例に折れ線の項目を出す。切ると棒の項目だけ |
| オプション ＞ スタイル | `legend.legendMarkerRendering` | 選択 | `lineAndMarker` | `markerCircleDefault`（マーカー（円））、`markerOnly`（マーカー）、`lineOnly`（線）、`lineAndMarker`（線とマーカー） |  |
| オプション ＞ 線の色に合わせる | `legend.matchLineColor` | 真偽 | `false` |  |  |
| オプション ＞ 表示順を反転 | `legend.reverseOrder` | 真偽 | `false` |  |  |
| テキスト ＞ フォント | `legend.fontFamily` | 書式（fontFamily） | `Segoe UI` |  |  |
| テキスト ＞ フォント | `legend.fontSize` | 書式（fontSize） | `10` |  |  |
| テキスト ＞ フォント | `legend.bold` | 真偽 | `false` |  |  |
| テキスト ＞ フォント | `legend.italic` | 真偽 | `false` |  |  |
| テキスト ＞ フォント | `legend.underline` | 真偽 | `false` |  |  |
| テキスト ＞ カラー | `legend.labelColor` | 色 | `#605E5C` |  |  |
| タイトル ＞ タイトル | `legend.titleShow` | 真偽 | `true` |  |  |
| タイトル ＞ タイトル テキスト | `legend.titleText` | 文字 |  |  |  |

## グリッド線

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 横 ＞ 横 | `gridlines.horizontalShow` | 真偽 | `true` |  |  |
| 横 ＞ カラー | `gridlines.horizontalColor` | 色 | `#E1DFDD` |  |  |
| 横 ＞ 透過性 (%) | `gridlines.horizontalTransparency` | 数 | `0` |  |  |
| 横 ＞ 線のスタイル | `gridlines.horizontalStyle` | 選択 | `dotted` | `solid`（実線）、`dashed`（破線）、`dotted`（点線）、`custom`（カスタム） |  |
| 横 ＞ ダッシュ配列 | `gridlines.horizontalDashArray` | 文字 |  |  |  |
| 横 ＞ 幅で拡大縮小 | `gridlines.horizontalScaleWithWidth` | 真偽 | `false` |  |  |
| 横 ＞ ダッシュ キャップ | `gridlines.horizontalDashCap` | 選択 | `none` | `none`（フラット）、`round`（丸）、`square`（四角） |  |
| 横 ＞ 幅 (px) | `gridlines.horizontalWidth` | 数 | `1` |  |  |
| 縦 ＞ 縦 | `gridlines.verticalShow` | 真偽 | `false` |  |  |
| 縦 ＞ 線の位置 | `gridlines.verticalPosition` | 選択 | `categories` | データで決まる（書式ペインの一覧の値） | X 軸に階層を入れたとき、選んだレベルの区切り（年度・四半期の境目など）にだけ引く。階層が無ければカテゴリごと |
| 縦 ＞ カラー | `gridlines.verticalColor` | 色 | `#E1DFDD` |  |  |
| 縦 ＞ 透過性 (%) | `gridlines.verticalTransparency` | 数 | `0` |  |  |
| 縦 ＞ 線のスタイル | `gridlines.verticalStyle` | 選択 | `dotted` | `solid`（実線）、`dashed`（破線）、`dotted`（点線）、`custom`（カスタム） |  |
| 縦 ＞ ダッシュ配列 | `gridlines.verticalDashArray` | 文字 |  |  |  |
| 縦 ＞ 幅で拡大縮小 | `gridlines.verticalScaleWithWidth` | 真偽 | `false` |  |  |
| 縦 ＞ ダッシュ キャップ | `gridlines.verticalDashCap` | 選択 | `none` | `none`（フラット）、`round`（丸）、`square`（四角） |  |
| 縦 ＞ 幅 (px) | `gridlines.verticalWidth` | 数 | `1` |  |  |

## 棒

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| すべて ＞ カラー ＞ 透過性 (%) | `columns.transparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 罫線 | `columns.showBorder` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 棒の色を一致させる | `columns.borderMatchColumn` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ カラー | `columns.borderFill` | 色 | `#605E5C` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 透過性 (%) | `columns.borderTransparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 幅 (px) | `columns.borderWidth` | 数 | `1` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 内側の罫線を非表示 | `columns.borderOutlineOnly` | 真偽 | `false` |  |  |
| （適用先） ＞ カラー ＞ カラー | `columns.fill` | 色 | `#118DFF` |  | 適用先ごとにも書ける（selector）。 |
| 並べ替え ＞ カテゴリを値順で並べ替え | `columns.sortByValue` | 真偽 | `false` |  |  |
| 並べ替え ＞ カテゴリの順序を逆にする | `columns.reverseOrder` | 真偽 | `false` |  |  |
| 並べ替え ＞ 凡例を値順で並べ替え | `columns.seriesSortByValue` | 真偽 | `false` |  |  |
| 並べ替え ＞ 凡例の順序を逆にする | `columns.seriesReverseOrder` | 真偽 | `false` |  |  |
| 並べ替え ＞ 凡例の積み上げ順を逆にする | `columns.reverseStackOrder` | 真偽 | `false` |  |  |
| レイアウト ＞ 外側のパディング (%) | `columns.outerPadding` | 数 |  |  |  |
| レイアウト ＞ カテゴリ間のスペース (%) | `columns.categorySpacing` | 数 | `20` |  |  |
| レイアウト ＞ 系列間のスペース (%) | `columns.seriesSpacing` | 数 | `0` |  |  |
| レイアウト ＞ 重複 | `columns.overlap` | 真偽 | `false` |  |  |
| レイアウト ＞ 重複を反転する | `columns.overlapReverse` | 真偽 | `false` |  |  |
| レイアウト ＞ 系列間のスペース (px) | `columns.stackedSpacing` | 数 | `0` |  |  |
| レイアウト ＞ 系列の展開 | `columns.stackedExplode` | 真偽 | `false` |  |  |
| レイアウト ＞ 最大幅 (px) | `columns.maxBarWidth` | 数 | `0` |  |  |
| レイアウト ＞ 角丸 (px) | `columns.cornerRadius` | 数 | `0` |  |  |
| 積む柱 ＞ （メジャーの名前） | `columns.stackOnto` | 選択 |  | データで決まる（書式ペインの一覧の値） | メジャーごと（selector）。 |
| 積む柱 ＞ マイナスは最初の柱に積む | `columns.stackLossToFirst` | 真偽 | `true` |  |  |
| その他にまとめる ＞ 上位の件数 | `columns.otherCount` | 数 | `0` |  |  |
| その他にまとめる ＞ 名前 | `columns.otherLabel` | 文字 | `その他` |  |  |
| その他にまとめる ＞ 色 | `columns.otherFill` | 色 | `#A0A0A0` |  |  |

## リボン

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| リボン | `ribbons.show` | 真偽 | `false` |  |  |
| カラー ＞ データ系列の色を一致させる | `ribbons.matchSeriesColor` | 真偽 | `true` |  |  |
| カラー ＞ カラー | `ribbons.fill` | 色 | `#C8C6C4` |  |  |
| カラー ＞ 透過性 (%) | `ribbons.transparency` | 数 | `30` |  |  |
| 罫線 ＞ 罫線 | `ribbons.borderShow` | 真偽 | `false` |  |  |
| 罫線 ＞ リボンの色を合わせる | `ribbons.borderMatchRibbon` | 真偽 | `false` |  |  |
| 罫線 ＞ カラー | `ribbons.borderFill` | 色 | `#605E5C` |  |  |
| 罫線 ＞ 透過性 (%) | `ribbons.borderTransparency` | 数 | `0` |  |  |
| 罫線 ＞ 幅 (px) | `ribbons.borderWidth` | 数 | `1` |  |  |
| レイアウト ＞ 積む順 | `ribbons.order` | 選択 | `legend` | `legend`（凡例の順）、`value`（値の大きい順） |  |
| レイアウト ＞ リボンと棒の間のスペース (%) | `ribbons.spacing` | 数 | `0` |  |  |

## 比較

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 比較 | `compare.show` | 真偽 | `true` |  |  |
| 手前にする値 | `compare.order` | 選択 | `lastFront` | `lastFront`（並びの最後の値）、`firstFront`（並びの最初の値） |  |
| 手前にする値の名前 | `compare.frontValue` | 文字 |  |  |  |
| 重なり (%) | `compare.overlap` | 数 | `60` |  |  |
| 手前の棒 | `compare.direction` | 選択 | `rightFront` | `rightFront`（右（横棒は下））、`leftFront`（左（横棒は上）） |  |
| いちばん奥の不透明度 (%) | `compare.backOpacity` | 数 | `30` |  |  |
| 輪郭線 | `compare.outline` | 真偽 | `false` |  |  |
| 凡例に出す | `compare.showInLegend` | 真偽 | `true` |  |  |

## X 軸の定数線

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| X 軸の定数線 | `categoryLine.show` | 真偽 | `true` |  |  |
| 線 ＞ 線を引く場所 | `categoryLine.position` | 選択 | `before` | `before`（カテゴリの前）、`center`（カテゴリの中央）、`after`（カテゴリの後ろ） |  |
| 線 ＞ カラー | `categoryLine.color` | 色 | `#605E5C` |  |  |
| 線 ＞ 透過性 (%) | `categoryLine.transparency` | 数 | `0` |  |  |
| 線 ＞ 線のスタイル | `categoryLine.lineStyle` | 選択 | `dashed` | `solid`（実線）、`dashed`（破線）、`dotted`（点線）、`custom`（カスタム） |  |
| 線 ＞ ダッシュ配列 | `categoryLine.dashArray` | 文字 |  |  |  |
| 線 ＞ 幅で拡大縮小 | `categoryLine.scaleWithWidth` | 真偽 | `true` |  |  |
| 線 ＞ ダッシュ キャップ | `categoryLine.dashCap` | 選択 | `none` | `none`（フラット）、`round`（丸）、`square`（四角） |  |
| 線 ＞ 幅 (px) | `categoryLine.width` | 数 | `1` |  |  |
| 線 ＞ 位置 | `categoryLine.layer` | 選択 | `front` | `back`（背面）、`front`（前面） |  |
| 網掛け領域 ＞ 網掛け領域 | `categoryLine.shadeShow` | 真偽 | `false` |  |  |
| 網掛け領域 ＞ 位置 | `categoryLine.shadeRegion` | 選択 | `before` | `before`（線より前）、`after`（線より後ろ） |  |
| 網掛け領域 ＞ 線の色を一致させる | `categoryLine.shadeMatchLine` | 真偽 | `false` |  |  |
| 網掛け領域 ＞ カラー | `categoryLine.shadeColor` | 色 | `#E1DFDD` |  |  |
| 網掛け領域 ＞ 透過性 (%) | `categoryLine.shadeTransparency` | 数 | `40` |  |  |
| データ ラベル ＞ データ ラベル | `categoryLine.labelShow` | 真偽 | `true` |  |  |
| データ ラベル ＞ 水平方向の位置 | `categoryLine.labelHorizontal` | 選択 | `right` | `left`（左へ移動）、`right`（右へ移動） |  |
| データ ラベル ＞ 縦位置 | `categoryLine.labelVertical` | 選択 | `top` | `top`（上）、`bottom`（下） |  |
| データ ラベル ＞ スタイル | `categoryLine.labelText` | 選択 | `value` | `value`（データ値）、`name`（名前）、`both`（両方） |  |
| データ ラベル ＞ カラー | `categoryLine.labelColor` | 色 | `#605E5C` |  |  |
| データ ラベル ＞ テキストのサイズ | `categoryLine.labelFontSize` | 数 | `9` |  |  |
| データ ラベル ＞ ラベルの重なりを避ける | `categoryLine.labelAvoidOverlap` | 真偽 | `true` |  |  |

## Y 軸の定数線

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| Y 軸の定数線 | `valueLine.show` | 真偽 | `true` |  |  |
| 線 ＞ 値 | `valueLine.value` | 文字 |  |  |  |
| 線 ＞ 名前 | `valueLine.name` | 文字 |  |  |  |
| 線 ＞ 軸 | `valueLine.axis` | 選択 | `primary` | `primary`（Y 軸）、`secondary`（第 2 Y 軸） |  |
| 線 ＞ 軸を線に合わせて広げる | `valueLine.extendAxis` | 真偽 | `false` |  |  |
| 線 ＞ カラー | `valueLine.color` | 色 | `#605E5C` |  |  |
| 線 ＞ 透過性 (%) | `valueLine.transparency` | 数 | `0` |  |  |
| 線 ＞ 線のスタイル | `valueLine.lineStyle` | 選択 | `dashed` | `solid`（実線）、`dashed`（破線）、`dotted`（点線）、`custom`（カスタム） |  |
| 線 ＞ ダッシュ配列 | `valueLine.dashArray` | 文字 |  |  |  |
| 線 ＞ 幅で拡大縮小 | `valueLine.scaleWithWidth` | 真偽 | `true` |  |  |
| 線 ＞ ダッシュ キャップ | `valueLine.dashCap` | 選択 | `none` | `none`（フラット）、`round`（丸）、`square`（四角） |  |
| 線 ＞ 幅 (px) | `valueLine.width` | 数 | `1` |  |  |
| 線 ＞ 位置 | `valueLine.layer` | 選択 | `front` | `back`（背面）、`front`（前面） |  |
| 網掛け領域 ＞ 網掛け領域 | `valueLine.shadeShow` | 真偽 | `false` |  |  |
| 網掛け領域 ＞ 位置 | `valueLine.shadeRegion` | 選択 | `below` | `below`（値より小さい側）、`above`（値より大きい側） |  |
| 網掛け領域 ＞ 線の色を一致させる | `valueLine.shadeMatchLine` | 真偽 | `false` |  |  |
| 網掛け領域 ＞ カラー | `valueLine.shadeColor` | 色 | `#E1DFDD` |  |  |
| 網掛け領域 ＞ 透過性 (%) | `valueLine.shadeTransparency` | 数 | `40` |  |  |
| データ ラベル ＞ データ ラベル | `valueLine.labelShow` | 真偽 | `true` |  |  |
| データ ラベル ＞ 水平方向の位置 | `valueLine.labelHorizontal` | 選択 | `left` | `left`（左へ移動）、`right`（右へ移動） |  |
| データ ラベル ＞ 縦位置 | `valueLine.labelVertical` | 選択 | `top` | `top`（上）、`bottom`（下） |  |
| データ ラベル ＞ スタイル | `valueLine.labelText` | 選択 | `value` | `value`（データ値）、`name`（名前）、`both`（両方） |  |
| データ ラベル ＞ カラー | `valueLine.labelColor` | 色 | `#605E5C` |  |  |
| データ ラベル ＞ テキストのサイズ | `valueLine.labelFontSize` | 数 | `9` |  |  |
| データ ラベル ＞ 小数点以下桁数の値 | `valueLine.labelPrecision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） |  |
| データ ラベル ＞ ラベルの重なりを避ける | `valueLine.labelAvoidOverlap` | 真偽 | `true` |  |  |

## 線

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| すべて ＞ すべての系列に表示 | `lines.show` | 真偽 | `true` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 累計に含める | `lines.includeCumulative` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 線のスタイル | `lines.lineStyle` | 選択 | `solid` | `solid`（実線）、`dashed`（破線）、`dotted`（点線）、`custom`（カスタム） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ ダッシュ配列 | `lines.dashArray` | 文字 |  |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 幅で拡大縮小 | `lines.scaleWithWidth` | 真偽 | `true` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ ダッシュ キャップ | `lines.dashCap` | 選択 | `none` | `none`（フラット）、`round`（丸）、`square`（四角） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 結合の種類 | `lines.lineJoin` | 選択 | `round` | `miter`（マイター）、`round`（ラウンド）、`bevel`（ベベル） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 幅 (px) | `lines.width` | 数 | `3` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 透過性 (%) | `lines.transparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 補間の種類 | `lines.interpolation` | 選択 | `linear` | `linear`（線形）、`smooth`（スムーズ）、`step`（ステップ） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ スムーズの種類 | `lines.smoothing` | 選択 | `monotone` | `monotone`（モノトーン）、`cardinal`（カーディナル） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ テンション (%) | `lines.tension` | 数 | `60` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ ステップの位置 | `lines.stepPosition` | 選択 | `center` | `before`（次の値より前）、`center`（中央）、`after`（次の値より後） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 段のつなぎを表示 | `lines.stepConnect` | 真偽 | `true` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 段の幅 | `lines.stepWidth` | 選択 | `step` | `step`（カテゴリの間隔）、`bar`（棒の幅） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 空白の値 | `lines.blanks` | 選択 | `break` | `break`（線を切る）、`connect`（前後をつなぐ） | 折れ線の値が空白のカテゴリで、線を切るか、前後の点をつなぐか。すべての線に効く（パレートの累積比の線は除く） |
| すべて ＞ 書式 | `lines.formatMode` | 選択 | `auto` | `auto`（自動）、`percent`（パーセント）、`custom`（カスタム書式） | 適用先ごとにも書ける（selector）。ツールヒントの書式。自動は、率の分子・分母の線ならパーセント、それ以外はメジャーの書式。1 本目の線がパーセントなら、第 2 Y 軸の目盛りもパーセントにする |
| すべて ＞ カスタム書式 | `lines.customFormat` | 文字 |  |  | 適用先ごとにも書ける（selector）。 |
| （適用先） ＞ カラー | `lines.fill` | 色 |  |  | 適用先ごとにだけ書く（selector）。 |
| （適用先） ＞ 軸 | `lines.axis` | 選択 |  | データで決まる（書式ペインの一覧の値） | 適用先ごとにだけ書く（selector）。この線を載せる値の軸。自動は「第 2 Y 軸」の表示に従う（保存が無ければ、棒と範囲が近ければ棒と同じ軸） |

## 網掛け領域

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 網掛け領域 | `areas.show` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| カラー ＞ 線の色を一致させる | `areas.matchLineColor` | 真偽 | `true` |  |  |
| カラー ＞ カラー | `areas.fill` | 色 | `#118DFF` |  |  |
| カラー ＞ 領域の透過性 (%) | `areas.transparency` | 数 | `60` |  |  |

## マーカー

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| すべて ＞ オプション ＞ すべてのカテゴリに表示 | `markers.show` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ シェイプ ＞ 型 | `markers.shape` | 選択 | `circle` | `circle`（● 円）、`square`（■ 正方形）、`diamond`（◆ ひし形）、`triangle`（▲ 三角形）、`cross`（× バツ）、`shortDash`（- 短いダッシュ）、`longDash`（― 長いダッシュ）、`plus`（＋ プラス） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ シェイプ ＞ サイズ (px) | `markers.size` | 数 | `5` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ シェイプ ＞ 回転 | `markers.rotation` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ カラー ＞ カラー | `markers.color` | 色 |  |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ カラー ＞ 透過性 (%) | `markers.transparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 罫線 | `markers.borderShow` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 線の色を一致させる | `markers.borderMatchLine` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ カラー | `markers.borderFill` | 色 | `#605E5C` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 透過性 (%) | `markers.borderTransparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 罫線 ＞ 幅 (px) | `markers.borderWidth` | 数 | `1` |  | 適用先ごとにも書ける（selector）。 |

## データ ラベル

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 表示 | `dataLabels.show` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ オプション ＞ 方向 | `dataLabels.orientation` | 選択 | `horizontal` | `horizontal`（横）、`vertical`（縦） |  |
| すべて ＞ オプション ＞ 位置 | `dataLabels.position` | 選択 | `auto` | `auto`（自動）、`insideTop`（内側上）、`outsideEnd`（外側上）、`insideCenter`（内側中央）、`insideBottom`（内側下） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ オプション ＞ オーバーフロー テキスト | `dataLabels.overflow` | 真偽 | `false` |  |  |
| すべて ＞ オプション ＞ ラベルの表示を最適化 | `dataLabels.optimizeLabelDisplay` | 真偽 | `false` |  | 切り捨てと幅の制限を使用して可読性を高める |
| すべて ＞ オプション ＞ 最大幅 (px) | `dataLabels.labelMaxWidth` | 数 | `200` |  |  |
| すべて ＞ タイトル ＞ タイトル | `dataLabels.titleShow` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ コンテンツ | `dataLabels.titleContent` | 選択 | `seriesName` | `seriesName`（系列名）、`custom`（カスタム（ラベルのタイトル）） |  |
| すべて ＞ タイトル ＞ フォント | `dataLabels.titleFontFamily` | 書式（fontFamily） | `Segoe UI` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ フォント | `dataLabels.titleFontSize` | 書式（fontSize） | `9` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ フォント | `dataLabels.titleBold` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ フォント | `dataLabels.titleItalic` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ フォント | `dataLabels.titleUnderline` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ カラー | `dataLabels.titleColor` | 色 |  |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ 透過性 (%) | `dataLabels.titleTransparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ タイトル ＞ 表示単位 | `dataLabels.titleUnitType` | 選択 | `auto` | `auto`（自動）、`0`（なし）、`1`（十）、`2`（百）、`3`（千）、`4`（万）、`5`（十万）、`6`（百万）、`7`（千万）、`8`（億）、`9`（十億）、`10`（百億）、`11`（千億）、`12`（兆） |  |
| すべて ＞ タイトル ＞ 小数点以下の桁数 | `dataLabels.titlePrecision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） |  |
| すべて ＞ タイトル ＞ 空白の表示方法 | `dataLabels.titleShowBlankAs` | 文字 |  |  |  |
| すべて ＞ 値 ＞ 値 | `dataLabels.valueShow` | 真偽 | `true` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `dataLabels.fontFamily` | 書式（fontFamily） | `Segoe UI` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `dataLabels.fontSize` | 書式（fontSize） | `9` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `dataLabels.bold` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `dataLabels.italic` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `dataLabels.underline` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ カラー | `dataLabels.color` | 色 |  |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ 透過性 (%) | `dataLabels.transparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ 表示単位 | `dataLabels.unitType` | 選択 | `auto` | `auto`（Y 軸と同じ）、`0`（なし）、`1`（十）、`2`（百）、`3`（千）、`4`（万）、`5`（十万）、`6`（百万）、`7`（千万）、`8`（億）、`9`（十億）、`10`（百億）、`11`（千億）、`12`（兆） | 棒のラベルに効く。折れ線のラベルは、線を描く軸の表示単位のまま |
| すべて ＞ 値 ＞ 小数点以下の桁数 | `dataLabels.precision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ マイナス | `dataLabels.negativeStyle` | 選択 | `minus` | `minus`（-1,234）、`triangle`（▲1,234）、`whiteTriangle`（△1,234）、`parentheses`（(1,234)） |  |
| すべて ＞ 値 ＞ 0 | `dataLabels.zeroStyle` | 選択 | `zero` | `zero`（0）、`plusMinus`（±0）、`dash`（-） |  |
| すべて ＞ 値 ＞ 丸めて 0 のマイナスに符号 | `dataLabels.negativeZero` | 真偽 | `true` |  |  |
| すべて ＞ 値 ＞ 符号の色 | `dataLabels.toneMode` | 選択 | `none` | `none`（色なし）、`bad`（マイナスだけ）、`both`（プラスとマイナス） | 棒の外のラベルと、背景を付けたラベルに効く。棒の中のラベルは、棒の色に合わせて読める色を自動で選ぶ |
| すべて ＞ 値 ＞ プラスの色 | `dataLabels.positiveColor` | 色 | `#1AAB40` |  |  |
| すべて ＞ 値 ＞ マイナスの色 | `dataLabels.negativeColor` | 色 | `#D64554` |  |  |
| すべて ＞ 値 ＞ 空白の表示方法 | `dataLabels.valueShowBlankAs` | 文字 |  |  |  |
| すべて ＞ 詳細 ＞ 詳細 | `dataLabels.detailShow` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ コンテンツ | `dataLabels.detailContent` | 選択 | `percentOfTotal` | `percentOfTotal`（全体に対する割合）、`custom`（カスタム（ラベルの詳細）） |  |
| すべて ＞ 詳細 ＞ フォント | `dataLabels.detailFontFamily` | 書式（fontFamily） | `Segoe UI` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ フォント | `dataLabels.detailFontSize` | 書式（fontSize） | `9` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ フォント | `dataLabels.detailBold` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ フォント | `dataLabels.detailItalic` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ フォント | `dataLabels.detailUnderline` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ カラー | `dataLabels.detailColor` | 色 |  |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ 透過性 (%) | `dataLabels.detailTransparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 詳細 ＞ 表示単位 | `dataLabels.detailUnitType` | 選択 | `auto` | `auto`（自動）、`0`（なし）、`1`（十）、`2`（百）、`3`（千）、`4`（万）、`5`（十万）、`6`（百万）、`7`（千万）、`8`（億）、`9`（十億）、`10`（百億）、`11`（千億）、`12`（兆） |  |
| すべて ＞ 詳細 ＞ 小数点以下の桁数 | `dataLabels.detailPrecision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） |  |
| すべて ＞ 詳細 ＞ 空白の表示方法 | `dataLabels.detailShowBlankAs` | 文字 |  |  |  |
| すべて ＞ 背景 ＞ 背景 | `dataLabels.backgroundShow` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 背景 ＞ カラー | `dataLabels.backgroundColor` | 色 | `#000000` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 背景 ＞ 透過性 (%) | `dataLabels.backgroundTransparency` | 数 | `90` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ レイアウト ＞ レイアウト | `dataLabels.labelContentLayout` | 選択 | `multiLine` | `multiLine`（複数行）、`singleLine`（単一行） | 適用先ごとにも書ける（selector）。 |
| すべて ＞ レイアウト ＞ 水平方向の配置 | `dataLabels.horizontalAlignment` | 書式（alignment） | `center` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 文字の縁 ＞ 文字の縁 | `dataLabels.haloShow` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 文字の縁 ＞ カラー | `dataLabels.haloColor` | 色 | `#FFFFFF` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 文字の縁 ＞ 幅 (px) | `dataLabels.haloWidth` | 数 | `3` |  | 適用先ごとにも書ける（selector）。 |
| （適用先） ＞ オプション ＞ 位置 | `dataLabels.linePosition` | 選択 |  | データで決まる（書式ペインの一覧の値） | 適用先ごとにだけ書く（selector）。 |

## 系列ラベル

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 系列ラベル | `seriesLabels.show` | 真偽 | `false` |  |  |
| すべて ＞ オプション ＞ 幅 (%) | `seriesLabels.width` | 文字 |  |  |  |
| すべて ＞ オプション ＞ 位置 | `seriesLabels.position` | 選択 | `right` | `left`（左へ移動）、`right`（右へ移動） |  |
| すべて ＞ 値 ＞ フォント | `seriesLabels.fontFamily` | 書式（fontFamily） | `Segoe UI` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `seriesLabels.fontSize` | 書式（fontSize） | `9` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `seriesLabels.bold` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `seriesLabels.italic` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ フォント | `seriesLabels.underline` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ データ系列の色を一致させる | `seriesLabels.matchSeriesColor` | 真偽 | `true` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ カラー | `seriesLabels.color` | 色 | `#605E5C` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ 透過性 (%) | `seriesLabels.transparency` | 数 | `0` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 値 ＞ 右端での折り返し | `seriesLabels.wrap` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 背景 ＞ 背景 | `seriesLabels.backgroundShow` | 真偽 | `true` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 背景 ＞ データ系列の色を一致させる | `seriesLabels.backgroundMatchSeriesColor` | 真偽 | `false` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 背景 ＞ カラー | `seriesLabels.backgroundColor` | 色 | `#000000` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 背景 ＞ 透過性 (%) | `seriesLabels.backgroundTransparency` | 数 | `90` |  | 適用先ごとにも書ける（selector）。 |
| すべて ＞ 引き出し線 ＞ 引き出し線 | `seriesLabels.leaderShow` | 真偽 | `true` |  |  |
| すべて ＞ 引き出し線 ＞ 最大オフセット (%) | `seriesLabels.leaderMaxOffset` | 数 | `10` |  |  |
| すべて ＞ 引き出し線 ＞ カラー | `seriesLabels.leaderColor` | 色 | `#A0A0A0` |  |  |
| すべて ＞ 引き出し線 ＞ 透過性 (%) | `seriesLabels.leaderTransparency` | 数 | `0` |  |  |
| すべて ＞ 引き出し線 ＞ 線のスタイル | `seriesLabels.leaderLineStyle` | 選択 | `solid` | `solid`（実線）、`dashed`（破線）、`dotted`（点線） |  |
| すべて ＞ 引き出し線 ＞ 幅 (px) | `seriesLabels.leaderWidth` | 数 | `1` |  |  |
| （適用先） ＞ オプション ＞ このシリーズに表示 | `seriesLabels.seriesShow` | 真偽 |  |  | 適用先ごとにだけ書く（selector）。 |

## 合計ラベル

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 表示 | `totalLabels.show` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `totalLabels.fontFamily` | 書式（fontFamily） | `Segoe UI` |  |  |
| 値 ＞ フォント | `totalLabels.fontSize` | 書式（fontSize） | `9` |  |  |
| 値 ＞ フォント | `totalLabels.bold` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `totalLabels.italic` | 真偽 | `false` |  |  |
| 値 ＞ フォント | `totalLabels.underline` | 真偽 | `false` |  |  |
| 値 ＞ カラー | `totalLabels.color` | 色 | `#605E5C` |  |  |
| 値 ＞ 表示単位 | `totalLabels.unitType` | 選択 | `auto` | `auto`（自動）、`0`（なし）、`1`（十）、`2`（百）、`3`（千）、`4`（万）、`5`（十万）、`6`（百万）、`7`（千万）、`8`（億）、`9`（十億）、`10`（百億）、`11`（千億）、`12`（兆） |  |
| 値 ＞ 小数点以下の桁数 | `totalLabels.precision` | 選択 | `auto` | `auto`（自動）、`0`（0）、`1`（1）、`2`（2）、`3`（3） |  |
| 値 ＞ 正と負の分割 | `totalLabels.splitPositiveNegative` | 真偽 | `false` |  |  |
| 背景 ＞ 背景 | `totalLabels.backgroundShow` | 真偽 | `false` |  |  |
| 背景 ＞ カラー | `totalLabels.backgroundColor` | 色 | `#000000` |  |  |
| 背景 ＞ 透過性 (%) | `totalLabels.backgroundTransparency` | 数 | `90` |  |  |
| 文字の縁 ＞ 文字の縁 | `totalLabels.haloShow` | 真偽 | `false` |  |  |
| 文字の縁 ＞ カラー | `totalLabels.haloColor` | 色 | `#FFFFFF` |  |  |
| 文字の縁 ＞ 幅 (px) | `totalLabels.haloWidth` | 数 | `3` |  |  |

## プロットエリアの背景

| 書式ペイン | キー | 型 | 既定 | 選べる値 | 説明 |
|---|---|---|---|---|---|
| 背景色 | `plotArea.backgroundColor` | 色 |  |  |  |
| 透過性 (%) | `plotArea.backgroundColorTransparency` | 数 | `0` |  |  |

## 書式ペインに出ないキー

ビジュアルが自分で保存する値（見る人の操作）や、前の版の置き場所を読むために残しているキー。capabilities.json の表示名を載せる。意味は SKILL.md。

| キー | 型 | capabilities の表示名 |
|---|---|---|
| `columns.chartType` | 選択 | グラフの種類 |
| `columns.orientation` | 選択 | 向き |
| `legend.showTitle` | 真偽 | タイトル（テーマの値） |
| `categoryAxis.maxMarginFactor` | 数 | 高さの最大値（テーマの値） |
| `categoryAxis.showAxisTitle` | 真偽 | タイトル（テーマの値） |
| `categoryAxis.gridlineShow` | 真偽 | グリッド線（テーマの値） |
| `categoryAxis.gridlineColor` | 色 | グリッド線の色（テーマの値） |
| `categoryAxis.gridlineStyle` | 選択 | グリッド線の線種（テーマの値） |
| `categoryAxis.gridlineThickness` | 数 | グリッド線の幅（テーマの値） |
| `valueAxis.showAxisTitle` | 真偽 | タイトル（テーマの値） |
| `valueAxis.gridlineShow` | 真偽 | グリッド線（テーマの値） |
| `valueAxis.gridlineColor` | 色 | グリッド線の色（テーマの値） |
| `valueAxis.gridlineStyle` | 選択 | グリッド線の線種（テーマの値） |
| `valueAxis.gridlineThickness` | 数 | グリッド線の幅（テーマの値） |
| `visualState.cumulative` | 文字 | 累計 (閲覧者) |
| `visualState.cumulativeBase` | 文字 | 累計 (押したときの書式) |
| `visualState.cumulativeReset` | 文字 | 区切り (閲覧者) |
| `visualState.cumulativeResetBase` | 文字 | 区切り (選んだときの書式) |
| `subTotals.rowSubtotals` | 真偽 |  |
| `subTotals.perRowLevel` | 真偽 |  |
| `subTotals.columnSubtotals` | 真偽 |  |
| `subTotals.perColumnLevel` | 真偽 |  |
| `subTotals.levelSubtotalEnabled` | 真偽 |  |

