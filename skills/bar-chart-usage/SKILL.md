---
name: bar-chart-usage
description: Power BI のカスタム ビジュアル「棒グラフ by itoken lab」（棒グラフ・折れ線との複合・パレート図）の入ったレポートを、PBIP の visual.json で修正するとき、グラフの見え方が意図どおりか不具合かを見分けるときに読む。フィールドの欄の選び方、設定のキーと適用先の書き方、意図した見た目、よくある目的ごとの書き方、できないこと。
---

# 棒グラフ by itoken lab の使い方

この手引きは 棒グラフ by itoken lab の版 1.36.21.0 に合わせてある。ビジュアルの版が違う場合は、同じ版の手引きを使用する。

## 進め方

- 書式ペインの設定は、visual.json の `visual.objects` に保存される。すべてのキー、既定値、選べる値、書式ペインでの場所は [reference.md](reference.md)。記載の無いキーは書いても効かない。キーを推測で作成しない。
- 値の書き方（`'文字'`・`true`・`12D`・色）は reference.md の「書き方」。表示単位や小数点以下の桁数のように数字に見える選択肢も、`'8'` のように文字で書く。
- グラフの形は、書式の設定だけでなく、どの欄にフィールドを配置するかで決まる。先に下の「フィールドの欄の選び方」を確認する。
- 書式ペインで選択すれば済むことは、書式ペインで選択する方が確実。visual.json を修正するのは、まとめて変更するときと、書式ペインを開けないとき。
- visual.json を修正したら、Power BI Desktop でレポートを開き直して確認する。開いたまま書き換えても読み込まれない。
- 表示が想定と違うときは、修正する前に下の「意図した見た目」を読む。不具合に見えて、意図した動作のことが多い。

## フィールドの欄の選び方

欄のキーと説明の一覧は reference.md の「フィールドの欄」。グラフの種類は、`chart.chartType`（集合・積み上げ・100% 積み上げ）と `chart.orientation`（縦棒・横棒）で切り替える。

| 作成するもの | 配置 |
|---|---|
| 系列に分けた棒 | `series` に列を 1 つ。または `measure` にメジャーを 2 つ以上 |
| 棒と折れ線の複合 | `measure` に棒の値、`lineMeasure` に折れ線の値 |
| 折れ線だけ | `measure` を空にして `lineMeasure` だけ |
| 横棒に目標のマーカー | 横棒にして、`lineMeasure` に目標 |
| 実績の後ろに予定・見通しを重ねる（メジャーが別） | `measure` に実績、`compare` に予定・見通し（4 つまで） |
| 実績の後ろに予定・見通しを重ねる（1 列に縦に並ぶ） | `compareBy` にその列。`compare` とは併用できない |
| 収入と支出のように、メジャーごとの棒を並べて中を科目で積む | 積み上げにして、`measure` にメジャーを 2 つ以上、`series` に科目 |
| 目標・上限の線 | 決まった数なら `valueLine.value`、メジャーなら `valueLine` の欄 |
| 年度の境目などの縦線 | `categoryLine` の欄に、線を引くカテゴリでだけ値を返すメジャー |
| データで決めた色 | `dataColor` に、色の文字（`#1AAB40` など）を返すメジャーか列 |

`series` を配置しても、`measure` には 2 つ以上配置できる。積み上げ・100% 積み上げでは、上の表のとおりメジャーごとに棒を並べ、その中を凡例の値で積み上げる。集合（既定）では積み上げず、凡例の値とメジャーの組ごとに棒を並べる。

## 設定の適用先（系列・カテゴリ・メジャーごとの設定）

色、データ ラベル、線などは、`selector` を付けた要素に書くと 1 つの系列やカテゴリだけに効く。`selector` の無い要素が、書式ペインの「すべて」。適用先ごとの値が「すべて」より優先する。どのキーに書けるかは、reference.md の説明の列の「適用先ごと」。

| 適用先 | `selector` |
|---|---|
| 凡例の値（系列） | `data` に、凡例の列と値の比較（下の「1 つの系列の色を変更する」の例） |
| カテゴリ（系列が 1 つのとき） | 凡例の値と同じ形。列は `category` に配置した列 |
| メジャー（凡例が無く、値が 2 つ以上のときの系列。折れ線） | `{ "metadata": "テーブル.メジャー" }`。値は、そのフィールドの `queryRef`（集計した列なら `Sum(テーブル.列)`） |

- 棒の色（`columns.fill`）は、系列が 1 つなら `selector` 無しで全体に効く。系列が 2 つ以上のときは、系列ごとに `selector` を付けて書く。`selector` 無しの色は効かない。
- 折れ線の色は `columns.fill` ではなく `lines.fill`。必ず線ごとに `selector` を付ける。
- `dataColor` の欄で決めた色は、書式の色より優先する。

## 意図した見た目（不具合と取り違えやすいもの）

- **目盛りに単位が付かず、軸の左上に (億円) のように 1 回だけ出る。** 目盛りを数字だけにするための既定の動作。目盛りに付ける場合は `valueAxis.showUnitOnAxis` を `true`。
- **横棒で「折れ線の値」が線にならず、マーカーだけになる。** 横棒のカテゴリは順番に意味の無いもの（部門・製品など）が多いため。線を表示する場合は `lines.show` を `true`。
- **折れ線が右の第 2 Y 軸に出る、または出ない。** 棒と値の大きさが近ければ左の軸を共有し、大きく違えば右の軸を使う、と自動で決める。固定する場合は `valueAxis2.show`、線ごとに決める場合は `lines.axis`。
- **凡例で分けたのに、折れ線が 1 本だけ。** 折れ線は、凡例をまとめたカテゴリ全体の値で描画する。凡例の値ごとの線にするには、`measure` を空にして `lineMeasure` に 1 つだけ配置する。
- **後ろの棒が薄い、データ ラベルが手前の棒にしか出ない。** 比較（`compare`・`compareBy`）の動作。濃さは `compare.backOpacity`。比較のあいだはリボンを描画しない。パレートと、棒の無い折れ線だけのときは重ねない。
- **パレートで、並べ替えの設定が効かない。** パレートは常に値の大きい順。値が 0 以下のカテゴリは最後に並び、累積比に含めない。
- **100% 積み上げのデータ ラベルが値ではなく割合になる。** 100% 積み上げの既定。値を出す場合は `dataLabels.valueShow` を `true`、割合を消す場合は `dataLabels.detailShow` を `false`。
- **左上に「FY26 ＞ H1」のような文字が出る。** ドリルダウンした位置の表示。`chart.drillPathShow` で消せる。
- **Y 軸の定数線が出ない。** 軸の範囲の外の値には線を引かない。軸を広げる場合は `valueLine.extendAxis` を `true`。
- **累計の設定にしたのに、月ごとの値で表示される（またはその逆）。** 閲覧者が切り替えボタンで変更した状態が `visualState` に保存されている。書式の累計の設定を変更すると、保存された状態は破棄される。`visualState` は直接書かない。
- **軸のタイトル、グリッド線、凡例の位置が reference.md の既定と違う。** 保存していない項目は、レポートのテーマの値に従う。
- **凡例の項目を絞り込んだままページを移動して戻ると、系列の色が変わる。** 残った系列がテーマの 1 番目の色になる。絞り込んだ状態のページを最初に開いたときも同じ。絞り込みを解除すると元の色に戻る。常に同じ色にする場合は、系列ごとに `columns.fill` を書く（「1 つの系列の色を変更する」の例）。
- **`legend.form` を `'totals'` にしたのに、標準の凡例のまま。** 表（合計）と、X 軸の種類が連続のときの表（項目ごと）は、Power BI から全体の値を受け取ってから表示する。階層の合計と、横棒のいちばん下の行も同じ値を使う。visual.json に書く場合は `subTotals.rowSubtotals` も `true` にする。書式ペインで形式を変更したときは自動で保存される。書き忘れた場合は、編集モードで凡例の書式をどれか変更すると保存される。ビジュアルが小さくて表が入らないときと、パレートの表（合計）も標準の凡例になる。
- **日次のデータで、下の表が横スクロールになる。** X 軸の種類を連続（`categoryAxis.axisKind` を `'continuous'`）にすると、棒は 1 日ずつのまま、表は月などの期間の合計になる。率や平均は、全体・最新・最大・最小になる。
- **四半期などの合計が表に出ない。** X 軸に階層を入れて展開すると、表（項目ごと）に 1 つ上の階層の合計が出る（`legend.levelTotals`）。折れ線の率は、分子と分母をそれぞれ合計してから割った値になる。横棒で幅が足りないときは、表を横にスクロールすると見える。値の大きい順などで同じ四半期の棒が離れるとき、表が入る大きさが足りないとき、率・平均で Power BI から小計が届いていないときは表示しない。
- **凡例の表で、比較の名前の先頭が表示されない。** 「売上 実績」「売上 予定」のように先頭が同じ名前は、列に入らないときに共通の先頭を省き、「実績」「予定」と表示する。元の名前はマウスを合わせると表示される。
- **表（合計）に構成比が出ない。** 率や平均のように足しても全体にならない値、負の値を含むとき、並べて比べるメジャーでは表示しない。見出しが「全体」の列は、足した値ではなく Power BI が全体で計算した値。
- **警告のアイコンが出て、一部のカテゴリしか無い。** 受け取れるのはカテゴリ 30,000 件、凡例の値 2,000 個まで。フィルターで絞る。

## 閲覧者の操作（設定は不要）

- **ドラッグで期間を選択する。** プロットの上をカテゴリの軸の向き（縦棒は横、横棒は縦）にドラッグすると、範囲に掛かったカテゴリの棒と折れ線の点をまとめて選択し、ほかのビジュアルに伝える。Shift を押しながらで追加、Ctrl を押しながらで切り替え、ドラッグ中の Esc で取り消し。背景をクリックすると解除する。
- 選択はクリックと同じクロスフィルター。ほかのビジュアルが絞り込みになるか強調表示になるかは、レポートの「相互作用を編集」の設定で決まる。棒グラフ自身の表示範囲は変わらない。
- 項目が多くてスクロールするときは、ドラッグしたままグラフの端の外へ出ると、その向きにスクロールする。
- カテゴリを配置していないグラフと、タッチ操作では使えない。オフにする設定は無い。

## よくある目的

例は visual.json の `visual` の中身のうち `objects` の部分。既に同じオブジェクトの要素があれば、`selector` が同じ要素の `properties` に追加する。例のテーブル・列・メジャーの名前はサンプルのもので、実際のレポートの名前に置き換える。

### 表示単位を億円にする

`valueAxis.unitType` の値は、`'3'` が千、`'4'` が万、`'6'` が百万、`'8'` が億。`valueAxis.unitText` は表示単位の後ろに付ける文字。

<!-- example: 億円で表示 -->
```json
{
  "objects": {
    "valueAxis": [
      {
        "properties": {
          "unitType": { "expr": { "Literal": { "Value": "'8'" } } },
          "unitText": { "expr": { "Literal": { "Value": "'円'" } } }
        }
      }
    ]
  }
}
```

### 積み上げにして合計を表示する

合計ラベルは積み上げ（`'stacked'`）だけで表示する。集合と 100% 積み上げでは効かない。

<!-- example: 積み上げと合計ラベル -->
```json
{
  "objects": {
    "chart": [
      {
        "properties": {
          "chartType": { "expr": { "Literal": { "Value": "'stacked'" } } }
        }
      }
    ],
    "totalLabels": [
      {
        "properties": {
          "show": { "expr": { "Literal": { "Value": "true" } } }
        }
      }
    ]
  }
}
```

### 1 つの系列の色を変更する

凡例の列 `売上[製品]` の値が「製品A」の系列だけを変更する。

<!-- example: 系列の色 -->
```json
{
  "objects": {
    "columns": [
      {
        "properties": {
          "fill": { "solid": { "color": { "expr": { "Literal": { "Value": "'#1AAB40'" } } } } }
        },
        "selector": {
          "data": [
            {
              "scopeId": {
                "Comparison": {
                  "ComparisonKind": 0,
                  "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "売上" } }, "Property": "製品" } },
                  "Right": { "Literal": { "Value": "'製品A'" } }
                }
              }
            }
          ]
        }
      }
    ]
  }
}
```

### データ ラベルを 1 つの系列だけに表示する

データ ラベルは、「すべて」の `dataLabels.show` を `true` にすると、すべての系列と折れ線に出る。出さない系列・折れ線は、`selector` 付きの要素で `false` にする。「すべて」を書かずに 1 つの系列だけを `true` にしても出ない。

<!-- example: 1 つの系列のデータ ラベル -->
```json
{
  "objects": {
    "dataLabels": [
      {
        "properties": {
          "show": { "expr": { "Literal": { "Value": "true" } } }
        }
      },
      {
        "properties": {
          "show": { "expr": { "Literal": { "Value": "false" } } }
        },
        "selector": {
          "data": [
            {
              "scopeId": {
                "Comparison": {
                  "ComparisonKind": 0,
                  "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "売上" } }, "Property": "製品" } },
                  "Right": { "Literal": { "Value": "'製品B'" } }
                }
              }
            }
          ]
        }
      },
      {
        "properties": {
          "show": { "expr": { "Literal": { "Value": "false" } } }
        },
        "selector": {
          "data": [
            {
              "scopeId": {
                "Comparison": {
                  "ComparisonKind": 0,
                  "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "売上" } }, "Property": "製品" } },
                  "Right": { "Literal": { "Value": "'製品C'" } }
                }
              }
            }
          ]
        }
      },
      {
        "properties": {
          "show": { "expr": { "Literal": { "Value": "false" } } }
        },
        "selector": {
          "data": [
            {
              "scopeId": {
                "Comparison": {
                  "ComparisonKind": 0,
                  "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "売上" } }, "Property": "製品" } },
                  "Right": { "Literal": { "Value": "'製品D'" } }
                }
              }
            }
          ]
        }
      }
    ]
  }
}
```

### 折れ線を第 2 Y 軸に固定し、色を決める

<!-- example: 折れ線の軸と色 -->
```json
{
  "objects": {
    "lines": [
      {
        "properties": {
          "axis": { "expr": { "Literal": { "Value": "'secondary'" } } },
          "fill": { "solid": { "color": { "expr": { "Literal": { "Value": "'#E66C37'" } } } } }
        },
        "selector": {
          "metadata": "実績表.目標"
        }
      }
    ]
  }
}
```

### 年度ごとに数え直す累計にする

区切り（`calculation.cumulativeReset`）には、`category` に配置した階層の列の `queryRef` を書く。区切らない場合は `'none'`。

<!-- example: 年度ごとの累計 -->
```json
{
  "objects": {
    "calculation": [
      {
        "properties": {
          "mode": { "expr": { "Literal": { "Value": "'cumulative'" } } },
          "cumulativeReset": { "expr": { "Literal": { "Value": "'会計期間.FY'" } } },
          "cumulativeToggle": { "expr": { "Literal": { "Value": "true" } } }
        }
      }
    ]
  }
}
```

### パレート図にして、上位だけを棒にする

`columns.otherCount` は棒にする件数。残りは 1 本の「その他」にまとめる（0 ならまとめない）。

<!-- example: パレートとその他 -->
```json
{
  "objects": {
    "calculation": [
      {
        "properties": {
          "mode": { "expr": { "Literal": { "Value": "'pareto'" } } },
          "boundaryAB": { "expr": { "Literal": { "Value": "70D" } } },
          "boundaryBC": { "expr": { "Literal": { "Value": "90D" } } }
        }
      }
    ],
    "columns": [
      {
        "properties": {
          "otherCount": { "expr": { "Literal": { "Value": "10D" } } },
          "otherLabel": { "expr": { "Literal": { "Value": "'その他の品目'" } } }
        }
      }
    ]
  }
}
```

### 比較の列で、手前にする値を決める

`compareBy` の列の値の名前を `compare.frontValue` に書く。書かなければ、並びの最後の値が手前。残りの値は、並びの後ろのものから順に奥へ重なる。

<!-- example: 手前にする値 -->
```json
{
  "objects": {
    "compare": [
      {
        "properties": {
          "frontValue": { "expr": { "Literal": { "Value": "'予定'" } } }
        }
      }
    ]
  }
}
```

### 利益を費用の棒の上に積む

`measure` に売上・費用・利益を配置し、利益に、積む先のメジャーの `queryRef` を書く。売上の棒と「費用＋利益」の棒が並ぶ。積む先は 1 段だけで、ほかのメジャーに積んだメジャーの上には積めない。負の利益は売上の棒の上に積む（`columns.stackLossToFirst` を `false` にすると、費用の棒の 0 の下）。

<!-- example: 利益を費用に積む -->
```json
{
  "objects": {
    "columns": [
      {
        "properties": {
          "stackOnto": { "expr": { "Literal": { "Value": "'損益.費用'" } } }
        },
        "selector": {
          "metadata": "損益.利益"
        }
      }
    ]
  }
}
```

### 目標の線を引く

`valueLine.value` は文字で書く。

<!-- example: 目標の線 -->
```json
{
  "objects": {
    "valueLine": [
      {
        "properties": {
          "value": { "expr": { "Literal": { "Value": "'2500'" } } },
          "name": { "expr": { "Literal": { "Value": "'目標'" } } },
          "labelText": { "expr": { "Literal": { "Value": "'both'" } } },
          "extendAxis": { "expr": { "Literal": { "Value": "true" } } }
        }
      }
    ]
  }
}
```

### 階層の軸を帯で区切る

`category` に列を 2 つ以上配置し、展開した状態で効く。

<!-- example: 階層の帯 -->
```json
{
  "objects": {
    "categoryAxis": [
      {
        "properties": {
          "hierarchyStyle": { "expr": { "Literal": { "Value": "'boxed'" } } }
        }
      }
    ]
  }
}
```

## できないことと、代わりの手段

- **条件付き書式（fx）で色を決める。** `dataColor` の欄に、色の文字を返すメジャーを配置する。
- **データ ラベルに、書式の設定だけで別のフィールドを出す。** `labelTitle`・`labelValue`・`labelDetail` の欄に配置する。タイトルと詳細は `dataLabels.titleShow`・`dataLabels.detailShow` も `true` にする。データ ラベル自体の表示（`dataLabels.show`）も要る。
- **スモール マルチプル、平均線・最大値線、ズーム スライダー。** 対応していない。項目ごとに見せる場合はビジュアルを並べ、平均などの線は `valueLine` の欄にメジャーを配置する。
- **累計の切り替えをブックマークで行う。** 閲覧者の切り替えはブックマークに含まれない。累計のビジュアルと月ごとのビジュアルを 2 つ作成し、表示をブックマークで切り替える。
- **カテゴリごとにマーカーを変える、線ごとに網掛け領域の色を変える。** マーカーは線ごとまで。網掛け領域は、線の色に合わせるか 1 色。
- **適用先の `selector` を推測で書く。** 迷ったら、Desktop の書式ペインで 1 つ設定して保存し、visual.json に書かれた形に合わせる。
