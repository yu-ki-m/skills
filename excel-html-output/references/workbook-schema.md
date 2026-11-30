# ブックJSON（excel-html-workbook/v1）

`scripts/build.py --input` に渡すJSONの形式である。
ビルドとブラウザーは同じ検査（`assets/core.js` の `validate`）を使うので、ここに書いた制約を外れると、ビルドの時点で止まる。
ここに書いていない項目を持つブックも止まる。
例えば、シートに `hidden` を書くと、`未対応の項目 sheets[0].hidden` で止まる。
画面に出ない項目は、xlsxに書き出すと失われ、セルの項目はそのセルを画面で編集しても失われるので、黙って持たずに止める。
`--input` のビルドは、その前に [範囲でまとめて書いた所](#範囲でまとめて書く) をセルごとの形に広げ、後で [罫線の食い違い](#書式s) も調べる。

```json
{
  "schema": "excel-html-workbook/v1",
  "id": "estimate-2026-acme",
  "revision": "draft",
  "title": "見積明細",
  "activeSheet": "main",
  "defaultStyle": {"font": "Yu Gothic", "size": 11},
  "sheets": [{
    "id": "main", "name": "見積", "rows": 30, "cols": 8, "view": {"zoom": 100},
    "colWidths": [90, 220, 70, 100, 110], "rowHeights": [32, 24, 24, 44],
    "freeze": {"rows": 3, "cols": 0},
    "merges": ["A1:E1"],
    "cells": {
      "A1": {"t": "s", "v": "見積明細", "s": {"bold": true, "size": 16, "align": "center"}}
    },
    "values": [{"at": "A3", "rows": [
      ["品番", "品名", "数量", "単価", "金額"],
      ["00123", "保守作業\n（月額）", 3, 12000],
      ["00124", "部品交換", 1, 4500],
      [null, null, null, "合計"]
    ]}],
    "formulas": [
      {"range": "E4:E5", "f": "=C4*D4"},
      {"range": "E6", "f": "=SUM(E4:E5)"}
    ],
    "styles": [
      {"range": "A3:E6", "s": {"borderTop": "1px solid #808080", "borderRight": "1px solid #808080", "borderBottom": "1px solid #808080", "borderLeft": "1px solid #808080"}},
      {"range": "A3:E3", "s": {"bold": true, "fill": "#e2efda", "borderBottom": "2px solid #217346"}},
      {"range": "A4:A5", "s": {"numFmt": "@"}},
      {"range": "B4", "s": {"wrap": true}},
      {"range": "D4:E6", "s": {"numFmt": "¥#,##0"}},
      {"range": "D6:E6", "s": {"bold": true}}
    ]
  }]
}
```

この例では、B4 の改行を見せるために `rowHeights[3]` を44にしている。
セルに収まらない文字を、余白を詰めたり文字を小さくしたりしてごまかさない。
金額の列は、`values` では書かずに空け（行の終わりのセルは省ける）、`formulas` で数式を入れている。
結合は `"A1:E1"` のように範囲で書いている（`--input` で書ける省略形で、ビルドが `{"r1": 0, "c1": 0, "r2": 0, "c2": 4}` の形にする）。
見出しの下の中太線は、格子の細線の上に重ねて書けば、4行目の上の線も同じ中太線になる。
広げると、例えば E5 は `{"t": "f", "f": "=C5*D5", "s": {…4辺の細線…, "numFmt": "¥#,##0"}}` のセルになる。

## ブックとシート

- `id` はブックの恒久的なIDで、作り直しても変えない。
  `revision` はビルドのたびに内容のSHA-256から作り直されるので、`"draft"` のままでよい。
  ユーザーから戻ってきた編集状態は、このIDとリビジョンで元のHTMLと照合する。
- `activeSheet` は最初に開くシートのID。
  シートは1〜30枚。
  シート名はExcelと同じく31文字以内で、`\ / ? * [ ] :` を含まず、先頭と末尾を `'` にしない（空白だけの名前は使える）。
  ほかのシートの名前と、大文字・小文字や全角・半角の違いだけで重ならない（`Sheet1` と `ＳＨＥＥＴ１`、`ｶﾞ` と `ガ` は同じ名前になる。ひらがなとカタカナは別の名前）。
- `rows` と `cols` は表示する行数と列数で、上限は500行・100列。
  全セルを描画するので、大きな表は表示速度を確かめる。
- `colWidths` は列幅、`rowHeights` は行の高さで、CSSピクセルで書く。
  既定は列幅96px、行の高さ22px。
  `null` や省略は既定になる。
  ただし、高さを書いていない行に11ptより大きい文字か折り返す文章があると、ページを開いたときに文字が欠けない高さにする（Excelの行の自動調整と同じ）。
  xlsxでは、そのような行の高さを書かず、Excelに中の文字に合わせて決めさせる。
  幅は24〜2044、高さは16〜546。
  上限は、Excelで設定できる最大の列幅と行の高さに合わせている。
- `merges` は結合で、両端を含む0始まりの矩形（`{"r1": 0, "c1": 0, "r2": 0, "c2": 4}` は A1:E1）。
  `--input` のブックでは、`"A1:E1"` のように範囲で書いてもよい。
  重複は不可。
  左上以外のセルに値を置かない。
  結合範囲の書式（塗り・罫線を含む）は、`cells` では左上のセルに書き、[styles](#範囲でまとめて書く) では結合セル全体を含む範囲に書く（左上だけの範囲では止まる）。
  左上以外のセルの書式は、罫線を除いて画面に出ず、Excelにも渡らない。
  罫線は辺にあるセル（右の辺は右上、下の辺は左下）の線も使い、そのセルに線がない辺は左上のセルの線になる。
  結合は固定行・固定列の境界をまたいでよい（Excelと同じ）。
- `freeze` は先頭から固定する行数と列数で、`{"rows": 3, "cols": 0}` のように `rows` と `cols` の両方を書く（固定しない方は 0）。
  固定しないなら `freeze` を書かない。
  スクロールしてから固定した表は、固定した部分の一番上の行と一番左の列を `topRow`・`leftCol`（0から数え、`rows`・`cols` より小さい）に書く。
  その上の行と左の列は固定している間は見えない。
  書かなければ 0。
  `gridlines` は true か false で、false で補助の枠線を隠す（セルの罫線は残る）。
- シートの `view` は、そのシートを開いたときの表示で、`zoom`（倍率。50〜200）、`active:[行,列]`（アクティブセル）、`selection:{r1,c1,r2,c2}`（選択範囲）、`scrollTop`・`scrollLeft`（スクロールの位置。px）を持つ。
  Excelと同じく、倍率と選択位置はシートごとにある。
  どの項目も省いてよい。倍率を省くとブックの `view` の倍率（それもなければ100）になり、アクティブセルを省くと選択範囲の左上（それもなければA1）になる。
  編集状態を書き出すと、すべてのシートに、その時点の `view` が入る。
- ブックの `view` は以前の書き方で、最初に開くシート（`activeSheet`）の表示を表す（項目はシートの `view` と同じで、`zoom` は省けない）。
  シートに `view` があれば、そちらを使う。
  ブックの `view` の `zoom` は、倍率を持たないほかのシートの倍率にもなる。
  新しく書くときは、シートの `view` を使う。

## セル

セルはA1形式の番地をキーにした辞書で、空のセルは書かなくてよい。
例えば `"A4": {"t": "s", "v": "00123", "s": {"numFmt": "@"}}` は、先頭ゼロの品番の文字のセルである。
冒頭の例の題名のように、1つだけのセルは `cells` に書き、表のように続くセルは [範囲でまとめて書く](#範囲でまとめて書く)。
「AIに渡す」の状態テキストと `--extract-json` で取り出したJSONは、すべてのセルをこの形で持つ。

| t | 値 | 使いどころ |
|---|---|---|
| `s` | `v`: 文字列 | 文字。計算しない番号（管理番号、郵便番号、電話番号、コード）もここ。先頭ゼロがあれば `numFmt:"@"` |
| `n` | `v`: 有限の数値 | 数量・金額・比率・日付。表示は `numFmt` で決める |
| `b` | `v`: true / false | TRUE / FALSE |
| `f` | `f`: `=` で始まる式 | 合計・小計など。値はHTMLが計算する（キャッシュは持たない） |

- 日付は、1899-12-30 を0日目とするシリアル値（2026-01-01 は 46023）に `yyyy/mm/dd` を付ける。
  1900年のうるう年の互換やタイムゾーン付きの日時は扱わない。
- 比率は 0.25 のように小数で持ち、`0%` か `0.00%` を付ける。
- `link` に http(s) のURLか mailto: のアドレスを書くとリンクになる。
- セルの文字列はHTMLやJavaScriptとして実行されない。

## 書式（`s`）

書式は「既定 → `workbook.defaultStyle` → `sheet.defaultStyle` → セルの `s`」の順に重ねる。
既定は日本語版Excelの標準と同じである。

| キー | 値 | 既定 |
|---|---|---|
| `font` | フォント名（埋め込まない） | `Yu Gothic` |
| `size` | 1〜409（pt） | 11 |
| `bold`, `italic`, `underline`, `strike` | true / false | false |
| `color` | `#rrggbb` | `#000000` |
| `fill` | `#rrggbb`、または `none` | `none`（塗りなし） |
| `align` | `general` / `left` / `center` / `right` | `general`（数値は右、文字は左、真偽値は中央） |
| `valign` | `top` / `middle` / `bottom` | `middle` |
| `wrap` | true / false | false |
| `indent` | 0〜15（`align` は `left` か `right` と組み合わせる。`general` のままなら、Excelと同じく左詰めになり、数値も左に寄る） | 0 |
| `borderTop`, `borderRight`, `borderBottom`, `borderLeft` | `none` または下の表の線＋色（例 `1px solid #808080`） | `none` |
| `numFmt` | `General` / `@` / `0` / `0.00` / `#,##0` / `#,##0.00` / `#,##0;[赤]-#,##0` / `#,##0.00;[赤]-#,##0.00` / `¥#,##0` / `¥#,##0.00` / `¥#,##0;[赤]¥-#,##0` / `¥#,##0.00;[赤]¥-#,##0.00` / `0%` / `0.0%` / `0.00%` / `0.00E+00` / `# ?/?` / `yyyy/m/d` / `yyyy/mm/dd` / `yyyy"年"m"月"d"日"` / `m"月"d"日"` / `[$-411]ggge"年"m"月"d"日"` / `[$-411]ge.m.d` / `yyyy/m/d h:mm` / `h:mm` / `h:mm:ss` / `h:mm AM/PM` / `h:mm:ss AM/PM` / `[h]:mm:ss` | `General` |

罫線は、Excelで表せる次の線だけを受け付ける。
値は、線のあとに空白と `#rrggbb` の色を続けて書く（例 `3px solid #000000`）。
色のない `3px solid` や、`black`・`#000` のような色は、受け付ける線と色の書き方を示して止まる。

| 線 | 値の例 | Excelの線 |
|---|---|---|
| `0.5px solid` | `0.5px solid #808080` | 極細 |
| `1px solid` | `1px solid #808080` | 細線 |
| `2px solid` | `2px solid #217346` | 中太線 |
| `3px solid` | `3px solid #000000` | 太線 |
| `1px dashed` / `2px dashed` | `1px dashed #000000` | 破線（細）/ 破線（中） |
| `1px dotted` | `1px dotted #000000` | 点線 |
| `3px double` | `3px double #000000` | 二重線 |

Excelはセルの辺ごとに線を1本しか持てない。
隣り合うセルの境界（A1の下とA2の上など）に違う線を書くと、Excelではどちらか一方になる。
境界の線は片方のセルにだけ書くか、同じ線にそろえる。
そろっていないと、`--input` のビルドは「罫線の食い違い」として、場所と2本の線を示して止まる。
[範囲でまとめて書く](#範囲でまとめて書く) `styles` で引いた線は、隣のセルの側の線も同じ線にそろう。
ただし、1つの項目で範囲の向かい合う辺（左と右、上と下）に違う線を書くと、範囲の中の境界が食い違う（外枠だけを太くするなら、辺ごとに1行・1列の範囲で書く）。
画面で編集した後の表（`--state`）とxlsxから読み込んだ表の食い違いは、ユーザーが付けた線なので、止めずに「注意:」で知らせる。
それらを `--extract-json` で取り出して直したJSONから作るときは、`--keep-user-content` を付けると、同じく注意を出して続ける。

一覧にない表示形式や線を通すと、画面とExcelの表示がずれる。
増やすときは、画面の表示（`display`・`css`）、クリップボードの書き出し（`xlCss`）、読み取り（`styleFromDecls`）を同時に実装し、`verify_excel_paste.py` で確かめる。

## 数式

HTMLで計算できるのは、同じシートのA1参照（`$` 付きを含む）と範囲、数値・文字列・`TRUE`/`FALSE`・エラー値（`#N/A` など）、演算子、括弧、次の151の関数である。
自分のシート名を付けた参照（`=Sheet1!A2`）も、同じシートの参照として計算する。
参照の間の空白は共通部分の演算子で、`=A1:B3 B2:C4` は B2:B3 になる（重ならなければ `#NULL!`）。
数式の読み取りと計算は `assets/formulas.js` が行い、式の評価に `eval` や `Function` は使っていない。

| 分類 | 関数 |
|---|---|
| 論理・情報 | IF, IFS, IFERROR, IFNA, AND, OR, XOR, NOT, TRUE, FALSE, NA, SWITCH, CHOOSE, ISBLANK, ISNUMBER, ISTEXT, ISNONTEXT, ISLOGICAL, ISERROR, ISERR, ISNA, ISEVEN, ISODD, N, T |
| 数学 | SUM, PRODUCT, SUMPRODUCT, ROUND, ROUNDUP, ROUNDDOWN, TRUNC, INT, ABS, MOD, QUOTIENT, SIGN, SQRT, POWER, EXP, LN, LOG, LOG10, PI, CEILING, FLOOR, CEILING.MATH, FLOOR.MATH, MROUND, RAND, RANDBETWEEN, SUMSQ |
| 統計 | AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTBLANK, MEDIAN, MODE, MODE.SNGL, LARGE, SMALL, RANK, RANK.EQ, STDEV, STDEV.S, STDEVP, STDEV.P, VAR, VAR.S, VARP, VAR.P, SUBTOTAL, PERCENTILE, PERCENTILE.INC, PERCENTILE.EXC, QUARTILE, QUARTILE.INC, QUARTILE.EXC |
| 条件つきの集計 | COUNTIF, COUNTIFS, SUMIF, SUMIFS, AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS |
| 検索・参照 | VLOOKUP, HLOOKUP, XLOOKUP, LOOKUP, MATCH, XMATCH, INDEX, ROW, COLUMN, ROWS, COLUMNS |
| 文字列 | LEN, LEFT, RIGHT, MID, FIND, SEARCH, SUBSTITUTE, REPLACE, TRIM, CLEAN, UPPER, LOWER, PROPER, REPT, EXACT, CHAR, CODE, UNICHAR, UNICODE, ASC, JIS（DBCS）, VALUE, TEXT, CONCATENATE, CONCAT, TEXTJOIN, LENB |
| 日付・時刻 | TODAY, NOW, DATE, TIME, YEAR, MONTH, DAY, HOUR, MINUTE, SECOND, WEEKDAY, WEEKNUM, ISOWEEKNUM, EDATE, EOMONTH, DATEDIF, DAYS, NETWORKDAYS, NETWORKDAYS.INTL, WORKDAY, WORKDAY.INTL, DATEVALUE, TIMEVALUE, DAYS360, YEARFRAC |

RAND と RANDBETWEEN は、表を描き直すたびと F9 を押したときに変わる。

どの関数も、デスクトップ版Excelで同じ数式を計算させた値と比べて、同じ値を返すように作ってある（[Excelとの互換性](excel-compatibility.md#関数の計算)）。
引数の扱いもExcelと同じである。
例えば、数字だけの文字列（`"2"`、`"2026/1/2"`、`"12:30"`）は計算で数値として使われ、空のセルは計算では0、文字では空の文字になる。
引数は省略して空にしてもよい（`=IF(A1>0,"済",)` の偽の値は0）。
演算子の優先順位もExcelと同じで、符号の `-` はべき乗より先に計算する（`=-2^2` は4）。
同じ優先順位の演算子は左から順に計算する（`=2^3^2` は64）。
表にない関数は `#NAME?` と表示するので使わない。
TEXTBEFORE や TEXTAFTER のように、Microsoft 365 にだけある関数も表にない。
測ったExcel（Excel 2021）にはなく、貼り付けた先で `#NAME?` になるからである。

範囲は、関数の範囲の引数（SUM、COUNTIF、VLOOKUP の表など）に渡す。
1つの値を受け取る場所（`&` や IF の条件など）に範囲を書くと、Excelの数式と同じく、数式と同じ行（横に並んだ範囲なら同じ列）のセルの値だけを使う。
範囲どうしの計算は SUMPRODUCT の中でだけできる。
例えば、`=SUMPRODUCT((B2:B10="東京")*C2:C10)` は、B列が「東京」の行のC列を合計する。
列全体や行全体の参照（`B:B`、`2:2`）、配列定数（`{1,2,3}`）、別のシートの参照、名前、結果が複数のセルに広がる数式（動的配列）は使えない。

日付は、1900年1月1日を1とする通し番号（シリアル値）で計算する。
画面で数式を入力すると、Excelと同じく、表示形式が標準のセルに数式から決まる表示形式が付く（`=TODAY()` は `yyyy/m/d`、`=NOW()` は `yyyy/m/d h:mm`、`¥#,##0` のセルの合計は `¥#,##0`）。
ブックJSONに書く数式には付かないので、`=DATE(2026,1,2)` や `=TODAY()` の結果を日付として見せるセルには `numFmt:"yyyy/m/d"` を付ける（付けないと `46024` のような数で表示される）。
TODAY と NOW は、計算したときのパソコンの時計の日付と時刻を返す。

文字をつなぐ数式（`&`・CONCATENATE・CONCAT・TEXTJOIN）は、Excelと同じ文字を返す。
数値は有効数字15桁の文字になり、セルの表示形式は使わない。
そのため、2026/01/01と表示した日付をつなぐと `46023`（シリアル値）になり、12.5%と表示した比率は `0.125` になる。
表示どおりの文字でつなぐには、TEXT関数でその文字にする（`=TEXT(A2,"yyyy年m月d日")&"納品"`、`=TEXT(B2,"#,##0")&"円"`）。
TEXT関数は、Excelの表示形式の書き方（和暦の `ggge`、曜日の `aaa` を含む）を読む。
範囲のセルをまとめてつなぐときは、CONCAT か TEXTJOIN を使う（`=TEXTJOIN("、",TRUE,B2:D2)` は空のセルを除いて「、」でつなぐ）。
細かい規則は [Excelとの互換性](excel-compatibility.md#文字をつなぐ数式) にある。

不正な引数は `#VALUE!` のようにExcelと同じエラーを表示する。
循環参照はExcelと同じく 0 と表示し、ステータスバーに「循環参照があります（セル …）。計算結果は 0 になります。」と出す。
ビルドは、数式を次のように調べる。

| 数式 | 例 | ビルドの扱い |
|---|---|---|
| HTMLの数式として読めない | 名前（`=A1*税率`）、別のシートの参照（`=Sheet2!A1`）、閉じていないかっこ（`=SUM(A1`） | `--input` は式を示して止まる。編集状態の反映では「注意:」（画面では `#NAME?` か `#VALUE!`、xlsxでは文字列） |
| HTMLでは計算できず、Excelでは計算されることがある | 表にない関数（`#NAME?`）、シートの `rows`・`cols` の外の参照（`#REF!`）、循環参照（0） | 関数名や番地と直し方を「注意:」で示す |
| エラーのセルを参照しているだけ | 上のセルを参照する `=A1*2` | 「注意:」で示す（参照先を直すと直る） |
| Excelでも同じエラーになる | `=INDEX(B1:B3,5)`、`=#REF!` | 「注意:」で示す |
| 表示形式が「@」のセルにある | `numFmt:"@"` の合計 | 「注意:」で示す（画面やExcelで編集すると文字になる） |

Excelのセルに入らない長さ（文字は32,767文字、数式は8,192文字、数式の中の文字は255文字まで）は、`--input` のビルドが場所を示して止め、編集状態の反映では「注意:」で知らせる。
`--input` のビルドが止まる理由（読めない数式、長さ、罫線の食い違い）は、1回のエラーにまとめて示される。
画面で編集した後の表から取り出したJSONを直して作るときは、`--keep-user-content` を付けると、ユーザーの内容を「注意:」にして作る。

Excelに貼ると、参照先がすべてコピー範囲の中にある数式は、数式のまま入る。
範囲の外を参照する数式は、HTMLが計算した値で入る。

## 範囲でまとめて書く

`build.py --input` に渡すブックJSONでは、シートに `values`・`formulas`・`styles` を書ける（冒頭の例）。
ビルドは、検査の前にこれらを `cells` のセルごとの形に広げる。
埋め込まれるブック、「AIに渡す」の状態テキスト、xlsxは、セルごとに書いたときと同じになる。
同じ書式や同じ形の数式が続く表は、セルごとに書かずにこの形で書く。
明細50行の見積（全セルに罫線、数式153個）は、セルごとに書くと約7.5万字、この形なら約2,400字である。

| 項目 | 書き方 | 広げ方 |
|---|---|---|
| `values` | `{"at": "A3", "rows": [[…], …]}` | `at` のセルを左上に、`rows` を1行ずつ書く。文字は文字のセル、`=` で始まる文字は数式、数値は数値、`true`・`false` は真偽値になる。`null` と `""` は何も書かない（数式を入れる列や、結合で隠れるセルを空けるのに使う）。行の終わりの空けるセルは書かなくてよく、行ごとに長さが違ってよい。セルのオブジェクト（`=` で始まる文字の `{"t": "s", "v": "=で始まる文字"}`、`link` を持つものなど）も置け、`t` は必ず書く |
| `formulas` | `{"range": "E4:E53", "f": "=C4*D4"}` | `f` を範囲の左上のセルの式とし、ほかのセルには、Excelで式を複写したときと同じく、相対参照をずらした式を入れる（`$` を付けた行・列は動かない）。合計の行のように横へも複写できる（`{"range": "E54:G54", "f": "=SUM(E4:E53)"}`） |
| `styles` | `{"range": "A3:G54", "s": {…}}` | 範囲のセルの書式に、書いた順に重ねる。後に書いたものほど優先し、`cells` や `values` のセル自身の `s` にも重なる |

- 数量や金額は、引用符を付けずに数値で書く。
  `"30,000"` や `"2"` のように引用符を付けると文字のセルになり、SUM が数えない。
  `values` に数値に見える文字列があると「数値に見える文字列」、日付や時刻に見える文字列があると「日付や時刻に見える文字列」として、ビルドが「注意:」で知らせる。
  日付として計算するなら、シリアル値に `numFmt:"yyyy/mm/dd"` を付けて書く。
  `-なし` や `@担当` のような、記号で始まるだけの普通の文字は知らせない（Excelにも文字のまま渡る）。
  先頭ゼロの番号のように文字のままにするものは、`styles` で `numFmt:"@"` を付ける（注意も出ない）。
  文字の先頭の `'` は、文字の一部として残る（Excelで入力するときのような、文字にする印にはならない）。
- 罫線は、Excelと同じく、セルの辺ごとに1本として扱う。
  `styles` で辺に線を引くと、隣のセルの同じ辺に別の線があれば、それも同じ線にする（隣のセルに線がなければ何も足さない）。
  隣のセルの線には、ブックやシートの `defaultStyle` の線も含む。
  そのため、表全体に細線の格子を引いてから、見出しの行に `borderBottom` の中太線を重ねても、食い違いにならない。
  線を `none` にすると、隣のセルの側の線も消える。
  1つの項目で、範囲の向かい合う辺（`borderLeft` と `borderRight` など）に違う線を書くと、範囲の中の境界が食い違う。
  外枠だけを太くするなら、上・下・左・右の辺ごとに、1行か1列の範囲で書く。
- 結合セルには、左上のセルに書式が付き、結合セルの辺は1つのセルの辺として扱う。
  範囲が結合セルの一部だけを含むと、どこに付けるかが決まらないので、ビルドが止まる（結合セル全体を含む範囲にするか、範囲から外す）。
  範囲の外の結合セルの辺の一部にだけ接して線を引き、その結合セルの辺に別の線があるときも、辺の残りに同じ線を引かなければ止まる。
  結合セルの辺は1本の線なので、そろえると範囲の外まで線が変わるからである（例: 結合 A5:D6 の上で C4 の下だけに線を引く）。
  辺全体に接する範囲（A4:D4）か、辺全体を覆う複数の範囲（A4:B4 と C4:D4）に同じ線を引くか、結合セル自身（A5:D6 の `borderTop`）に書けば、結合セルの辺もそろう。
- 同じセルに値や数式を2回書くと（`cells` と `values`、`values` どうし、`formulas` とほか）、ビルドが止まる。
  `cells` の書式だけのセル（`{"t": "s", "v": "", "s": {…}}`）には値を重ねられ、その書式は残る。
- 範囲はシートの `rows`・`cols` の内側に限り、列全体（`B:B`）は書けない。
  シート全体の書式は、`styles` で広い範囲に書かずに、シートの `defaultStyle` に書く。
  広い範囲に書くと、値のないセルまで書式を持つセルになり、HTMLと状態テキストが大きくなるからである。
- `cells`・`merges`・`rowHeights`・`colWidths` は省いてよい（空として扱う）。
  `merges` は `"A1:E1"` のように範囲で書いてもよい。
- 書式の値を誤ると（`valign` を `"center"` と書く、色を `"#ddd"` と書くなど）、どの `styles` の項目の、どの値かと、受け付ける値を示して止まる。
- 広げた結果は `python scripts/build.py --input C:/作業/見積.json --output C:/作業/広げた.json --extract-json` で見られる。
- 状態テキスト（`--state`）と `--from-xlsx` で読み込んだブックは、セルごとの形だけを持つ（`values` などを書くと、未対応の項目として止まる）。
  `--extract-json` で取り出したJSONに `styles` を足すと、範囲の書式をまとめて変えられる（例: 見出しの塗りを変える）。

## 画像

画像は、Excelの「セルの上に配置」と同じく、セルの上に浮かぶ画像として、シートの `images` に置く。
画像の中身は、ブックの `assets` に、IDをキーにして持つ。
PNG・JPEG・GIF・WebP は data URL で、SVG はSVGのファイルの文字のまま書く。

```json
"assets": {
  "img-1": "data:image/png;base64,…",
  "flow": "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 480 160\"><title>受付から出荷までの流れ</title>…</svg>"
},
"sheets": [{"id": "main", "…": "…", "images": [
  {"id": "pic-1", "asset": "img-1", "r": 5, "c": 2, "x": 0, "y": 0, "w": 240, "h": 120},
  {"id": "flow-pic", "asset": "flow", "r": 1, "c": 6, "x": 8, "y": 0, "w": 480, "h": 160}
]}]
```

- `r`・`c` は、画像の左上を置くセル（0始まり）である。
  `x`・`y` は、そのセルの左上からのずれ（CSSピクセル）である。
  行や列を挿入・削除すると、画像もセルと一緒に動く。
- `w`・`h` は、表示する大きさ（CSSピクセル、0〜10000）である。
- `name` は、Excelの名前ボックスに出る名前（1〜255文字）で、書かなくてよい。
  書かないと、Excelと同じく種類と番号（「図 1」）になる。
  図形とグループにも書ける。
- `rot`（右回りの角度、0以上360未満）・`flipH`・`flipV`（`true`）で、図形と同じく回して反転できる。
- `bind` は、SVGの文字に入れるセルの値である（[SVGの文字をセルの値と結ぶ](#svgの文字をセルの値と結ぶbind)）。
- `images` の画像は、図形より後ろに描く。
  図形の手前に画像を置くときや、画像を図形とグループにするときは、画像を `shapes` に入れる（同じ項目で書く。[図形](#図形)）。
- 画像の中身は、png / jpeg / gif / webp の base64 の data URL か、SVGの文字に限る。
- 1シートに100枚まで、画像1つの中身（data URL かSVGの文字）は1500万文字まで。
- 画面で貼った画像は、長い辺が2000pxを超えると縮めて保存される。
  置く大きさは、貼ったときに画面で見えていた大きさ（1000×1000に収まるよう縮める）である。
- 画面で貼ったSVGのファイルは、文字のまま保存される。
  置く大きさは、`<svg>` の `width`（px）、なければ `height`、なければ `viewBox` の大きさで、比は `viewBox` に合わせる（1000×1000に収まるよう縮める）。

### SVGの書き方

SVGは、ブラウザーとExcelが同じように描けて、スクリプトなどを含まないものだけを受け付ける。
ブラウザーは画像を `<img>` で描くのでスクリプトは動かないが、SVGの文字は状態テキストやxlsxに入って、ほかのアプリで開かれることがあるからである。
受け付けないものを書くと、ビルドが `画像データ flow（SVG: <script>（スクリプト）は使えない）` のように、どの画像データの何が使えないかを示して止まる。

- `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 幅 高さ">` で始める。
  `xmlns` がないと、ブラウザーはSVGとして描かない。
  `viewBox` は図の座標の範囲で、`images` の `w`・`h` の大きさに伸縮して描かれる。
  `viewBox` を書かないときは `width` と `height` を px で書き、その範囲が図の座標になる。
- `w` と `h` の比は、`viewBox` の幅と高さの比に合わせる。
  比が違うと、HTMLは図の比を保って上下か左右に余白を作り、xlsxにしたExcelは枠に合わせて図を伸ばすので、見え方がそろわない（ビルドが「注意:」で知らせる）。
- XMLとして正しく書く。
  文字の `&` は `&amp;`、`<` は `&lt;` と書き、開いた要素は閉じ、属性の値は引用符で囲む。
  ブラウザーもExcelも、XMLとして読めないSVGは何も描かない。
- 参照は、同じSVGの中の `#id` だけにする（`marker-end="url(#arrow)"`、`fill="url(#g)"`、`<use href="#a"/>`）。
  `<image>` には png / jpeg / gif / webp の data URL を書ける。
  http(s) のURL、ほかのファイル、CSSの `@import` は使えない。
- 使えない要素と属性は、`<script>`、`onload` などの `on` で始まる属性、`<foreignObject>` とHTMLの要素、アニメーション（`<animate>`・`<set>` など。Excelでは動かない）である。
- CSSは `<style>` と `style` 属性で書ける（デスクトップ版Excel 2021でも同じに描かれた）。
  CSSのエスケープ（`\`）は使えない。
- 文字の書体は `font-family="Yu Gothic, Meiryo, sans-serif"` のように、Windowsにある書体を書く（フォントは埋め込めない）。
- `data:image/svg+xml;base64,…` のような data URL にしない。
  文字のままなら、「AIに渡す」の状態テキストでも中身を読んで直せる。
- 描画ソフトが書くXML宣言・コメント・DOCTYPE（`[ … ]` の宣言を含まないもの）・独自の名前空間（Inkscape の `inkscape:…` など）は、そのままでよい。

### SVGの文字をセルの値と結ぶ（bind）

SVGの文字の中に `{{名前}}` と書き、画像の `bind` で名前をセルに結ぶと、そのセルの表示がその所に入る。
ユーザーがセルを直すと、図の文字も変わる。

```json
"assets": {"flow": "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 480 60\"><text x=\"10\" y=\"36\" font-size=\"16\">合計 {{total}} 分（担当 {{owner}}）</text></svg>"},
"sheets": [{"id": "main", "…": "…", "images": [
  {"id": "flow-pic", "asset": "flow", "r": 1, "c": 6, "x": 8, "y": 0, "w": 480, "h": 60, "bind": {"total": "E10", "owner": "C5"}}
]}]
```

- 名前は、英字か `_` で始まる英数字と `_` である（`{{ total }}` のように、かっこの内側に空白があってもよい）。
- 結べるのは、同じシートのセルだけである。番地は `"E10"` のように、大文字で `$` を付けずに書く。
- 入るのは、そのセルの表示（表示形式を付けた文字。数式なら計算した結果）である。
  例えば、表示形式 `#,##0` の 85000 は「85,000」、日付は「2026/01/01」になる。
- `{{名前}}` を差し込むのは、タグの間の文字（`<text>`、`<tspan>`、`<title>` など）だけである。
  属性、`<style>`、コメントの中の `{{名前}}` は変えない。図形の大きさや色は結べない。
- 行や列を挿入・削除すると、結んだ番地も数式と同じくずれる。
  結んだセルの行や列を削除すると、`bind` の値は `"#REF!"` になり、図には `#REF!` と表示される。
- `bind` を書けるのはSVGの画像だけで、PNGなどの画像に書くとビルドが止まる。
  bind にない `{{名前}}`、SVGに出てこない bind の名前、`#REF!` になった bind は、ビルドが「注意:」で知らせる。
- `bind` はClaudeがブックJSONに書く。画面には、結ぶための操作はない。
- SVGの文字（`assets`）は `{{名前}}` のまま変わらず、「AIに渡す」の状態テキストにも、そのまま入る。
  同じSVGを、別のセルに結んだ複数の画像で使ってもよい。
- 画像を選んだ Ctrl+C（PNG）とxlsxの書き出しには、その時点の表示の文字で入る。
  Excelには結び付きを持たせる仕組みがないので、Excelでセルを変えても図の文字は変わらない。

## 図形

図形は、Excelの「挿入」→「図形」の図形として、シートの `shapes` に置く。
形はExcelと同じ定義（ECMA-376 の図形の定義、187種類）で描かれ、`shape` には、Excelのファイルでの形の名前を書く。
ユーザーは、Excelと同じ操作で、図形を動かし、大きさや色を変え、文字を書き換えられる。
xlsxにしても、Excelの図形のまま渡る。

```json
"shapes": [
  {"id": "step1", "shape": "roundRect", "r": 2, "c": 4, "x": 0, "y": 4, "w": 120, "h": 48, "text": "受付", "s": {"align": "center", "valign": "middle"}},
  {"id": "arrow1", "shape": "rightArrow", "r": 2, "c": 6, "x": 0, "y": 14, "w": 48, "h": 28},
  {"id": "total", "shape": "wedgeRectCallout", "r": 6, "c": 4, "x": 0, "y": 0, "w": 160, "h": 60, "textLink": "C9",
   "s": {"fill": "#ffffff", "line": "#c00000", "color": "#c00000", "size": 14}},
  {"id": "line1", "shape": "straightConnector1", "r": 8, "c": 2, "x": 0, "y": 0, "w": 120, "h": 0, "s": {"tailEnd": "triangle"}}
]
```

| 項目 | 意味 |
|---|---|
| `id` | 図形のID。同じシートの画像・図形・グループのIDと（グループの中のものとも）重ならない文字 |
| `shape` | 形の名前（下の「形の名前」） |
| `r`・`c`・`x`・`y` | 左上を置くセル（0始まり）と、そのセルの左上からのずれ（px）。画像と同じく、行や列を挿入・削除すると、図形もセルと一緒に動く |
| `w`・`h` | 幅と高さ（px、0〜10000）。回す前の大きさである。線は、高さか幅を0にしてよい |
| `rot` | 右回りの回転の角度（0以上360未満）。図形は、箱の中心を軸に回る |
| `flipH`・`flipV` | 左右・上下の反転（`true`）。線の向きも反転で表す（反転なしの線は、左上の始点から右下の終点へ引く） |
| `adj` | 黄色いハンドルの調整の値（例 `{"adj": 30000}`）。名前と既定の値は形ごとに決まっている（下の「調整の値」）。書かなければExcelの既定の形 |
| `textbox` | テキスト ボックス（`true`）。形は `rect` で、白地に灰色の枠、黒の文字になる |
| `text` | 図形の文字。改行は `\n`。線には書けない |
| `textLink` | 図形の文字を結ぶセル（同じシートの番地。例 `"C9"`）。図形の文字がそのセルの表示（表示形式つき）になり、セルを変えると変わる。Excelで図形を選んで数式バーに `=C9` と入れるのと同じで、画面ではユーザーも数式バーで結べる。`text` より優先する |
| `bind` | `text` の `{{名前}}` に入れるセル（[SVGの文字をセルの値と結ぶ](#svgの文字をセルの値と結ぶbind) と同じ書き方。例 `"text": "合計 {{total}} 件", "bind": {"total": "E10"}`） |
| `from`・`to` | コネクタ（線）の始点・終点をつなぐ図形と接続点（下の「接続点とコネクタ」） |
| `s` | 見た目（下の表）。書かない項目は、Excelが新しい図形に付ける見た目になる |

- 並べた順に奥から手前へ描く（後の図形が手前）。`images` の画像は、`shapes` より奥に描く。
- `shapes` には、図形のほかに、画像（`asset` を持つもの。項目は [画像](#画像) と同じ）とグループ（`group` を持つもの。下の「グループ」）も入る。
  画像と図形を重ねる順に並べたいとき、画像を図形とグループにしたいときは、画像も `shapes` に書く。
- 1シートに1000個まで（グループと、グループの中の図形・画像も数える）。画像はそのうち100枚まで。
- 行や列を挿入・削除すると、`textLink` と `bind` の番地も数式と同じくずれ、結んだセルを削除すると `#REF!` になる。
- 図形の文字は、形ごとに決まった文字の範囲（矢印なら軸の部分、ひし形なら中央）の、左右7.2pt・上下3.6ptの余白の内側に入り、幅で折り返す。
  行の間隔は、Excelと同じく文字の大きさのおよそ1.7倍（游ゴシック。メイリオは1.95倍）である。
  範囲からはみ出した文字は、Excelと同じく切れて見えないので、行数に合う高さにする（11ptの文字なら、1行で35px、2行で60px、3行で85px以上）。
- `bind` にない `{{名前}}`、`text` に出てこない `bind` の名前、`#REF!` になった結び付きは、ビルドが「注意:」で知らせる。

見た目（`s`）は次のとおりである。
既定は、Excelが新しい図形に付ける見た目（デスクトップ版Excel 2021で測った値）で、図形・線・テキスト ボックスで違う。
線・円弧（`arc`）・かっこ（`bracketPair`・`leftBrace` など）は、Excelと同じく塗りなしの線で描かれる。

| 項目 | 値 | 既定（図形 / 線・円弧・かっこ / テキスト ボックス） |
|---|---|---|
| `fill` | 塗りつぶしの色 `#rrggbb` か `none` | `#4472c4` / `none` / `#ffffff` |
| `line` | 枠線の色 `#rrggbb` か `none` | `#172c51` / `#4472c4` / `#bcbcbc` |
| `lineWidth` | 枠線の太さ（pt、0.25〜100） | 1 / 0.5 / 0.75 |
| `lineDash` | `solid`（実線）、`sysDot`（点線（丸））、`sysDash`（点線（角））、`dash`（破線）、`dashDot`（一点鎖線）、`lgDash`（長破線）、`lgDashDot`（長鎖線）、`lgDashDotDot`（長二点鎖線） | `solid` |
| `headEnd`・`tailEnd` | 線の始点・終点の矢印。`none`、`triangle`（矢印）、`arrow`（開いた矢印）、`stealth`（鋭角矢印）、`diamond`（ひし形矢印）、`oval`（円形矢印） | `none` |
| `font` | フォント名（セルの `font` と同じ） | `Yu Gothic` |
| `size` | 文字の大きさ（pt、1〜400） | 11 |
| `bold`・`italic`・`underline`・`strike` | `true` / `false` | `false` |
| `color` | 文字の色 `#rrggbb` | `#ffffff` / `#000000` / `#000000` |
| `align` | `left`・`center`・`right` | `left` |
| `valign` | `top`・`middle`・`bottom` | `top` |
| `shadow`・`glow`・`softEdge`・`reflection` | 図形の効果（下の「図形の効果」） | なし |

### グループ

グループは、Excelの「グループ化」と同じく、図形や画像をまとめて1つとして動かし、回し、大きさを変えるものである。
`shapes` に、`group`（中の図形・画像・グループの配列。奥から手前の順）を持つオブジェクトとして書く。

```json
{"id": "step-a", "group": [
  {"id": "box-a", "shape": "flowChartProcess", "x": 0, "y": 0, "w": 120, "h": 48, "text": "受付", "s": {"align": "center", "valign": "middle"}},
  {"id": "note-a", "shape": "wedgeRectCallout", "x": 130, "y": -10, "w": 90, "h": 36, "text": "1日以内"}
], "r": 2, "c": 1, "x": 0, "y": 0}
```

| 項目 | 意味 |
|---|---|
| `id` | グループのID（図形のIDと同じ決まり） |
| `group` | 中の図形・画像・グループ（2つ以上）。中のものは `r`・`c` を書かず、`x`・`y` をグループの左上からの位置（px）で書く |
| `r`・`c`・`x`・`y` | グループの左上を置くセルとずれ（図形と同じ）。グループの中のグループは、`x`・`y` だけ |
| `rot`・`flipH`・`flipV` | グループ全体の回転と反転（中のものはグループと一緒に回って見える） |

- グループの大きさは、中のものを合わせた箱で決まるので、`w`・`h` は書かない（90°ほど回したものは、回した後の箱で数える。Excelと同じ）。
- 中のもののうち一番左上が、グループの左上になる（`x`・`y` の小さいほうに余白を空けても詰まる）。
- 入れ子は16段まで。

### 接続点とコネクタ

コネクタは、Excelと同じく、図形の接続点につなぐ線である。
線の図形（`line`・`straightConnector1`・`bentConnector3`・`curvedConnector3` など）に `from`（始点）と `to`（終点）を書く。

```json
{"id": "flow-1", "shape": "bentConnector3", "r": 0, "c": 0, "x": 0, "y": 0, "w": 0, "h": 0,
 "from": {"id": "box-a", "site": 3}, "to": {"id": "box-b", "site": 1}, "s": {"tailEnd": "triangle"}}
```

- `id` はつなぐ図形か画像のID（グループの中のものでもよい。グループそのものと、コネクタ自身にはつなげない）。
  `site` は接続点の番号（0始まり）。
- 両端をつないだコネクタの位置・大きさ・回転・反転・形（`bentConnector2`〜`5` など）は、つないだ図形からExcelと同じ規則で決まるので、`r`・`c`・`x`・`y`・`w`・`h` は 0 でよい。
  ページは読み込んだときに経路を引き、ユーザーが図形を動かすと引き直す。xlsxにしても、Excelのつながりのまま渡る。
- カギ線（`bentConnector3`）は、接続点の向きに出て、図形の間のすき間の真ん中で曲がる。
  曲線（`curvedConnector3`）も同じ所を通る曲線になり、直線（`straightConnector1`）は接続点どうしをまっすぐ結ぶ。
- 片方だけつないだコネクタは、つないでいない端が書いた位置（`r`・`c`・`x`・`y`・`w`・`h`・反転で決まる線の端）のままになる。

よく使う形の接続点は次のとおりである（向きは、コネクタがその点から出る向き）。
ほかの形は、`assets/shape-defs.js` の各形の `cx`（[向き, x, y] の並び）にある。

| `shape` | 接続点 |
|---|---|
| `rect`・`roundRect`・`diamond`・`flowChartProcess`・`flowChartDecision`・`flowChartTerminator`・`flowChartDocument`・`rightArrow` | 0 上、1 左、2 下、3 右 |
| `ellipse`・`flowChartConnector` | 0 上、1 左上、2 左、3 左下、4 下、5 右下、6 右、7 右上 |
| `hexagon` | 0 右、1 右下、2 左下、3 左、4 左上、5 右上 |
| `triangle` | 0 頂点、1 左の辺、2 左下、3 下、4 右下、5 右の辺 |
| `wedgeRectCallout` | 0 上、1 左、2 下、3 右、4 吹き出しの先 |
| 画像 | 0 上、1 左、2 下、3 右（四角形と同じ） |

### 図形の効果

影・光彩・ぼかし・反射は、Excelの「図形の書式」→「図形の効果」と同じものを、`s` に書く。

```json
"s": {"shadow": "outerBottomRight", "glow": {"color": "#ffc000", "size": 8, "transparency": 0.6}, "softEdge": 5,
      "reflection": {"transparency": 0.5, "size": 55, "distance": 0, "blur": 0.5}}
```

| 項目 | 値 |
|---|---|
| `shadow` | 影のプリセットの名前（下の表）か、値を変えた影 `{"preset": 名前, "color": "#rrggbb", "transparency": 0〜1, "size": 1〜200（%）, "blur": 0〜100（pt）, "angle": 0〜359.9（度。0が右、90が下）, "distance": 0〜200（pt）}`（変えた値だけ書く） |
| `glow` | 光彩 `{"color": "#rrggbb", "size": 0.5〜150（pt）, "transparency": 0〜1}`。Excelのギャラリーは、テーマのアクセントの色（`#4472c4`・`#ed7d31`・`#a5a5a5`・`#ffc000`・`#5b9bd5`・`#70ad47`）の5・8・11・18pt、透明度 0.6 |
| `softEdge` | ぼかし（ソフトエッジ）の大きさ（pt、0.5〜100）。Excelのギャラリーは 1・2.5・5・10・25・50 |
| `reflection` | 反射 `{"transparency": 0〜1, "size": 1〜100（%、図形の高さに対する反射の長さ）, "distance": 0〜100（pt、図形との間）, "blur": 0〜100（pt）}`。Excelのギャラリーは、`size` 35〜92、`distance` 0・4・8、`transparency` 0.5、`blur` 0.5 |

影のプリセット（Excelの影のギャラリーと同じ並び）は次のとおりである。

| 分類 | `shadow` |
|---|---|
| 外側 | `outerBottomRight`（オフセット: 右下）、`outerBottom`（下）、`outerBottomLeft`（左下）、`outerRight`（右）、`outerCenter`（中央）、`outerLeft`（左）、`outerTopRight`（右上）、`outerTop`（上）、`outerTopLeft`（左上） |
| 内側 | `innerTopLeft`（内側: 左上）、`innerTop`、`innerTopRight`、`innerLeft`、`innerCenter`（中央）、`innerRight`、`innerBottomLeft`、`innerBottom`、`innerBottomRight` |
| 透視投影 | `perspectiveUpperLeft`（透視投影: 左上）、`perspectiveUpperRight`（右上）、`perspectiveBelow`（下）、`perspectiveLowerLeft`（左下）、`perspectiveLowerRight`（右下） |

- 面取り・3-D 回転・図形のスタイルは書けない。

### 形の名前

よく使う形は次のとおりである。
全部の名前は、分類と日本語の名前つきで `assets/shapes.js` の `GALLERY` と `NAMES` にある（画面の「挿入」→「図形」と同じ並び）。

| 分類 | `shape` |
|---|---|
| 線 | `line`（直線）、`straightConnector1`（矢印にする線。`tailEnd` を付ける）、`bentConnector3`（カギ線）、`curvedConnector3`（曲線） |
| 四角形 | `rect`（正方形/長方形）、`roundRect`（角丸）、`snip1Rect`（1つの角を切り取る）、`round2SameRect`（上の2つの角を丸める） |
| 基本図形 | `ellipse`（楕円）、`triangle`（二等辺三角形）、`rtTriangle`（直角三角形）、`diamond`（ひし形）、`parallelogram`（平行四辺形）、`trapezoid`（台形）、`pentagon`、`hexagon`、`octagon`、`can`（円柱）、`cube`（直方体）、`plus`（十字形）、`donut`、`foldedCorner`（メモ）、`heart`、`lightningBolt`（稲妻）、`sun`、`moon`、`cloud`（雲）、`smileyFace`、`arc`（円弧）、`bracketPair`（大かっこ）、`bracePair`（中かっこ）、`leftBrace`・`rightBrace` |
| ブロック矢印 | `rightArrow`・`leftArrow`・`upArrow`・`downArrow`、`leftRightArrow`、`upDownArrow`、`quadArrow`（四方向）、`bentArrow`（折線）、`uturnArrow`、`curvedRightArrow`、`stripedRightArrow`、`notchedRightArrow`（V字型）、`homePlate`（五方向）、`chevron`（山形）、`circularArrow`（環状） |
| フローチャート | `flowChartProcess`（処理）、`flowChartAlternateProcess`（代替処理）、`flowChartDecision`（判断）、`flowChartInputOutput`（データ）、`flowChartPredefinedProcess`（定義済み処理）、`flowChartDocument`（書類）、`flowChartMultidocument`（複数書類）、`flowChartTerminator`（端子）、`flowChartPreparation`（準備）、`flowChartManualInput`（手操作入力）、`flowChartConnector`（結合子）、`flowChartMagneticDisk`（磁気ディスク） |
| 星とリボン | `star5`・`star8` など、`irregularSeal1`（爆発）、`ribbon2`、`wave`（波線）、`verticalScroll`（巻物） |
| 吹き出し | `wedgeRectCallout`（四角形）、`wedgeRoundRectCallout`（角を丸めた四角形）、`wedgeEllipseCallout`（円形）、`cloudCallout`（雲形）、`borderCallout1`（線） |
| 数式図形 | `mathPlus`、`mathMinus`、`mathMultiply`、`mathDivide`、`mathEqual`、`mathNotEqual` |

### 調整の値（adj）

調整の値は、黄色いハンドルで変わる形の割合で、多くは図形の短い辺か幅・高さに対する100000分率である。
すべての形の名前と既定の値は、`assets/shape-defs.js` の各形の `av` にある。
よく使うものは次のとおりである。

| `shape` | 調整（既定） | 変わるもの |
|---|---|---|
| `roundRect`、`snip1Rect` | `adj`（16667） | 角の丸み・切り取りの大きさ（短い辺に対する割合。50000まで） |
| `rightArrow` などのブロック矢印 | `adj1`（50000）、`adj2`（50000） | 軸の太さ（高さに対する割合）、矢じりの長さ（短い辺に対する割合） |
| `wedgeRectCallout`、`wedgeRoundRectCallout`、`wedgeEllipseCallout` | `adj1`（-20833）、`adj2`（62500） | 吹き出しの先の位置（図形の中心からのずれ。幅・高さに対する割合。例 `{"adj1": -60000, "adj2": 80000}` で左下へ） |
| `chevron`、`homePlate` | `adj`（50000） | 先のとがりの長さ（短い辺に対する割合） |
| `bentConnector3` | `adj1`（50000） | 折れ曲がる位置（幅に対する割合） |
| `can`、`cube` | `adj`（25000） | 上の面の厚み（短い辺に対する割合） |
| `plus`、`donut`、`frame` | `adj`・`adj1`（25000・25000・12500） | 腕・輪・枠の太さ |

## 編集状態（AIに渡すテキスト）

「AIに渡す」は、既定でTOONの形式で書き出す。
1行目の `EXCEL_HTML_STATE_V1 TOON` で形式を示し、最後の行の `EXCEL_HTML_STATE_END` で、テキストが最後まであることを示す。
その間の行は、下のJSONと同じオブジェクトを、TOON（仕様4.4、[toon-format/spec](https://github.com/toon-format/spec)）で書いたものである。

```text
EXCEL_HTML_STATE_V1 TOON
schema: excel-html-state/v1
workbookId: estimate-2026-acme
baseRevision: "sha256:…"
exportedAt: "2026-11-17T01:23:45.678Z"
workbook:
  schema: excel-html-workbook/v1
  id: estimate-2026-acme
  revision: "sha256:…"
  title: 見積明細
  activeSheet: main
  defaultStyle:
    font: Yu Gothic
    size: 11
  sheets[1]:
    - id: main
      name: 見積
      rows: 30
      cols: 8
      view:
        zoom: 100
      colWidths[5]: 90,220,70,100,110
      rowHeights[4]: 32,24,24,44
      freeze:
        rows: 3
        cols: 0
      merges[1]{r1,c1,r2,c2}:
        0,0,0,4
      cells:
        A1:
          t: s
          v: 見積明細
          s:
            bold: true
            size: 16
            align: center
        A4:
          t: s
          v: "00123"
          s:
            borderTop: 2px solid #217346
            borderRight: 1px solid #808080
            borderBottom: 1px solid #808080
            borderLeft: 1px solid #808080
            numFmt: @
        B4:
          t: s
          v: "保守作業\n（月額）"
          s:
            borderTop: 2px solid #217346
            borderRight: 1px solid #808080
            borderBottom: 1px solid #808080
            borderLeft: 1px solid #808080
            wrap: true
        E4:
          t: f
          f: =C4*D4
          s:
            borderTop: 2px solid #217346
            borderRight: 1px solid #808080
            borderBottom: 1px solid #808080
            borderLeft: 1px solid #808080
            numFmt: "¥#,##0"
EXCEL_HTML_STATE_END
```

これは冒頭の例から作ったHTMLの編集状態で、`cells` はA1・A4・B4・E4だけを示している（実際のテキストには、すべてのセルが入る）。
シートの `view` も `zoom` だけを示している（実際には、どのシートにも、書き出した時点の `active`・`selection`・`scrollTop`・`scrollLeft` が入る）。
`values` などの省略形は、セルごとの形に広がっている。

TOONの読み方は次のとおりである。

- `名前: 値` の1行が1つの項目で、行頭の字下げ（空白2つで1段）が入れ子を表す。
- `colWidths[5]: 90,220,…` は要素が5つの配列である。
  `merges[1]{r1,c1,r2,c2}:` は、同じ項目名を持つオブジェクトを表にしたもので、次の行から1行が1要素になる。
  `[ ]` の数と実際の要素の数が合わないテキストは、途中で切れたか書き換えられたものとして拒む。
- `- ` で始まる行は、配列の要素である。
  要素がオブジェクトなら、最初の項目を `- ` の行に書き、残りの項目をその下にそろえて書く。
- 数・`true`・`false`・`null` と区別がつかない文字列、`:` `,` `"` `[` `]` `{` `}` を含む文字列、`-` か `#` で始まる文字列、前後に空白がある文字列は、`"00123"` のように引用符で囲む。
  改行は `\n`、引用符は `\"` と書く。

ダイアログの「形式」でJSONを選んだときは、次のように書き出す。

```text
EXCEL_HTML_STATE_V1
{"schema":"excel-html-state/v1","workbookId":"…","baseRevision":"sha256:…","exportedAt":"…","workbook":{…ブック全体…}}
```

`build.py --state` は、どちらの形式も読む。
差分ではなく、ブック全体の写しである。
値、型、数式、書式、空セル、結合、寸法、シートの順、開いているシート、シートごとの表示位置と倍率を含む。
画像を貼った場合は、使われている画像の中身（`assets`）も入るので、数MBになることがある。
途中で切れたテキストは拒否し、推測で補わない。
TOONでは、最後の行がないテキストと、`[ ]` の数が合わないテキストを、途中で切れたものとして扱う。
更新しないセルや、知らない業務用の項目を削除しない。
