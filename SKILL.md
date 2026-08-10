---
name: excel-meta-ops
description: >-
  SharePoint Online 上の Excel ブックを読み取り・分析・集計・書き込み・整形・構造変更するための
  スキル。ユーザーから「この Excel(ブック/シート/表)を見て」「データを集計して」「シートに
  書き込んで/数式を入れて」「グラフを作って」「体裁を整えて」「列や行を追加/削除して」
  「テーブルを並べ替え・フィルターして」など、Excel ブックに対する読み取りまたは変更の依頼が
  あった場合に使用される。Excel Online (Business) の「スクリプトの実行(ビジネス)」ツールを、
  このスキルに定義された命令セット(ops)の形式で呼び出す手順を提供する。
---

# Excel メタ命令セット活用ガイド

Excel ブックを観察・操作する AI 向けバッチ API。op 名・パラメータ名は英語表記、説明は日本語。
このファイル1枚で完結する。

## 1. 概要

呼び出すツールは Excel Online (Business) の「スクリプトの実行(ビジネス)」。実行時に埋めるのは
`file`(対象ブック)と `payload`(命令列の JSON 文字列)の2つのみ(他は固定値設定済み)。

- 1 回の呼び出し = **ops(命令)の配列**。レート制限(10秒3回・1日1600回)が厳しいため観察・
  書き込みは極力 1 バッチにまとめる
- 命令は6群: **A**観察 / **B**書き込み / **C**構造 / **D**整形 / **E**集計・応用 / **F**メタ
- 各命令に `id` を付け、結果もその `id` で対応する。**全命令が結果を返す**(書き込み系も
  書いた範囲・計算後の値をエコーバックし、「実行できた」だけでなく「意図通りだった」を確認可能)

## 2. 呼び方

`payload` は JSON オブジェクトではなく **`JSON.stringify` した文字列**を渡す。

リクエスト封筒:
```json
{
  "version": "0.1",
  "options": { "stopOnError": true, "dryRun": false, "maxCellsPerRead": 5000 },
  "ops": [
    { "id": "r1", "op": "getWorkbookInfo" },
    { "id": "w1", "op": "writeRange", "target": "Sheet1!A1", "values": [["名前", "点数"]] }
  ]
}
```

- `stopOnError`(既定 `true`): 失敗以降は `skipped: true` でスキップ。`false` なら独立実行
- `dryRun`(既定 `false`): 実変更せず結果だけ返す。`delete*` の `confirm: true` 要求は免除
- `maxCellsPerRead`(既定 `5000`): `readRange.maxCells` の上限。超過指定は `LIMIT_EXCEEDED`
- `target`: 原則 `シート名!A1`(省略時アクティブシート、空白入り名は `'名'!A1`、数式内も自動
  クオート)。テーブルは `table` で名前指定

レスポンス封筒:
```json
{
  "version": "0.1",
  "results": [
    { "id": "r1", "ok": true, "data": { "sheets": ["..."] } },
    { "id": "w1", "ok": false, "error": { "code": "SHEET_NOT_FOUND", "message": "...", "hint": "getWorkbookInfo でシート名を確認してください。" } }
  ],
  "summary": { "total": 2, "succeeded": 1, "failed": 1, "skipped": 0 }
}
```

`error.hint` を読んで自己修復する(3節)。

> **注意**: この直接呼び出し構成は環境によって初回動作が未検証のことがある。まず
> `getWorkbookInfo` 1件で疎通確認してから本運用に進むこと。

## 3. 原則

1. **観察してから書く**: `getWorkbookInfo` → `getSheetSchema` → `sampleRows` の順。座標のない
   観察は編集に使えない
2. **計算はハードコードせず数式で書く**(`setFormulas`/`fillFormulaColumn`)
3. **少数の数式で `preview` 確認 → 範囲を広げる**二段構え。オフバイワン等は無エラーで静かに
   間違う
4. **書き込みバッチの締めに必ず `scanFormulaErrors`**
5. **破壊的操作(`deleteSheet`/`deleteRows`/`deleteColumns`/`clearRange`)は単独バッチ+直前
   `assert`+`dryRun`プレビュー+`confirm: true`**(4.6節)
6. **`error.hint` で自己修復**(3〜5回目安に無限ループ回避)
7. **視覚把握は段階的に**: `getSheetSchema` → 結合セル多い/方眼紙状なら `getLayoutMap` →
   それでも不明な帳票のみ `captureRangeImage`
8. **既存ブックの慣習に従う**: 入力セルの書式は `getSheetSchema(detectInputCells: true)` で
   検出可(既定オフ、コスト高)
9. **判断で入れた仮定値は `addCellComment` で出所を記録**

## 4. ワークフロー別ガイド

### 4.1 未知のブックを調べる

シート名が分かる前に詳細観察できないため2バッチに分ける。

```json
{ "version": "0.1", "ops": [{ "id": "info", "op": "getWorkbookInfo" }] }
```
```json
{ "version": "0.1", "ops": [
  { "id": "schema", "op": "getSheetSchema", "sheet": "Sheet1" },
  { "id": "sample", "op": "sampleRows", "sheet": "Sheet1", "count": 5 }
] }
```

### 4.2 表データを分析・集計する

```json
{ "version": "0.1", "ops": [
  { "id": "col", "op": "fillFormulaColumn", "sheet": "Sales", "headerName": "小計", "formula": "=C2*D2" },
  { "id": "sum", "op": "setFormulas", "target": "Sales!G1", "formulas": [["合計"], ["=SUM(E2:E100)"]] },
  { "id": "err", "op": "scanFormulaErrors" }
] }
```

### 4.3 ブックに書き込む・数式を入れる

```json
{ "version": "0.1", "ops": [
  { "id": "hdr", "op": "writeRange", "target": "Report!A1", "values": [["商品", "数量", "単価", "金額"]] },
  { "id": "rows", "op": "appendRows", "sheet": "Report", "values": [["りんご", 10, 120], ["みかん", 20, 80]] },
  { "id": "amt", "op": "fillFormulaColumn", "sheet": "Report", "headerName": "金額", "formula": "=B2*C2" },
  { "id": "err", "op": "scanFormulaErrors" }
] }
```

不一致は `SIZE_MISMATCH`、結合セル一部への書き込みは `MERGED_CELL`(hint 参照)。

### 4.4 帳票・不定形レイアウトを扱う

結合セル多い/方眼紙状の兆候があれば段階的にエスカレーション(原則7)。

```json
{ "version": "0.1", "ops": [{ "id": "layout", "op": "getLayoutMap", "sheet": "申請書" }] }
```

それでも把握しきれない不規則なレイアウトのみ、範囲を絞って画像取得(単独バッチ推奨)。

```json
{ "version": "0.1", "ops": [{ "id": "img", "op": "captureRangeImage", "target": "申請書!A1:H30" }] }
```

### 4.5 レポート/グラフを作る

テーブル化 → 並べ替え → グラフ化 → 体裁の順で組み立てる例。

```json
{ "version": "0.1", "ops": [
  { "id": "tbl", "op": "createTable", "target": "Data!A1:D50", "name": "SalesTable" },
  { "id": "sort", "op": "sortTable", "table": "SalesTable", "keys": [{ "column": "金額", "ascending": false }] },
  { "id": "chart", "op": "addChart", "sheet": "Data", "sourceRange": "A1:B10", "chartType": "bar", "title": "商品別売上" },
  { "id": "fmt", "op": "applyFormat", "target": "Data!A1:D1", "format": { "bold": true, "fill": "#DDEBF7" } }
] }
```

### 4.6 構造を変更する(破壊的操作)

削除は取り消せない。単独バッチ + 直前 `assert` + `confirm: true` が必須の型(原則5)。事前に
同じ ops へ `options: { "dryRun": true }` を付けて(`confirm` は不要)プレビューしてから
本実行するとよい。

```json
{ "version": "0.1", "ops": [
  { "id": "chk", "op": "assert", "condition": { "type": "sheetExists", "sheet": "旧データ" } },
  { "id": "del", "op": "deleteSheet", "sheet": "旧データ", "confirm": true }
] }
```

`deleteRows`/`deleteColumns` も同型。`clearRange` は `confirm` 不要だが同じ慣習を推奨。

## 5. 命令カタログ

実装(v0.1)準拠。`?` は任意(既定値を括弧内に記載)、無印は必須。

### A. 観察系

| op | パラメータ | 返却/備考 |
|---|---|---|
| `getWorkbookInfo` | なし | `sheets`/`tables`/`definedNames` |
| `getSheetSchema` | `sheet`、`detectInputCells?`(false) | `hasData`/`headerRow`/`rowCount`/`columns`(type)/`emptyColumns`。`true` 時のみ `inputCells`(書式ベース候補) |
| `readRange` | `target`、`mode?`(both)、`maxCells?`(既定 `options.maxCellsPerRead`=5000) | `values`/`formulas`/`truncated`(6節) |
| `scanFormulaErrors` | `sheet?`(全シート) | `errors`(sheet/address/errorType)/`truncated`(6節) |
| `sampleRows` | `sheet`\|`table`、`count?`(5)、`position?`(head) | `header`/`rows`。`sheet` 指定時 `headerAssumed` は常に true(先頭行を機械的にヘッダ扱い) |
| `findCells` | `sheet`、`query`、`matchCase?`(false)、`entireCell?`(false) | `hits`(address/value)/`truncated`(6節) |
| `getLayoutMap` | `sheet`、`range?`(usedRange) | `mergedAreas`/`fillRegions`/`borderedRegions`/`hiddenRows`・`Columns`/`columnWidths`(extreme)/`textOrientations` |
| `captureRangeImage` | `target`、`maxSize?`(無制限) | `image`(PNG base64)。ペイロード大、単独バッチ推奨 |

### B. 書き込み系

| op | パラメータ | 返却/備考 |
|---|---|---|
| `writeRange` | `target`、`values`(2次元配列) | コロン無しは寸法自動決定、コロン有りは寸法一致必須(不一致→`SIZE_MISMATCH`)。結合セル一部→`MERGED_CELL` |
| `setFormulas` | `target`、`formulas`(2次元配列の文字列) | `preview`(計算後値、先頭5セル)を返す。A1形式のみ。寸法規約は `writeRange` と同じ |
| `fillFormulaColumn` | `sheet`、`headerName`、`formula`(先頭行基準テンプレ)、`table?`(省略時 `sheet` usedRange) | `column`/`preview`(先頭3行)。相対参照は自動シフト(`$` 絶対行は不動) |
| `appendRows` | `values`、`table`\|`sheet` | `table` はテーブル末尾、`sheet` は usedRange 直下 |
| `clearRange` | `target`、`what`(contents\|formats\|all) | 破壊的だが `confirm` 不要(`assert`+`dryRun` 推奨) |

### C. 構造系

| op | パラメータ | 返却/備考 |
|---|---|---|
| `addSheet` | `name`、`position?`(0-based) | 既存同名→`SHEET_EXISTS` |
| `renameSheet` | `sheet`、`newName` | 衝突→`SHEET_EXISTS` |
| `deleteSheet` | `sheet`、`confirm: true`(必須。dryRun中は不要) | - |
| `createTable` | `target`(ヘッダ含む範囲)、`name?`、`hasHeaders?`(true) | 名前衝突→`INVALID_PARAMS` |
| `insertRows`/`insertColumns` | `sheet`、`at`(1-based)、`count` | 挿入位置以降をシフト |
| `deleteRows`/`deleteColumns` | `sheet`、`at`、`count`、`confirm: true`(必須) | シフトして削除 |

### D. 整形系

| op | パラメータ | 返却/備考 |
|---|---|---|
| `applyFormat` | `target`、`format`(最低1フィールド) | `numberFormat`/`bold`/`italic`/`fontSize`/`fontColor`/`fill`("none"で解除)/`hAlign`/`vAlign`/`wrap`/`borders`(all\|outline\|none) |
| `autofitColumns` | `sheet`、`columns?`(usedRange) | - |
| `setColumnWidth` | `sheet`、`columns`、`width` | - |
| `freezePanes` | `sheet`、`rows?`、`columns?`(少なくとも一方必須) | 指定行・列より上・左を固定 |
| `conditionalFormat` | `target`、`preset`(colorScale\|dataBar\|cellValue)、`rule?`(cellValue時必須) | `rule`: `{operator, formula1, formula2(between系のみ), fill?}` |

### E. 集計・応用系

| op | パラメータ | 返却/備考 |
|---|---|---|
| `sortRange` | `target`、`keys[{column:数値(1-based相対位置), ascending}]` | - |
| `sortTable` | `table`、`keys[{column:ヘッダ名文字列, ascending}]` | `sortRange` と違い `column` は文字列 |
| `filterTable` | `table`、`column`(ヘッダ名)、`criteria`(値配列 \| `{operator, value}`) | operator: equals/notEquals/greaterThan(OrEqual)/lessThan(OrEqual)/contains/beginsWith/endsWith。ワイルドカードは自動エスケープ |
| `clearFilters` | `table` | - |
| `addChart` | `sheet`、`sourceRange`(ローカルアドレス)、`chartType`(line\|bar\|pie\|scatter)、`title?`、`position?` | `bar` = 縦棒(`columnClustered`) |

### F. メタ

| op | パラメータ | 返却/備考 |
|---|---|---|
| `assert` | `condition`: `{type:"sheetExists",sheet}`\|`{"tableExists",table}`\|`{"rangeNotEmpty",target}`\|`{"headerEquals",target,headers}` | 不成立は結果でなく `ASSERT_FAILED` エラー |
| `comment` | `text` | no-op、実行ログ用 |
| `addCellComment` | `target`(単一セルのみ)、`text` | 仮定値の出所記録用 |

### エラーコード

`UNKNOWN_OP`(未知op) / `INVALID_PARAMS`(パラメータ不備全般) / `INVALID_RANGE`(target形式不正等)
/ `LIMIT_EXCEEDED`(maxCells超過) / `SHEET_NOT_FOUND`(hintに実在シート名) / `TABLE_NOT_FOUND` /
`SHEET_EXISTS` / `SIZE_MISMATCH` / `MERGED_CELL`(hintにアンカー) / `CONFIRM_REQUIRED`(confirm
無し) / `ASSERT_FAILED` / `INTERNAL_ERROR`(想定外。JSON壊れは`id:"_parse"`)

## 6. 制約

- `readRange`/`findCells`/`scanFormulaErrors` は既定上限(5000セル/100件)超過でも
  `truncated: true` を返すだけでエラーにならない。範囲分割や `sampleRows` で概要をつかむ
- レート制限は**10秒に3回・1日1600回まで**。複数 `ops` を1回の呼び出しにまとめるのが前提
- 大きな書き込みや `captureRangeImage` は単独バッチ・範囲限定で行う
- 同一ブックへの並行書き込みは禁止。1ブックには直列に(前バッチ完了を待って)操作する
