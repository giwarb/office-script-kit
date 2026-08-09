# T003: 実装報告

- 結果: 完了(Round 2)
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

docs/SPEC.md の A 群(観察系)6 命令(`getWorkbookInfo` / `getSheetSchema` / `readRange` / `scanFormulaErrors` / `sampleRows` / `findCells`)を `src/meta-ops.ts` に実装した。あわせてインタプリタ基盤(パラメータ検証の共通ヘルパー、`LIMIT_EXCEEDED` を含むエラーコード運用)を整備し、実装に必要な範囲でモック(`tests/mock/excel-mock.ts`)・型定義(`types/excelscript.d.ts`)を拡張した。T001/T002 レビューの申し送り(should 2 件・nit 1 件)もあわせて解消した。

**Round 1 レビュー(NG)で以下を修正した:**

- **[must]** `Range.getCellProperties()` は実在しない ExcelScript API だった。公式リファレンス(`OfficeDev/office-scripts-docs-reference`)を直接 `curl` で取得し、`Range`/`RangeFont`/`RangeFill` の実在メンバを確認した上で、書式ベースの入力セル検出を実在 API のみ(候補 (b): 走査上限付きのセル単位読み取り)で作り直した。詳細は下記「[must] 対応の詳細」を参照
- **[should]** `sampleRows` の `sheet` 指定時ヘッダ扱い(先頭行を常にヘッダとみなす既知の割り切り)を、`headerAssumed` フラグの追加とテスト1件の追加で明示化した
- **[nit]** `getWorkbookInfo` の `definedNames` に参照式(`formula`)を追加した(`NamedItem.getFormula()` は実在 API と確認済み)

テストは新規 56 件を追加し、既存 14 件と合わせて `npm test` は **70 件**全て成功する。

## [must] 対応の詳細: 書式ベース入力セル検出の作り直し

### 何が誤っていたか

`types/excelscript.d.ts` の `Range.getCellProperties()` / `CellProperties` 系の型、`tests/mock/excel-mock.ts` のモック実装、`src/meta-ops.ts` の `getSheetSchema` はいずれも、セル単位の書式(フォント色・塗りつぶし色)を1回の呼び出しで一括取得できる架空の API `getCellProperties()` に依存していた。実際にはこの API は Office アドイン向け **Excel JavaScript API**(`Excel.Range.getCellProperties`, requirement set 1.9)にのみ存在し、Office Scripts が使う **ExcelScript** には存在しない。

### 確認方法

公式リファレンスリポジトリ `OfficeDev/office-scripts-docs-reference` の `docs/docs-ref-autogen/excelscript/*.yml` を `curl` で直接取得し、以下を確認した(WebFetch 経由の要約だけでなく、`grep`/`sed` で YAML 原文を直接読んだ)。

- `excelscript.range.yml`: `Range` の全メソッド名(約 120 件)を列挙。`getCellProperties` は存在しない。一方で `getCell(row, column): Range`、`getNumberFormat(): string`(**単数形。複数セルの場合は先頭セルの値のみ返す**)、`getNumberFormats(): string[][]`(**複数形。真のバルク API**)、`getNumberFormatCategories()` が実在することを確認。`getNumberFormat()` を当初 bulk API と誤認して実装していたこともこのタイミングで発覚し、合わせて `getNumberFormats()`(複数形)に修正した
- `excelscript.rangefont.yml` / `excelscript.rangefill.yml`: `getColor()` / `getBold()` は実在するが戻り値は単一値であり、複数セルレンジに対しては「先頭セル」の値を返す(混在検知のシグナルとしては使えない)。`getStrikethrough()` 等のみ「混在時は `null`」の明示がある
- `excelscript.worksheet.yml` / `excelscript.workbook.yml` / `excelscript.table.yml` / `excelscript.nameditem.yml`: 既存実装の `getVisibility`/`setVisibility`/`addTable(address, hasHeaders)`/`getHeaderRowRange()`/`getRangeBetweenHeaderAndTotal()`/`getNames()`/`addNamedItem(name, reference, comment)` はすべて実在シグネチャと一致。`NamedItem.getFormula()` の実在も確認

### 選んだ実装方式と理由

レビュー提示の 2 候補のうち、**(b) 走査上限付きのセル単位読み取り**を採用した。

- **(a)(一様性チェック+再帰分割)を不採用にした理由**: この方式は「複数セルレンジで `getColor()` が混在を検知可能な値(`null` 等)を返す」ことが前提だが、実際は先頭セルの値を黙って返す(と推定される)ため、二分割比較では「たまたま両先頭セルが同色」と「本当に一様」を区別できず正しさを保証できない。保証しようとすると結局 1×1 まで再帰することになり (b) と同じ走査量 + 再帰オーバーヘッドで劣る
- **(b) を採用した理由**: `Range.getCell(row, column)` で得た 1×1 レンジへの `getFormat().getFont().getColor()` は「先頭セル方式」の曖昧さが生じず、実在 API のみで正しさを保証できる唯一の方式

### 性能特性

- 走査上限 `MAX_FORMAT_SCAN_CELLS = 300`(定数)。超過時はエラーにせず `truncated: true` で「全セルは見ていない」ことを AI に申告(readRange の maxCells、findCells/scanFormulaErrors の 100 件上限と同じ non-fatal truncation で統一)
- Office Scripts はスクリプト全体が Excel Online 側で 1 回のサーバー実行として完結するため、セル単位呼び出しはネットワーク往復ではなくオブジェクトモデル走査の CPU コスト。とはいえ「セル単位ループ禁止」の制約の趣旨を尊重し、**bulk 手段が実在しないこの 1 箇所に限り、上限付きの例外として明示的に許容**した。上限値 300 は目安であり、実機計測に基づく値ではない(クラウド統合テストで調整すること)
- `types/excelscript.d.ts` の `Range.getCell()` の宣言コメントと `src/meta-ops.ts` の `MAX_FORMAT_SCAN_CELLS` 直前のコメントに判断根拠を記録済み

### 返却データの変更

`getSheetSchema` の `inputCells` を、走査上限の存在を伝えるオブジェクトに変更:

```
inputCells: {
  candidates: [{ address, reasons }, ...],
  scannedCells: number,
  totalDataCells: number,
  truncated: boolean,
}
```

## 変更・成果物

- `src/meta-ops.ts`: A 群 6 命令のハンドラ、検証・アドレス解決ヘルパー、書式ヒューリスティック。[must] 対応で `getSheetSchema` の入力セル検出を `getCell()` ベースの上限付き走査に作り直し。`getNumberFormat()`→`getNumberFormats()` に修正。`definedNames` に `formula` を追加。`sampleRows` に `headerAssumed` を追加
- `types/excelscript.d.ts`: 架空の `getCellProperties`/`CellProperties` 系を削除。`getCell`(実在)を追加。`getNumberFormats`(複数形)に修正。`RangeFont`/`RangeFill` に `getColor()`/`getBold()`(先頭セル方式であることをコメント明記)、`NamedItem.getFormula()` を追加
- `tests/mock/excel-mock.ts`: 上記 API 面の修正。`MockWorkbook` のアクティブシートをインデックス保持にリファクタ(T002 nit 恒久修正)
- `tests/mock/excel-mock.test.ts` / `tests/meta-ops.get-workbook-info.test.ts` / `tests/meta-ops.get-sheet-schema.test.ts` / `tests/meta-ops.sample-rows.test.ts`: 上記変更に追従・追加(走査上限超過時の `truncated: true` を固定するテスト、ヘッダ無しシートの既知挙動を固定するテスト等)
- `tests/meta-ops.read-range.test.ts` / `tests/meta-ops.scan-formula-errors.test.ts` / `tests/meta-ops.find-cells.test.ts`: Round 1 から変更なし
- `tests/README.md`: 実行コマンド記載修正(T002 should。Round 1 から変更なし)
- `tools/Invoke-Flow.ps1`: scriptId の記述修正(T001 should。Round 1 から変更なし)

## 検証

- `npm test` で全 **70 件** `ok`、`# fail 0`、終了コード 0 を確認
- [must] 対応後、公式リファレンスの YAML を取得し、`types/excelscript.d.ts` の全宣言のメンバ名・シグネチャを 1 つずつ突き合わせ、架空メンバが残っていないことを確認(`getCellProperties`/`CellProperties` 系が型定義・モック・実装のいずれからも消えていることを `grep` で再確認済み)
- `src/meta-ops.ts` に `import`/`export` が無いこと、単一ファイル・ExcelScript API のみの制約維持を目視確認
- バルク API(`getValues`/`getFormulas`/`getNumberFormats`)をレンジ単位 1 回で呼ぶ構造を再確認。唯一の例外(`getSheetSchema` の `getCell()` 上限付き走査)は bulk 手段が実在しないことに起因し、上限・truncated 付きで明示

## 仕様との意図的な差異・解釈

Round 1 レビューで妥当と判断済みの解釈(1〜7, 9)は変更なし。8(getCellProperties の実在性)は誤りと確定し、本ラウンドで実在 API のみの実装に置き換えた。3(definedNames)は [nit] 対応で `{name, formula}` に変更。

## 未解決・申し送り

- `MAX_FORMAT_SCAN_CELLS = 300` は目安値。クラウド統合テストで数百セル規模の書式走査の実行時間を計測し、必要なら調整すること
- `RangeFont.getColor()` 等の複数セルレンジに対する「先頭セル方式」は公式ドキュメントからの推定(ただし本実装は 1×1 セルでしか呼ばないため、どちらの解釈でも正しさに影響しない)
- T001 review の [nit] 3(`ping-cloud.ps1` の `.DESCRIPTION` 記述)は未対応(T006 で対応が適当)
- `getLayoutMap` / `captureRangeImage` は T005 に先送り
- B〜F 群は T004 以降のスコープ
