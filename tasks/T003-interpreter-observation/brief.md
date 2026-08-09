# T003: インタプリタ基盤と観察系命令の TDD 実装

- 関連タスク: T001(クラウド疎通済み)、T002(ローカルテスト環境。ハーネスとモックを本タスクで拡張する)

## 目的

docs/SPEC.md のメタ命令セットのうち、AI の「観察→操作ループ」の起点となる観察系命令(A 群)を、ローカルテスト環境(T002 成果物)上でテスト駆動で実装する。合わせてインタプリタ基盤(封筒処理・オプション・エラー体系)を仕様どおりに完成させる。

## やること

1. **インタプリタ基盤の完成**(`src/meta-ops.ts`)
   - リクエスト封筒: `version` / `options`(`stopOnError` 既定 true、`dryRun` 既定 false、`maxCellsPerRead` 既定 5000)/ `ops[]`
   - レスポンス封筒: `results[]`(`id`/`ok`/`data` or `error{code,message,hint}` / `skipped`)+ `summary{total,succeeded,failed,skipped}`
   - エラーコード体系(docs/SPEC.md のエラーコード一覧)と、`error.hint` に AI 向け復旧ヒントを入れる方針の徹底
   - 入力検証: `INVALID_PARAMS`(必須パラメータ欠落・型不一致)を各命令共通の仕組みで
2. **観察系命令の実装**(docs/SPEC.md「A. 観察系」の表に準拠)
   - `getWorkbookInfo`: シート一覧(名前・可視性・usedRange 寸法)、テーブル一覧(名前・所属シート・範囲)、定義名
   - `getSheetSchema`: ヘッダ行推定、列型推定(number/text/date/mixed)、行数、空列位置、書式ベースの入力セル検出(青文字・塗りつぶしの慣習検出)
   - `readRange`: `mode`("values"|"formulas"|"both"、既定 "both")、`maxCells` 上限(超過時は先頭 N 行 + `truncated: true`)
   - `scanFormulaErrors`: エラー値セル一覧(アドレス + 種別、上限 100 件)。シート省略時は全シート
   - `sampleRows`: `sheet` or `table`、`count`(既定 5)、`position`("head"|"tail"|"random")
   - `findCells`: `query`、`matchCase?`、`entireCell?`(ヒットアドレス一覧、上限 100 件)
   - ※ `getLayoutMap` / `captureRangeImage` は T005 に先送り(スコープ外)
3. **モック拡張**(`tests/mock/excel-mock.ts` / `types/excelscript.d.ts`)
   - 観察系に必要な API 面を追加: シート可視性、usedRange、テーブル(範囲・ヘッダ)、定義名、セル書式(fontColor / fill / bold 程度)、など実装に必要な範囲で
   - T002 レビュー指摘の修正: `MockWorkbook.activeSheetName` がシートの `setName()` に追従しない問題
4. **テスト**: 各命令につき正常系 + 代表的な異常系(SHEET_NOT_FOUND、LIMIT_EXCEEDED、INVALID_PARAMS 等)を `tests/` に追加。`position: "random"` は決定的に検証できる形(件数・元データへの包含)で
5. **小修正(申し送り分)**
   - `tests/README.md`: 実行コマンドの記載を実際の `node --test "dist/tests/**/*.test.js"` に合わせる(T002 レビュー should)
   - `tools/Invoke-Flow.ps1`: コメント/Example に残る旧 `ms-officescript://` 形式の記述を、確定した「drive item ID 単体」の記述に修正(T001 レビュー should。コード動作は変えない)

## 対象・入力

- 読む: CLAUDE.md、docs/SPEC.md(A 群の表・エラーコード・「AIにとって使いやすいブック操作の原則」)、tests/README.md(ハーネスの仕組み)、tasks/T001-cloud-test-foundation/review.md・tasks/T002-local-test-harness/review.md(should/nit 指摘)
- 書く: `src/meta-ops.ts`、`tests/`、`types/excelscript.d.ts`、`tools/Invoke-Flow.ps1`(コメントのみ)

## 完了条件

- `npm test` が全件成功(既存 14 件 + 新規テスト)
- 観察系 6 命令が docs/SPEC.md の表の仕様(パラメータ名・返却データ・上限・既定値)どおりに動作する
- `src/meta-ops.ts` が Office Scripts 制約(単一ファイル・import/export なし・ExcelScript API のみ・getValues/setValues の一括操作)を維持している
- 仕様との意図的な差異(実装不能・未定義だった点の解釈)があれば report.md に列挙する

## 制約・注意

- CLAUDE.md の制約に従う。外部ライブラリ追加禁止
- コミットはしない(メインセッションが行う)
- Office Scripts の性能特性(セルアクセス毎の同期コスト)を意識し、ハンドラ実装はレンジ単位の一括 getValues/getFormulas で書く。セル単位ループでの API 呼び出しは禁止
- `getSheetSchema` の型推定・ヘッダ推定はヒューリスティックで良いが、判定ロジックをテストで固定すること(将来の変更検知のため)
- report.md の Write がガードレールで拒否された場合は、報告全文をテキストで返却する
