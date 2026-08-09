# T002: ローカルテスト環境(ExcelScript モック + node:test)

- 関連タスク: T001(クラウド疎通。並行進行中 — 本タスクは独立して進められる)

## 目的

成果物の中核は Office Scripts 用 TypeScript 単一ファイル `src/meta-ops.ts`(仕様: docs/SPEC.md)。クラウド(Power Automate)経由の実行は遅くレート制限もあるため、開発の主戦場となる**ローカル単体テスト環境**を作る: 自作の ExcelScript モックの上で `main(workbook, payload)` を実行し、`node:test` で検証できるようにする。

## やること

1. **Node プロジェクト初期化**: `package.json`(private、devDependencies は `typescript` のみ。それ以外の外部ライブラリ禁止)、`tsconfig.json`。`npm test` で「型チェック + 全テスト実行」が走るようにする
2. **ExcelScript 型宣言** `types/excelscript.d.ts`(自作・最小)
   - 公式の型パッケージは使わない。使う API 面だけ ambient 宣言し、実装の進行に合わせて育てる方針
   - 当面の範囲: `ExcelScript.Workbook` / `Worksheet` / `Range` / `Table` の基本(getWorksheets, getWorksheet, getActiveWorksheet, addWorksheet, getName, setName, getRange, getUsedRange, getValues/setValues, getFormulas/setFormulas, getRowCount/getColumnCount, getTables, getAddress 程度)
3. **ExcelScript モック** `tests/mock/excel-mock.ts`
   - 上記型宣言を満たす in-memory 実装(`MockWorkbook` 等)。セルは 2 次元配列で保持。A1 形式のレンジ解決(`Sheet1!A1:B3`、単一セル、シート省略)を自前実装
   - 数式の**評価**は実装しない(setFormulas は文字列を保持するだけ。値は明示的に設定されたもののみ)。この制約は tests/README.md に明記
4. **テストハーネス** `tests/harness.ts`
   - `src/meta-ops.ts` はエクスポートを持たない単一ファイル(Office Scripts 制約)。テストからは、ファイルを読み込み `typescript` の transpile API で JS 化し、`new Function('ExcelScript', ...)` 等でモックを注入して `main` を取り出す方式にする(src 側に export を書かせない)
5. **スケルトンと煙テスト**: `src/meta-ops.ts` に最小スケルトン(payload の JSON パース、リクエスト封筒の受理、未知の op に `UNKNOWN_OP` エラーを返す dispatch、`results` + `summary` のレスポンス封筒生成。docs/SPEC.md の「インタプリタ骨格」参照)を置き、`tests/meta-ops.smoke.test.ts` で「封筒が返る」「UNKNOWN_OP が返る」「不正 JSON でもクラッシュせずエラー封筒が返る」程度を検証
6. **ドキュメント** `tests/README.md`(ハーネスの仕組み、テストの書き方、モックの制約)。docs/TESTING.md は T001 が作成中のため**触らない**(統合は後続タスクで行う)

## 対象・入力

- 読む: CLAUDE.md、docs/SPEC.md(封筒仕様・インタプリタ骨格・「既知の制約」)
- 書く: `package.json` / `tsconfig.json` / `types/` / `tests/` / `src/meta-ops.ts`

## 完了条件

- `npm install` → `npm test` が成功し、型チェック(tsc --noEmit 相当)と node:test のテストが全件パスする
- `src/meta-ops.ts` が Office Scripts 制約(単一ファイル・import/export なし・ExcelScript API のみ)を満たしたまま、ローカルでテスト実行できる
- テストの追加が「tests/ に .test.ts を置くだけ」で済む構造になっている

## 制約・注意

- CLAUDE.md の制約に従う(外部ライブラリは devDependencies の typescript のみ。src はブラウザ/Node API 不使用)
- コミットはしない(メインセッションが行う)
- docs/TESTING.md と tools/ は T001 が並行作業中のため触らない
- Node は v22.13、npm 11.5 が利用可能
