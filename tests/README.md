# tests/ — ローカルテスト環境

`src/meta-ops.ts`(Office Scripts 用インタプリタ、単一ファイル・import/export
なし)を、実際の Excel/Power Automate を経由せずにローカルで検証するための
仕組み。テストランナーは Node 標準の `node:test`、外部ライブラリは
`typescript`(devDependency)のみ。

## 実行方法

```
npm install
npm test
```

`npm test` は次の2ステップを実行する(`package.json` の `scripts.test` 参照)。

1. `tsc -p tsconfig.json` でプロジェクト全体(`src/` `tests/` `types/`)を
   型チェックしつつ `dist/` に JS を出力する(型エラーがあればここで失敗する)
2. `node --test "dist/tests/**/*.test.js"` で `dist/tests/**/*.test.js` を実行する

型チェックだけ実行したい場合は `npm run build` を単独で実行する。

## 仕組み

### なぜ `src/meta-ops.ts` を直接 `require` できないか

Office Scripts の制約上、`src/meta-ops.ts` は単一ファイルで完結し、
`import`/`export` を一切持たない。そのため Node の CommonJS / ESM の
モジュールとしては読み込めない。

### tests/harness.ts

- `src/meta-ops.ts` をテキストとして読み込む
- `typescript` パッケージの `ts.transpileModule()` で型注釈だけを取り除いた
  JS に変換する(**型チェックはしない**。型チェックは `npm test` のビルド
  ステップ [`tsc -p tsconfig.json`] 側が担当する。`transpileModule` は
  単一ファイル変換であり、他ファイルの型情報を見ないため)
- `new Function(...)` でその JS を実行し、中で定義された `main` 関数を
  取り出して返す(`loadMain()`)

テストコードは以下のように使う。

```ts
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

const main = loadMain();
const workbook = new MockWorkbook(["Sheet1"]);
const responseText = main(workbook, JSON.stringify({ version: "0.1", ops: [] }));
const response = JSON.parse(responseText);
```

`loadMain()` は呼び出すたびに `src/meta-ops.ts` を再読み込み・再 transpile
する(キャッシュしない)。テスト間で `main` の実装がずれないようにするため。

### tests/mock/excel-mock.ts

`types/excelscript.d.ts` の型を満たす in-memory 実装。`MockWorkbook` /
`MockWorksheet` / `MockRange` / `MockTable` を提供する。

```ts
const workbook = new MockWorkbook(["Sheet1", "Data"]); // シート名省略時は ["Sheet1"]
const sheet = workbook.getWorksheet("Sheet1")!;
sheet.getRange("A1:B2").setValues([
  ["名前", "点数"],
  ["太郎", 90],
]);
```

セルは 2 次元配列ではなく `Map` で疎に保持している(巨大な固定サイズ配列を
確保しないため)。未設定セルの値は `""` として返る。

A1 形式のアドレス解決(`sheet.getRange(address)`)は以下をサポートする。

- 単一セル: `"A1"`
- 範囲: `"A1:B3"`(逆順指定 `"B3:A1"` も可。内部で正規化する)
- シート名つき: `"Sheet1!A1:B3"`、空白入りシート名 `"'My Sheet'!A1"`

アドレスにシート名が含まれ、かつ呼び出し元のシートと異なる場合はエラーに
なる(実際の Office Scripts の `Worksheet.getRange()` と同じ挙動)。

**未実装・既知の制約**(必要になった時点で育てる方針。詳細は各実装コメント参照):

- `getRange()` の引数省略(シート全体取得)はサポートしない
- テーブル(`Table`)は `getName()` のみの最小型で、作成手段(`addTable` 相当)
  はまだ無い

### 数式は評価しない(最重要の制約)

`setFormulas()` は文字列をそのまま保持するだけで、Excel のような数式評価
(セル参照の解決・再計算)は一切行わない。

- `values`(値)と `formulas`(数式)は**独立した**内部ストレージ。
  `setValues()` は values のみ、`setFormulas()` は formulas のみを更新する。
  実際の Excel のように「値を書くと数式ビューにも反映される」動作はしない
- `getFormulas()` は、そのセルに `setFormulas()` で明示的に数式を設定して
  いればその文字列を、していなければ `getValues()` の値をそのまま文字列化
  したものを返す(参照先セルを辿って計算し直すことはしない)

このため、`setFormulas` で `"=A1+A2"` を書いても `getValues()` は評価結果
の数値を返さない。数式の**構文**(どんな文字列を書き込もうとしたか)を
検証するテストは書けるが、数式の**計算結果**を検証するテストはこのモック
だけでは書けない(そのようなテストはクラウド側の統合テスト — T001 の
`tools/` — に委ねる)。

**この制約が数式エコーバックのテストに与える影響**(T004 で `setFormulas`
/ `fillFormulaColumn` を実装した際の申し送り): docs/SPEC.md の原則4は
「数式系命令は計算値をエコーバックする」ことを求めているが、モックが
数式を評価しない以上、エコーバックされる `values` は常に書き込み前の
空文字列(またはその列に既にあった値)のままになる。そのため
`tests/meta-ops.set-formulas.test.ts` / `tests/meta-ops.fill-formula-column.test.ts`
のエコーバックのテストは、「計算結果が正しい値になっている」ことではなく
以下の2点だけを検証する:

- 書き込んだ**数式文字列**が `getFormulas()` で読み戻せること(構文の保持)
- レスポンスの `preview`(エコーバック用フィールド)に、書き込んだセルの
  アドレスと `getValues()` の読み戻し結果が含まれる、という**仕組み自体**
  が動くこと(値そのものの正しさは検証できない)

数式の計算結果(先頭数セル/3行が意図した値になっているか)を検証する
テストは、このモックの制約上ローカルでは書けない。クラウド側の統合テスト
(T001 の `tools/`)に委ねる。

### src/meta-ops.ts の実装状況

骨格(T002)は以下のとおり。詳細は docs/SPEC.md の「インタプリタ骨格」を参照。

- payload の JSON パース(失敗時はクラッシュせず、`_parse` という合成 id
  を持つ結果1件のエラー封筒を返す)
- リクエスト封筒の受理(`ops` / `options` の取り出し)
- `dispatch()`: 未知の `op` には `UNKNOWN_OP` エラーを投げる
  (個々の命令ハンドラは `dispatch()` の `switch` に追加していく)
- `results` + `summary` を持つレスポンス封筒の生成
- `options.stopOnError`(デフォルト `true`)に従い、失敗後の後続 op を
  `skipped: true` として結果に積む

命令ハンドラの実装状況(タスク単位。詳細は各タスクの
`tasks/T0xx-*/report.md` を参照):

- T003: A群(観察系)6命令 — `getWorkbookInfo` / `getSheetSchema` /
  `readRange` / `scanFormulaErrors` / `sampleRows` / `findCells`
- T004: B群(書き込み系)5命令 — `writeRange` / `setFormulas` /
  `fillFormulaColumn` / `appendRows` / `clearRange`、および F群(メタ)
  3命令 — `assert` / `comment` / `addCellComment`。dryRun・MERGED_CELL・
  シート名自動クオート・数式エコーバックの横断的な原則もここで実装
- T005: C群(構造系)7命令 — `addSheet` / `renameSheet` / `deleteSheet` /
  `createTable` / `insertRows` / `insertColumns` / `deleteRows` /
  `deleteColumns`、D群(整形系)5命令 — `applyFormat` / `autofitColumns` /
  `setColumnWidth` / `freezePanes` / `conditionalFormat`、A群の残り2命令 —
  `getLayoutMap` / `captureRangeImage`。破壊的操作(`deleteSheet` /
  `deleteRows` / `deleteColumns`)の confirm 必須、C・D群書き込みの dryRun
  対応も横断的に実装。これで v0.1 の命令カタログは E群(集計・応用)を
  残すのみになった
- 未実装(以降のタスク): E群(集計・応用系) — `sortRange` / `sortTable` /
  `filterTable` / `clearFilters` / `addChart`

## テストの追加方法

`tests/` 配下に `*.test.ts` を置くだけでよい。`node:test` の `test()` を
使い、`tsc` のビルド対象(`tsconfig.json` の `include`)にも自動的に含まれる
(`tests/**/*.ts` を指定しているため)。

```ts
// tests/some-feature.test.ts
import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

test("...", function () {
  // ...
});
```

サンプル:

- `tests/meta-ops.smoke.test.ts` — `main()` の骨格(封筒生成・
  UNKNOWN_OP・不正 JSON・stopOnError)に対する煙テスト
- `tests/mock/excel-mock.test.ts` — モック自体の単体テスト
