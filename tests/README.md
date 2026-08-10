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
  対応も横断的に実装
- T006: E群(集計・応用系)5命令 — `sortRange` / `sortTable` /
  `filterTable` / `clearFilters` / `addChart`。これで v0.1 の命令カタログ
  (A〜F群)は全命令実装済みになった。設計判断(`keys.column`/`column` の
  型、`filterTable.criteria` の独自演算子語彙、`addChart.chartType` の対応
  表など)は `tasks/T006-analyze-ops/report.md` 参照

### E群(集計・応用系)モックの実装範囲とトレードオフ(T006)

- **sortRange/sortTable のソート**: `MockWorksheet._sortRows()` が実際に
  行を並べ替える(フェイクではない)。**値と数式は行単位で一緒に移動する**
  が、**セル書式(フォント色・塗り・罫線・数値書式・配置・折り返し・
  テキスト方向)は移動しない**、という割り切りを実装した(brief.md で許容
  されているトレードオフ)。理由: 書式はセルアドレスをキーにした Map で
  保持されており、行の並べ替えに追従させるには結合セル領域のシフトと同様
  の「行単位で全書式 Map を一括シフトする」処理が必要になり、実装コストが
  大きい割に、AI が観察する主対象(`readRange` の values/formulas)には
  影響しないため優先度を下げた
  - 比較ロジックは簡易実装: 数値は数値比較、それ以外は文字列比較(真偽値
    は "TRUE"/"FALSE" として比較)。空文字列("" = ブランク)は昇順・降順を
    問わず常に末尾(実際の Excel の挙動を再現)。ロケール依存の照合順序や
    フリガナ・アイコン・色によるソートは非対応
  - `sortTable` はテーブルのデータ本体範囲のみを並べ替える(ヘッダ行・
    集計行は対象外)。ソート後、対象テーブルに有効な列フィルタがあれば
    `_recomputeFilterVisibility()` で可視状態を再計算する(行の物理的な
    並べ替えに追従して非表示状態が破綻しないようにするため)
- **filterTable/clearFilters のフィルタ**: `MockFilter`/`MockTable` が
  実際にテーブルのデータ行を評価し、条件を満たさない行を
  `Range.getRowHidden()`/`setRowHidden()` と同じ非表示状態(行単位)に
  する(「フィルタをかけた」という状態を記録するだけの実装ではない)。
  複数列にフィルタがある場合は全条件の AND(実際の AutoFilter と同様)
  - `values` フィルタ(`applyValuesFilter`)は文字列の完全一致
  - `custom` フィルタ(`applyCustomFilter`)の criterion 文字列
    (`">50"`、`"*text*"` 等)は `matchesCriterion()`(tests/mock/excel-mock.ts)
    が解釈する簡易パーサ。先頭の比較演算子(`>=`/`<=`/`<>`/`>`/`<`/`=`、
    省略時は `=`)を取り除いた残りをワイルドカード(`*`/`?`)付き文字列と
    数値のどちらとして扱うか自動判定する。**実際の Excel の AutoFilter
    構文を完全に再現するものではなく**、`src/meta-ops.ts` の
    `buildCustomFilterCriterion()` が生成する形式(独自の比較演算子語彙
    `FILTER_OPERATORS` から変換される文字列)を正しく解釈できれば十分、
    という割り切り
  - **チルダエスケープ(T006 Round 1 [must] 対応)**: `equals`/`notEquals`/
    `contains`/`beginsWith`/`endsWith` の5演算子は、`value` に含まれる
    `~`/`*`/`?` を `escapeFilterCriterionValue()`(`src/meta-ops.ts`)が
    `~`→`~~`、`*`→`~*`、`?`→`~?` の順でエスケープしてから criterion に
    埋め込む(埋め込み順を誤ると自分が挿入したエスケープ用 `~` を再エス
    ケープしてしまうため、`~` を最初に処理する必要がある)。これにより
    `value` 自体に `*`/`?` を含む文字列(型番・注記等)でもリテラル一致に
    なる。`greaterThan` 系の比較演算子はワイルドカード構文の文脈で使われ
    ないためエスケープ対象外。モック側も対称に `hasUnescapedWildcard()`/
    `unescapeFilterCriterionValue()`(`tests/mock/excel-mock.ts`)でこの
    エスケープ構文を解釈してから `wildcardToRegExp()` に渡すよう対応して
    いる(でなければ src 側のエスケープの効果をモック上で検証できない)
  - 行の非表示状態はシート単位で共有(`MockWorksheet.hiddenRows`)している
    ため、フィルタ適用前に別の理由(手動非表示など)で非表示になっていた
    行がある場合、フィルタの再計算(適用・解除どちらも)で意図せず表示
    状態が上書きされる可能性がある(テーブルのデータ行の範囲内に限られる
    ため実害は小さいと判断し、網羅的な対応はしていない)
- **addChart**: `MockChart` は実際の描画は行わず、種類・タイトル・位置・
  ソースレンジのアドレスを保持するだけの状態オブジェクト。グラフの見た目
  (系列の色・軸・凡例等)の検証はできない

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
