# Excel メタ命令セット 利用ガイド(AI エージェント向け)

このドキュメントは、Excel ブックを操作する AI エージェント(想定ホスト: **Microsoft Copilot
Studio** のエージェント)がツールとして呼び出す「Excel メタ命令セット」の使い方をまとめたもの
です。**このファイル単体を読めば、このリポジトリの他のファイルを見なくても命令セットを正しく
使えます。**op 名・パラメータ名は実装どおり英語表記、説明文は日本語です。

## 1. これは何か

これは Excel ブックを「観察」「操作」するための、AI 向けバッチ API です。

- **1 リクエスト = ops(命令)の配列**。1 回のツール呼び出しで複数の命令をまとめて送り、
  Office Scripts 側(SharePoint Online 上の `.osts`)が 1 回の実行でまとめて処理して結果を返す。
- 命令は大きく6グループ:
  - **A. 観察系(read)**: ブックの構造・内容を読む。書く前に必ず観察する。
  - **B. 書き込み系(write)**: セル・行・数式を書く。
  - **C. 構造系(structure)**: シート・テーブルの追加/削除/リネーム。
  - **D. 整形系(format)**: 書式・列幅・ウィンドウ枠の固定・条件付き書式。
  - **E. 集計・応用系(analyze)**: 並べ替え・フィルター・グラフ。
  - **F. メタ(meta)**: 前提条件の検証(`assert`)、注記(`comment`/`addCellComment`)。
- 各命令には呼び出し側が付けた `id` があり、レスポンスの各結果もその `id` で対応する
  (「どの命令が成功/失敗したか」を機械的に突き合わせられる)。
- **すべての命令が結果を返す**。読み取り系は取得したデータを、書き込み系は書いた範囲や
  計算後の値(エコーバック)を返すので、「実行できたか」だけでなく「意図通りだったか」を
  その場で確認できる。

## 2. ツールの呼び方

呼び出すツールは標準コネクタ **Excel Online (Business)** の「スクリプトの実行(ビジネス)」
(RunScriptProdV2)。このツールの入力パラメータのうち、**AI エージェントが実行時に埋めるのは
`file` と `payload`(ScriptParameters 側)の2つだけ**。それ以外(`scriptSource` /
`scriptDrive` / `scriptId`、および通常はブック側の `source` / `drive` も)はツール設定時に
作成者が固定値として設定済み(セットアップ節参照)。

- `file`: 操作対象の Excel ブックへの参照(呼び出し元の指示から解決する。対象ブックが1つに
  固定されている運用ならこれも作成者側で固定してよい)
- `ScriptParameters`: `{ "payload": "<エンベロープ JSON 文字列>" }`。**`payload` の値は
  JSON オブジェクトではなく、JSON を文字列化したものを渡す**(下記エンベロープをそのまま
  `JSON.stringify` した文字列)

> **未検証事項(重要)**: 上記の「Copilot Studio がコネクタを直接呼び出し、`payload` に
> JSON 文字列を渡せば `.osts` の `main(workbook, payload: string)` にそのまま届く」という
> 前提は、**Copilot Studio 側の環境で実機検証していない**(検証には Copilot Studio 環境の
> 構築が必要で、現状スコープ外)。実機確認済みなのは開発時の Power Automate フロー経由の
> 経路(フロー内で `parameterJson` を明示的に `json()` 変換する必要があった。
> `docs/M365-SETUP.md` 6節参照)のみ。Copilot Studio のツール定義は `.osts` の
> `parameterInfo`(`parameterSchema`)から `payload` を文字列型の入力として認識する想定
> だが、**実際にコネクタを直接呼び出す構成を初めて動かすときは、まず単純な命令
> (例: `getWorkbookInfo` 1件だけの ops)で試し、`payload` が `main` の中で期待通り
> JSON 文字列として受け取れているか(オブジェクトとして渡ってしまっていないか、
> `undefined` になっていないか)を最初に確認すること**。もし文字列として渡らない場合は、
> Copilot Studio 側のツール定義(パラメータの型指定・JSON への変換設定)を調整する必要が
> ある。詳細は `docs/M365-SETUP.md` 6節の対比表を参照。

### リクエスト封筒(payload の中身)

```json
{
  "version": "0.1",
  "options": {
    "stopOnError": true,
    "dryRun": false,
    "maxCellsPerRead": 5000
  },
  "ops": [
    { "id": "r1", "op": "getWorkbookInfo" },
    { "id": "w1", "op": "writeRange", "target": "Sheet1!A1", "values": [["名前", "点数"]] }
  ]
}
```

- `version`: 常に `"0.1"` を含める
- `options.stopOnError`(既定 `true`): `true` なら失敗した命令以降はスキップされ、結果に
  `{ "ok": false, "skipped": true }` として記録される。`false` にすると1命令の失敗が
  他命令の実行を止めない(バッチ内の各命令を独立に検証したい場合に使う)
- `options.dryRun`(既定 `false`): `true` なら書き込み系・構造系・整形系・集計系の命令は
  実際の変更を行わず、変更予定の内容(結果の形は本番実行と同じ)だけを返す
  (`data.dryRun: true` が付く)。パラメータ検証(シート存在確認・寸法チェック等)は
  dryRun でも通常どおり行われる。**破壊的操作(`delete*`)の `confirm: true` 要求は
  dryRun 中は免除される**(中身を安全に覗けるようにするため)
- `options.maxCellsPerRead`(既定 `5000`): `readRange` の `maxCells` パラメータが指定できる
  上限。これを超える `maxCells` を指定すると `LIMIT_EXCEEDED` になる
- `ops[].id`: 命令ごとに一意な文字列。結果との対応付けに使うので必ず付ける
- `ops[].target`: 多くの命令で使う位置指定。原則 `"シート名!A1形式"`。シート名を省略すると
  アクティブシートが対象になる。シート名に空白等が含まれる場合は `'シート名'!A1` のように
  単一引用符で囲む(インタプリタが数式内のシート名も自動でクオートするため、AI 側で
  数式のクオート処理を気にする必要はない)。テーブル操作は `table` パラメータでテーブル名を
  指定する(シート名不要)

### レスポンス封筒

```json
{
  "version": "0.1",
  "results": [
    { "id": "r1", "ok": true, "data": { "sheets": ["..."] } },
    { "id": "w1", "ok": false, "error": { "code": "SHEET_NOT_FOUND", "message": "Sheet1 が存在しません", "hint": "getWorkbookInfo でシート名を確認してください。" } }
  ],
  "summary": { "total": 2, "succeeded": 1, "failed": 1, "skipped": 0 }
}
```

- 各結果は `id` で元の命令に対応する。`ok: true` なら `data`、`ok: false` なら `error`
  (`code` / `message` / 復旧のための `hint`)を持つ。実行されなかった命令(`stopOnError`
  発動後)は `skipped: true` のみを持つ
- `error.hint` は復旧のためのヒント。これを読んで自己修復を試みる(4節参照)

## 3. 命令カタログ

以下は `src/meta-ops.ts` の実装(v0.1)に完全準拠したカタログ。各表の「既定」列が
無いパラメータは省略不可(必須)。

### A. 観察系(read)

| op | パラメータ | 既定 | 返却データの要点 |
|---|---|---|---|
| `getWorkbookInfo` | なし | - | `sheets`(名前・可視性・usedRange 寸法)、`tables`(名前・所属シート・範囲)、`definedNames`(名前・参照式) |
| `getSheetSchema` | `sheet`(必須)、`detectInputCells`?(bool) | `detectInputCells: false` | `hasData`、`headerRow`(1-based。ヘッダ無しなら `null`)、`rowCount`、`columns`(各列の `index`/`letter`/`header`/`type`: `number`\|`text`\|`date`\|`mixed`\|`empty`)、`emptyColumns`(列レター配列)。**`detectInputCells: true` のときのみ** `inputCells`(`candidates`: 青文字/黄色塗り等の書式から推定した入力候補セル+理由、`scannedCells`/`totalDataCells`/`truncated`)を追加で返す(既定 false では走査自体を行わずフィールドも省略される。走査は最大 300 セルで打ち切り) |
| `readRange` | `target`(必須)、`mode`?("values"\|"formulas"\|"both")、`maxCells`?(正の整数) | `mode: "both"`、`maxCells`: `options.maxCellsPerRead`(既定 5000) | `address`/`rowCount`/`columnCount`/`truncated`、`values`(mode が "formulas" 以外のとき)、`formulas`(mode が "values" 以外のとき)。上限超過時はエラーにならず先頭 N 行 + `truncated: true`。`maxCells` に `options.maxCellsPerRead` を超える値を指定すると `LIMIT_EXCEEDED` |
| `scanFormulaErrors` | `sheet`?(省略時は全シート) | 全シート走査 | `errors`(`sheet`/`address`/`errorType` の配列。`#NULL!` `#DIV/0!` `#VALUE!` `#REF!` `#NAME?` `#NUM!` `#N/A` `#SPILL!` `#CALC!` 等を検出)、`count`、`truncated`(上限100件)。**書き込みバッチの締めに必ず実行する** |
| `sampleRows` | `sheet` または `table`(どちらか一方必須)、`count`?(正の整数)、`position`?("head"\|"tail"\|"random") | `count: 5`、`position: "head"` | `source`、`header`、`headerRowNumber`(1-based)、`headerAssumed`(`sheet` 指定時は常に true。先頭行を機械的にヘッダとみなす簡易実装のため、ヘッダの無い生データシートでは1行目データが header に吸われる既知の制約がある。`table` 指定時は実際のテーブル設定を見るので常に false)、`rows`(`rowNumber`/`values`)、`count`、`returnedCount`、`position` |
| `findCells` | `sheet`(必須)、`query`(必須)、`matchCase`?(bool)、`entireCell`?(bool) | どちらも `false` | `hits`(`address`/`value`)、`count`、`truncated`(上限100件)。`entireCell: true` は完全一致、`false` は部分一致 |
| `getLayoutMap` | `sheet`(必須)、`range`?(省略時 usedRange) | - | 視覚構造の構造化表現: `mergedAreas`、`fillRegions`/`borderedRegions`(矩形にまとめた塗り/罫線領域)、`hiddenRows`/`hiddenColumns`(範囲圧縮済み)、`columnWidths`(`mode` と `extreme`(方眼紙検出用の極端な列幅))、`textOrientations`、`scannedRows`/`scannedColumns`/`scannedCells`/`truncated`。表形式シートには不要、結合セル・方眼紙・帳票の兆候があるときの第二観察手段 |
| `captureRangeImage` | `target`(必須)、`maxSize`?(正の数値) | `maxSize: null`(制限なし) | `address`、`image`(PNG の base64)、`maxSize`。マルチモーダル AI に直接「見せる」ための最終手段。ペイロードが大きいため**単独バッチ・範囲限定**で使う |

### B. 書き込み系(write)

| op | パラメータ | 既定 | 返却データの要点 |
|---|---|---|---|
| `writeRange` | `target`(必須)、`values`(必須、矩形の2次元配列) | - | `address`/`rowCount`/`columnCount`/`dryRun`。`target` がコロン無し(左上セル1つ)なら `values` の寸法から範囲を自動決定。コロン有り(明示範囲)なら寸法一致必須、不一致は `SIZE_MISMATCH`。結合セルの一部だけに書こうとすると `MERGED_CELL`(アンカーの hint 付き) |
| `setFormulas` | `target`(必須)、`formulas`(必須、矩形の2次元配列の文字列) | - | `address`/`rowCount`/`columnCount`/`dryRun`、**`preview`**(書き込み直後に読み戻した計算後の値。先頭最大5セル、`dryRun` 時は空配列)。R1C1 は使わず A1 形式に統一。数式内のシート名は自動でクオートされる。`writeRange` と同じ寸法規約・`MERGED_CELL` 検査あり |
| `fillFormulaColumn` | `sheet`(必須)、`headerName`(必須)、`formula`(必須、テンプレート)、`table`?(省略時は `sheet` の usedRange 先頭行をヘッダとみなす) | - | `sheet`/`headerName`/`column`(列レター)/`address`/`rowCount`/`dryRun`、**`preview`**(先頭最大3行の計算後の値)。`formula` は先頭データ行基準の1本のテンプレートを渡すと、行ごとに相対参照の行番号を自動シフトしながら列全体に展開する(`$` で絶対行指定した参照はシフトされない)。数式内のシート名は自動でクオート |
| `appendRows` | `values`(必須、矩形の2次元配列)、`table` または `sheet`(どちらか一方必須) | - | `table` 指定時は `target: {table}`、`addedRowCount`、`dryRun`(テーブル末尾に追加。`address` は返らない)。`sheet` 指定時は `target: {sheet}`、`address`、`addedRowCount`、`dryRun`(usedRange 直下に追加) |
| `clearRange` | `target`(必須)、`what`(必須、"contents"\|"formats"\|"all"。既定なし=省略不可) | - | `address`/`what`/`dryRun`。破壊的操作だが、この op 自体は API レベルで `confirm` を要求しない(`CONFIRM_REQUIRED` にはならない)。運用上は delete 系と同様に単独バッチ + `assert` + `confirm: true` を付ける慣習を推奨する(4節参照)。`dryRun` 時は対象範囲だけ返し実際には消さない |

### C. 構造系(structure)

| op | パラメータ | 既定 | 返却データの要点 |
|---|---|---|---|
| `addSheet` | `name`(必須)、`position`?(0-based非負整数) | - | `name`/`position`/`dryRun`。既存同名は `SHEET_EXISTS` |
| `renameSheet` | `sheet`(必須)、`newName`(必須) | - | `sheet`(旧名)/`newName`/`dryRun`。新名が既存シートと衝突すると `SHEET_EXISTS` |
| `deleteSheet` | `sheet`(必須)、`confirm: true`(**必須**。dryRun 中は不要) | - | `sheet`/`dryRun`。`confirm` 無し(かつ非 dryRun)は `CONFIRM_REQUIRED` |
| `createTable` | `target`(必須、ヘッダ含む範囲)、`name`?、`hasHeaders`?(bool) | `hasHeaders: true` | `target`(範囲アドレス)/`name`/`hasHeaders`/`dryRun`。`name` が既存テーブル名と衝突すると `INVALID_PARAMS` |
| `insertRows` | `sheet`(必須)、`at`(必須、1-based正整数)、`count`(必須、正整数) | - | `sheet`/`at`/`count`/`address`(dryRun 時は `null`)/`dryRun`。`at` 行の位置に `count` 行を挿入(既存行は下にシフト) |
| `insertColumns` | `sheet`(必須)、`at`(必須、1-based正整数)、`count`(必須、正整数) | - | `insertRows` と同じ構造(列を右にシフト) |
| `deleteRows` | `sheet`(必須)、`at`(必須)、`count`(必須)、`confirm: true`(**必須**。dryRun 中は不要) | - | `sheet`/`at`/`count`/`dryRun`(`address` は返らない)。`at` 行から `count` 行を削除(下の行が上にシフト) |
| `deleteColumns` | `sheet`(必須)、`at`(必須)、`count`(必須)、`confirm: true`(**必須**。dryRun 中は不要) | - | `deleteRows` と同じ構造(列を削除、右の列が左にシフト) |

### D. 整形系(format)

| op | パラメータ | 既定 | 返却データの要点 |
|---|---|---|---|
| `applyFormat` | `target`(必須)、`format`(必須オブジェクト。最低1フィールド必須) | - | `format` の各フィールドはすべて任意だが最低1つは指定する: `numberFormat`(文字列)、`bold`/`italic`(bool)、`fontSize`(正の数値)、`fontColor`(色コード文字列)、`fill`(色コード文字列、または塗り解除の `"none"`)、`hAlign`("general"\|"left"\|"center"\|"right"\|"fill"\|"justify"\|"centerAcrossSelection"\|"distributed")、`vAlign`("top"\|"center"\|"bottom"\|"justify"\|"distributed")、`wrap`(bool)、`borders`("all"\|"outline"\|"none"。"all" は内側の罫線も、"outline" は外周のみ)。返却は `address`/`applied`(実際に指定されたフィールド名の配列)/`dryRun` |
| `autofitColumns` | `sheet`(必須)、`columns`?("A" または "A:F" 形式) | 省略時 usedRange の列範囲 | `sheet`/`columns`(解決後の範囲。usedRange も `columns` 指定も無ければ何もせず `null`)/`dryRun` |
| `setColumnWidth` | `sheet`(必須)、`columns`(必須、"A"または"A:F")、`width`(必須、0以上の数値) | - | `sheet`/`columns`/`width`/`dryRun` |
| `freezePanes` | `sheet`(必須)、`rows`?(0以上の整数)、`columns`?(0以上の整数。少なくとも一方必須) | - | `sheet`/`rows`/`columns`/`dryRun`。両方指定時は「その行・列より上・左」を固定 |
| `conditionalFormat` | `target`(必須)、`preset`(必須、"colorScale"\|"dataBar"\|"cellValue")、`rule`?(preset が "cellValue" のときのみ必須) | - | `colorScale`/`dataBar` は Excel 既定のプリセットをそのまま適用(カスタマイズ不可)。`cellValue` は `rule: { operator: "between"\|"equalTo"\|"greaterThan"\|"greaterThanOrEqual"\|"lessThan"\|"lessThanOrEqual"\|"notBetween"\|"notEqualTo", formula1(必須), formula2(between/notBetween のみ必須), fill?(色コード) }` を指定。返却は `address`/`preset`/`dryRun` |

### E. 集計・応用系(analyze)

| op | パラメータ | 既定 | 返却データの要点 |
|---|---|---|---|
| `sortRange` | `target`(必須)、`keys`(必須、空でない配列。各要素 `{ column: 数値(1-based、target内の列位置), ascending: bool }`) | - | `address`/`keys`/`dryRun`。**`column` は数値**(範囲内の相対列位置) |
| `sortTable` | `table`(必須)、`keys`(必須、空でない配列。各要素 `{ column: 文字列(ヘッダ名), ascending: bool }`) | - | `table`/`keys`/`dryRun`。**`column` はヘッダ名の文字列**(テーブルは名前でアクセスするのが自然なため `sortRange` と規約が異なる)。テーブルにヘッダが無い、または `column` がヘッダに存在しないと `INVALID_PARAMS` |
| `filterTable` | `table`(必須)、`column`(必須、ヘッダ名の文字列)、`criteria`(必須。値配列 または `{operator, value}`) | - | `criteria` が配列(文字列/数値/真偽値の配列)なら値フィルター(`mode: "values"`)。オブジェクトなら `operator`("equals"\|"notEquals"\|"greaterThan"\|"greaterThanOrEqual"\|"lessThan"\|"lessThanOrEqual"\|"contains"\|"beginsWith"\|"endsWith") + `value` によるカスタムフィルター(`mode: "custom"`)。`contains`/`beginsWith`/`endsWith`/`equals`/`notEquals` の値中のワイルドカード文字(`~` `*` `?`)は自動エスケープされる。返却は `table`/`column`/`mode`/`criteria`/`dryRun` |
| `clearFilters` | `table`(必須) | - | `table`/`dryRun` |
| `addChart` | `sheet`(必須)、`sourceRange`(必須、`sheet` 内のローカルアドレス)、`chartType`(必須、"line"\|"bar"\|"pie"\|"scatter")、`title`?、`position`?(アンカーセルのローカルアドレス) | - | `chartType: "bar"` は縦棒グラフ(Excel の `columnClustered`)を意味する(横棒ではない。一般的な「棒グラフ」の語感に合わせた意図的なマッピング)。返却は `sheet`/`name`/`chartType`/`sourceRange`/`title`/`position`/`dryRun` |

### F. メタ(meta)

| op | パラメータ | 返却データの要点 |
|---|---|---|
| `assert` | `condition`(必須オブジェクト): `{type: "sheetExists", sheet}` \| `{type: "tableExists", table}` \| `{type: "rangeNotEmpty", target}` \| `{type: "headerEquals", target, headers}` | 条件を満たせば `{conditionType, passed: true, message}` を返す。**条件を満たさない場合は結果が `passed:false` になるのではなく `ASSERT_FAILED` エラーとしてスローされる**(既定の `stopOnError` の下では以降の命令がスキップされる)。破壊的操作の直前に前提を宣言する用途 |
| `comment` | `text`(必須) | `{text}` を返すだけの no-op。ブックには一切触れない。実行ログとして意図を残す用途 |
| `addCellComment` | `target`(必須、単一セルのみ。範囲を指定すると `INVALID_RANGE`)、`text`(必須) | `{address, text}`。セルコメントとして仮定・ハードコード値の出所を記録する用途。`dryRun` の概念が無く常に実行される |

### エラーコード一覧

| コード | いつ発生するか |
|---|---|
| `UNKNOWN_OP` | `op` に対応する命令が無い |
| `INVALID_PARAMS` | パラメータの欠落・型不一致・許可されない enum 値など(最も汎用的なコード。列挙値の範囲外、`format`/`condition` の必須フィールド欠落、`sheet`/`table` のどちらも未指定、ヘッダ名不一致 等もここに含まれる) |
| `INVALID_RANGE` | `target` の A1 形式が不正、`!` の後の範囲部分が空、範囲計算(自動拡張・追記・チャート範囲等)が失敗、`addCellComment` の対象が単一セルでない |
| `LIMIT_EXCEEDED` | `readRange` の `maxCells` が `options.maxCellsPerRead` の上限を超えている |
| `SHEET_NOT_FOUND` | 指定シートが存在しない(hint に実在するシート名一覧が付く) |
| `TABLE_NOT_FOUND` | 指定テーブルが存在しない |
| `SHEET_EXISTS` | `addSheet`/`renameSheet` で名前が既存シートと衝突 |
| `SIZE_MISMATCH` | `writeRange`/`setFormulas` で `values`/`formulas` の寸法と明示範囲(コロン有り target)の寸法が不一致 |
| `MERGED_CELL` | 結合セル領域の一部だけを含む範囲に書き込もうとした(hint にアンカーアドレスが付く) |
| `CONFIRM_REQUIRED` | `deleteSheet`/`deleteRows`/`deleteColumns` を `confirm: true` 無しで(かつ非 dryRun で)呼んだ |
| `ASSERT_FAILED` | `assert` の条件が満たされなかった |
| `INTERNAL_ERROR` | 上記以外の想定外エラー(Office Scripts API 自体の例外等)のフォールバック。`payload` 自体が JSON として壊れている場合も `id: "_parse"` の結果として `INVALID_PARAMS` で返る |

## 4. 運用プロトコル

1. **未知の構造のブックには、必ず `getWorkbookInfo` → `getSheetSchema` → `sampleRows` の順で
   観察してから書き込み命令を出す。** 座標(アドレス)を伴わない観察は編集の計画に使えないので、
   すべての観察系命令はアドレス付きで結果を返す設計になっている
2. **計算結果はハードコードせず数式で書く。** 合計や集計を AI 側で計算して `writeRange` するのは
   避け、`setFormulas`/`fillFormulaColumn` で数式として書く(入力が変わっても再計算される
   ブックだけが成果物として意味を持つ)
3. **`setFormulas`/`fillFormulaColumn` の `preview`(計算後の値のエコーバック)を必ず確認する。**
   「エラーが出なかった」ことと「意図した値になった」ことは別物(オフバイワン等の範囲ミスは
   静かに間違った結果を返す)。少数の数式を書いて `preview` で確認してから、必要なら範囲を
   広げるという二段構えを基本にする
4. **書き込みバッチの締めには必ず `scanFormulaErrors` を実行する。** 検証を自己判断に任せず、
   固定の運用手順にする
5. **破壊的操作(`deleteSheet`/`deleteRows`/`deleteColumns`/`clearRange`)は単独バッチにし、
   直前に `assert` を置く。** `delete*` 系は `confirm: true` が無いと API レベルで拒否される
   (`CONFIRM_REQUIRED`)。`clearRange` は API レベルでは `confirm` を要求しないが、同じ慣習を
   適用することを推奨する。事前に `options.dryRun: true` で対象範囲・件数をプレビューしてから
   本実行する運用を推奨する
6. **エラー発生時は `error.hint` を読んで自己修復を試みる(最大 3〜5 回程度を目安に、
   無限ループにはしない)。** 同じ命令を無条件でリトライするのではなく、`hint` が示す情報
   (実在するシート名、アンカーアドレス等)を使ってパラメータを修正してから再送する
7. **視覚把握は段階的にコストを払う。** ①`getSheetSchema`(きれいな表データはここで十分)
   → ②`getLayoutMap`(結合セル数が多い・列幅が極端・方眼紙状などの兆候があれば)
   → ③`captureRangeImage`(②の構造化表現でも把握しきれない不規則な帳票・申請書のみ)。
   きれいな表データにいきなり画像取得を使うのはトークンの浪費であり、逆に帳票にスキーマ
   命令だけで挑むのは事故のもと
8. **既存ブックの編集は、そのブックの慣習に従う。** `getSheetSchema` の `detectInputCells: true`
   で書式ベースの入力セル候補(青文字・黄色塗り等)を検出できる(既定はコスト削減のため
   オフなので、この情報が必要なときだけ明示的に指定する)
9. **AI が判断で入れた仮定・ハードコード値は `addCellComment` でセルに出所を記録する。**
   後から人間が監査できないブックは信頼されない

## 5. 制約・注意

- **`maxCellsPerRead` と `truncated`**: `readRange` は既定で最大 5000 セル(`options.maxCellsPerRead`
  で変更可)までしか一度に返さない。超過時はエラーにならず、先頭 N 行 + `truncated: true` を
  返す。`truncated: true` を見たら、範囲を分割する・`sampleRows`/`getSheetSchema` で先に
  概要をつかむ、といった対応を取る。`findCells`/`scanFormulaErrors` も同様に上限 100 件 +
  `truncated` を返す
- **レート制限**: Excel Online (Business) の「スクリプトの実行」は **10 秒に 3 回まで**、
  **1 日 1600 回まで**の制限がある。1 回のツール呼び出しに複数の `ops` をまとめてバッチ実行する
  ことが前提の設計になっているのはこのため。細かい命令を何十回もツール呼び出しに分けるのではなく、
  観察・書き込みをできるだけ1回のバッチにまとめる
- **ペイロード上限**: Power Automate / RunScriptProdV2 側の入出力サイズ上限・タイムアウトは
  本リポジトリ内で厳密な数値を実測していない。目安として、大きな `values`/`formulas` の書き込みや
  `captureRangeImage` の画像取得は単独バッチ・範囲限定で行い、1バッチに詰め込みすぎない
- **同一ブックへの並行書き込み禁止**: 複数のエージェント/セッションから同じブックへ同時に
  書き込むと、Excel Online 側のセッションロック(HTTP 423 等)や更新の競合が起きうる。
  1 つのブックに対しては直列に(前のバッチの完了を待ってから次を送る)操作する

## 6. セットアップ(作成者向け)

1. `tools\deploy-osts.ps1` を実行して `src/meta-ops.ts` を `.osts` にパッケージし、
   SPO の固定パス(既定 `office-script-kit/meta-ops.osts`)へ配置する。実行すると
   `scriptSource`(サイト URL)・`scriptDrive`(drive ID)・`scriptId`(drive item ID)が
   表示される
2. Copilot Studio のエージェントにツール(Excel Online (Business) の
   「スクリプトの実行(ビジネス)」)を追加し、手順1で表示された値を **固定値**として設定する
   (`Script Source` / `Script Drive` / `Script`)。対象ブックが同じサイト・ライブラリにあるなら
   ブック側の `Source`/`Drive` も同様に固定してよい。UI の細かい操作手順は Copilot Studio 側の
   変更が早いためここでは扱わない
3. **可変にするのは `File`(対象ブック)と `payload` の2つだけ。** エージェントの instructions
   にはこの SKILL.md の内容(または要約)をそのまま設定する。**この構成(コネクタ直接呼び出し
   での `payload` の渡り方)は実機未検証**(2節の注記を参照)。初回セットアップ時は、まず
   単純な命令(`getWorkbookInfo` 1件)で疎通を確認してから本運用に進むこと
4. 再デプロイ(`.osts` の更新)は同じコマンドを再実行するだけでよい。**同一パスへの上書き
   アップロードでは `scriptId`(drive item ID)は変わらない(実測確認済み)。** そのため
   Copilot Studio 側に一度 `scriptId` を固定値として設定すれば、`.osts` を更新するたびに
   設定を更新し直す必要はない。**ただし SPO 上のファイルを削除してから再作成した場合は
   新しい item ID が発行される**ので、`.osts` の再配置は必ず「上書き」(同じパス・同じ
   ファイル名への `tools\deploy-osts.ps1` の再実行)で行い、削除→再作成はしないこと
   (詳細と実測結果は `tasks/T009-skill-md/report.md` を参照)

---

参考: 命令セットの設計方針・原則の全文は `docs/SPEC.md`、M365 テナント側の構成手順
(開発時の Power Automate フロー経由 / 本番想定の Copilot Studio 直接呼び出しの対比を含む)は
`docs/M365-SETUP.md` を参照。
