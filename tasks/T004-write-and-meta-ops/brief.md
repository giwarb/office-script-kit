# T004: 書き込み系 + メタ命令の TDD 実装

- 関連タスク: T003(観察系 6 命令 + 基盤。コミット済み)

## 目的

docs/SPEC.md の B 群(書き込み系)と F 群(メタ)を実装し、AI の「観察→操作→検証」ループの「操作」を可能にする。仕様の設計原則(数式エコーバック、MERGED_CELL の自己修復可能なエラー、シート名の自動クオート、dryRun)をここで実装する。

## やること

1. **書き込み系命令**(docs/SPEC.md「B. 書き込み系」の表に準拠)
   - `writeRange`: `target` + `values`(2 次元配列)。target が左上セルのみなら values 寸法から範囲決定。明示範囲と values の寸法不一致は `SIZE_MISMATCH`
   - `setFormulas`: `target` + `formulas`(2 次元配列)。A1 形式。**結果に計算後の値(先頭数セル分)をエコーバック**
   - `fillFormulaColumn`: `sheet` + `headerName` + `formula`(+ `table?`)。先頭データ行基準で行方向に自動展開。**結果に先頭 3 行の計算値をエコーバック**
   - `appendRows`: `table` or `sheet` + `values`。テーブルなら末尾追加、シートなら usedRange 直下
   - `clearRange`: `target` + `what`("contents"|"formats"|"all")。破壊的。dryRun 時は対象範囲だけ返す
2. **メタ命令**(docs/SPEC.md「F. メタ」)
   - `assert`: `condition` = {type: "sheetExists"|"tableExists"|"rangeNotEmpty"|"headerEquals", ...}。失敗は `ASSERT_FAILED`(stopOnError により後続 skip)
   - `comment`: no-op(実行ログ用)。`text` をそのまま結果に返す
   - `addCellComment`: `target` + `text`。セルコメントを追加
3. **横断的な設計原則の実装**(docs/SPEC.md「AIにとって使いやすいブック操作の原則」)
   - **dryRun**: `options.dryRun: true` のとき、書き込み系命令はブックを変更せず「何をするはずだったか」(対象範囲・寸法等)を返す。全書き込み命令で一貫させる
   - **MERGED_CELL**: 結合セルの非アンカーセルを含む範囲への書き込みは `MERGED_CELL` エラー + hint にアンカーアドレスを返す(原則 8)。※実在 API で結合セル情報が取得できるかを必ず公式リファレンスで確認し、取得手段が無い/高コストな場合は実装せず report に判断を記録する
   - **シート名の自動クオート**(原則 9): `setFormulas` / `fillFormulaColumn` の数式内に空白等を含むシート名へのクロスシート参照がある場合、インタプリタが自動でシングルクオートを付与する
   - **数式エコーバック**(原則 4): setFormulas / fillFormulaColumn は書き込み後に該当セルの values を読み戻して返す
4. **モック・型定義の拡張**: 必要な API 面(セルコメント、結合セル、テーブル行追加等)を追加する。**追加する全メンバについて、公式リファレンス(OfficeDev/office-scripts-docs-reference の docs/docs-ref-autogen/excelscript/*.yml を curl で直接取得)で実在シグネチャを確認してから宣言すること(T003 Round 1 の教訓。モックにだけ存在する API を作らない)**
5. **テスト**: 各命令の正常系 + 異常系(SIZE_MISMATCH、SHEET_NOT_FOUND、TABLE_NOT_FOUND、INVALID_RANGE、ASSERT_FAILED、dryRun、シート名自動クオート、エコーバック形状)。モックは数式を評価しないため、エコーバックのテストは「書き込んだ数式文字列が保持され、values の読み戻しが結果に含まれる」ことの検証でよい(この制約を tests/README.md に追記)

## 対象・入力

- 読む: CLAUDE.md、docs/SPEC.md(B 群・F 群・原則・エラーコード)、tests/README.md、tasks/T003-interpreter-observation/report.md(基盤の設計と申し送り)
- 書く: `src/meta-ops.ts`、`tests/`、`types/excelscript.d.ts`(実在確認の上で)

## 完了条件

- `npm test` が全件成功(既存 70 件 + 新規)
- B 群 5 命令 + F 群 3 命令が docs/SPEC.md の表どおりに動作し、dryRun・エコーバック・自動クオートが機能する
- Office Scripts 制約(単一ファイル・import/export なし・バルク API 厳守)を維持
- 仕様との意図的な差異・解釈と、実在 API 確認の結果(特に結合セル・セルコメント関連)を report.md に記録

## 制約・注意

- CLAUDE.md の制約に従う。外部ライブラリ追加禁止
- コミットはしない(メインセッションが行う)
- 書き込みはレンジ単位の一括 setValues/setFormulas で行う。セル単位ループでの書き込み禁止
- report.md の Write が拒否されたら報告全文をテキスト返却
