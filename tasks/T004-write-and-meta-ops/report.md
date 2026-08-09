# T004: 実装報告

- 結果: 完了(Round 2)
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

docs/SPEC.md の B 群(書き込み系)5 命令(`writeRange` / `setFormulas` / `fillFormulaColumn` / `appendRows` / `clearRange`)と F 群(メタ)3 命令(`assert` / `comment` / `addCellComment`)を `src/meta-ops.ts` に実装した。横断的な設計原則(dryRun・MERGED_CELL・シート名自動クオート・数式エコーバック)も同時に実装し、全書き込み系ハンドラで一貫させた。必要な API 面(結合セル・セルコメント・テーブル行追加等)は、実装前に必ず公式リファレンス(`OfficeDev/office-scripts-docs-reference` の `docs/docs-ref-autogen/excelscript/*.yml` を `curl` で直接取得)で実在シグネチャを確認してから `types/excelscript.d.ts` に追加し、`tests/mock/excel-mock.ts` にも対応する実装を追加した。

**Round 1 レビュー(NG)で以下を修正した:**

- **[must]** `autoQuoteSheetNames` のシート名候補「ラン」検出が `/[A-Za-z0-9_ ]/` という ASCII 限定の許可リスト方式だったため、空白を含む日本語シート名(例「売上 集計」)を自動クオートできていなかった。数式構文上の区切り文字の集合 `FORMULA_BOUNDARY_CHARS` を定義し、「その集合に**含まれない**文字は全てラン継続とみなす」除外方式に書き換えた。これにより日本語を含む任意の非 ASCII シート名が同じロジックで検出・クオートされる。半角スペース・全角スペース(U+3000)いずれも空白として検出できることをテストで確認した
- **[should]** `checkMergedCellWrite` が「結合領域のアンカーが書き込み範囲内にあるか」だけを見ており、結合領域の一部が書き込み範囲からはみ出すケースを検出できていなかった。判定条件を「結合領域**全体**が書き込み範囲に完全に含まれているか」に強化した(アンカーのみ判定の上位互換。既存ケースの検出結果は不変)
- **[nit]** `tests/README.md` の実装状況説明を T003/T004 の現状に更新した

修正に伴い、日本語シート名の自動クオートのテスト 3 件と結合領域はみ出しケースのテスト 1 件を追加。テストは新規 67 件、既存 70 件と合わせて `npm test` は **137 件**全て成功する。

## 実在 API 確認の結果

公式リファレンス YAML を `curl` で取得し、以下を確認した(メンバ名は原文どおり)。

- `excelscript.range.yml`: `clear(applyTo?: ClearApplyTo)`、`getMergedAreas(): RangeAreas`(結合なしなら undefined)、`merge(across?)`、`getColumn(column)`、`getWorksheet()` 実在
- `excelscript.clearapplyto.yml`: `all`/`contents`/`formats`/`hyperlinks`/`removeHyperlinks`/`resetContents`。SPEC の `what` と一致
- `excelscript.rangeareas.yml`: `getAreas()` / `getAreaCount()` / `getAddress()` 実在
- `excelscript.table.yml`: `addRow` / `addRows` / `getRowCount`(ヘッダ・集計行を含まないデータ行数)実在
- `excelscript.worksheet.yml`: `addComment(cellAddress, content, contentType?)` 実在。「単一セルでない場合は InvalidArgument」をバリデーションに反映
- `excelscript.comment.yml` / `excelscript.contenttype.yml`: `Comment.getContent()` 実在。`ContentType` は `plain`/`mention`
- `setFormulas` に自動フィルダウン調整の記載なし → `fillFormulaColumn` の行方向展開はインタプリタ自身が相対行参照をオフセットすると判断

## 変更・成果物

- `types/excelscript.d.ts`: `Range.clear`/`getMergedAreas`/`merge`/`getColumn`/`getWorksheet`、`RangeAreas`、`RangeClearApplyTo`/`CommentContentType`、`Worksheet.addComment`、`Comment`、`Table.addRow`/`addRows`/`getRowCount` を追加(すべて実在確認済み)
- `tests/mock/excel-mock.ts`: 上記のモック実装(結合領域の重なり判定、コメント、テーブル行追加)
- `src/meta-ops.ts`: B 群・F 群ハンドラと共通ヘルパー。Round 2 で `autoQuoteSheetNames` を除外方式(`FORMULA_BOUNDARY_CHARS`)に、`checkMergedCellWrite` を完全包含判定に修正
- `tests/`: 新規 8 ファイル(write-range 10 / set-formulas 14 / fill-formula-column 10 / append-rows 7 / clear-range 7 / assert 7 / comment 2 / add-cell-comment 4)+ excel-mock.test.ts に 6 件追加
- `tests/README.md`: エコーバックのテスト制約を追記、実装状況を T003/T004 に更新

## 主要な設計判断

### dryRun
B 群 5 命令すべてで実書き込みをスキップし `dryRun` フィールドを返す。バリデーションは dryRun でも実行。`addCellComment` は対象外。

### MERGED_CELL(Round 2 で強化)
`writeRange`/`setFormulas`/`fillFormulaColumn` に適用。書き込み対象と重なる結合領域について「結合領域全体が書き込み範囲に完全に含まれるか」を判定し、含まれなければ `MERGED_CELL` + アンカー・結合領域アドレスを hint で返す。`appendRows` と `clearRange` には適用しない(理由は本文)。

### シート名の自動クオート(Round 2 で Unicode 対応)
`"..."` リテラルと `'...'` 既クオート部を素通りしつつ、区切り文字集合に含まれない文字のラン + `!` を検出してクオート付与。日本語・全角スペース対応をテストで固定。

### fillFormulaColumn の行オフセット(`shiftFormulaRows`)
相対行参照をインタプリタがオフセット。絶対参照は不変。完全な数式パーサーではない(既知の制約)。

### clearRange の `what` は必須
SPEC 表記(`?` なし)と破壊的操作であることから必須とした。

### assert の condition スキーマ
`sheetExists`: `{type, sheet}` / `tableExists`: `{type, table}` / `rangeNotEmpty`: `{type, target}` / `headerEquals`: `{type, target, headers: string[]}`。失敗は `ASSERT_FAILED` + 復旧ヒント。

### エコーバック
setFormulas は先頭 5 セル、fillFormulaColumn は先頭 3 行を `preview: [{address, value}]` で返す。

## 検証

- `npm test` 全 **137 件** `ok`、`# fail 0`、終了コード 0
- import/export/require、Node/DOM API 不使用を grep 確認
- 書き込みはレンジ単位一括 API のみを目視確認
- 追加型宣言の全メンバを公式リファレンスと突き合わせ(Round 2 の修正は型定義変更なし)
- Round 1 の [must]/[should] 再現手順をテスト化し、修正後にパスすることを確認

## 未解決・申し送り

- `shiftFormulaRows` は完全な数式パーサーではない。名前付き範囲まわりで問題が出たら再検討
- エコーバックが「意図した計算値」かはローカルで検証不能(モック非評価)。T006 のクラウド統合テストで検証を
- 結合セルを含む範囲への実機の `setValues()` の挙動は未検証。本実装は安全側(事前ブロック)だが、T006 で実機確認し必要なら判定を見直す
- C〜E 群、`getLayoutMap`/`captureRangeImage` は T005 以降
- `ClearApplyTo` の hyperlinks 系は型定義のみ(`what` では未受理)
