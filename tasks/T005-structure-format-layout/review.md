# T005: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: NG

### 指摘(重要度順)

1. [must] `tests/mock/excel-mock.ts`: `insertRows`/`insertColumns`/`deleteRows`/`deleteColumns` で、`conditionalFormat` の領域(`MockWorksheet.conditionalFormats` の `area`)が一切シフトされない。`_insertRows`(1098-1126行)・`_insertColumns`(1129-1161行)・`_deleteRows`(1167-1202行)・`_deleteColumns`(1205-1248行)はいずれも `_cellKeyedMaps()`(1069-1085行、`values`/`formulas`/…/`comments` を含むが `conditionalFormats` を含まない)と `hiddenRows`/`hiddenColumns`/`columnWidths`/`mergedAreas` だけを更新しており、`conditionalFormats` 配列の `area` を更新するコードが存在しない。
   実際に動かして確認した(再現手順):
   ```js
   const wb = new MockWorkbook(["Sheet1"]);
   const sheet = wb.getWorksheet("Sheet1");
   sheet.getRange("A5:A10").setValues([[1],[2],[3],[4],[5],[6]]);
   // op: conditionalFormat, target: "Sheet1!A5:A10", preset: "colorScale" を実行
   // op: insertRows, sheet: "Sheet1", at: 1, count: 3 を実行
   sheet.getRange("A5:A10").getConditionalFormats().length // => 1 (シフトされていないので古い絶対行に取り残されたまま)
   sheet.getRange("A8:A13").getConditionalFormats().length // => 1 (だが実際にデータが移動した新位置とはたまたま重なっただけで、シフトロジックの結果ではない)
   ```
   `tasks/T005-structure-format-layout/report.md` 34行目は「行・列単位の内部状態(非表示・列幅・フリーズ・条件付き書式)を追加し、挿入/削除時に全内部ストレージを一括シフトする `shiftKeyedMap` を実装」と記載しているが、条件付き書式についてはこの記載と実装が一致していない。brief.md が明示的に確認対象として挙げている「行列挿入・削除時のモック内部状態シフト…の正しさ」に該当する不具合であり、このまま T006 以降で `getLayoutMap`/`conditionalFormat` を組み合わせたテストを書くと、シフトされていないことに気づかず誤ったテストが「たまたま」パスしてしまう危険がある。

2. [must] `tests/mock/excel-mock.ts` `_deleteRows`(1192-1201行)/`_deleteColumns`(1238-1247行): 削除範囲が結合セル領域(`mergedAreas`)の**内部**だけを削る部分オーバーラップのケースが未対応。現在のロジックは「削除範囲に完全に含まれる結合領域は削除」「削除範囲より完全に後ろにある結合領域はシフト」の2ケースのみで、「結合領域の一部だけが削除範囲に含まれる」ケースは何も変更されず、削除前の寸法のまま古い(過大な)結合領域として残ってしまう。
   実際に動かして確認した(再現手順):
   ```js
   const wb = new MockWorkbook(["Sheet1"]);
   const sheet = wb.getWorksheet("Sheet1");
   sheet.getRange("A1:A3").setValues([["a"],["b"],["c"]]);
   sheet.getRange("A3:A7").merge(); // 5行分(行3〜7)を結合
   // op: deleteRows, sheet: "Sheet1", at: 4, count: 2, confirm: true (結合領域内部の行4-5だけを削除)
   sheet.getRange("A1:A10").getMergedAreas().getAddress()
   // => "Sheet1!A3:A7" (2行削除したのに寸法が変わらず、実際には3行しか残っていない範囲を5行分と偽って報告する)
   // 期待値: "Sheet1!A3:A5"
   ```
   `insert` 側には同種の簡略化について明示的なコメント(1120-1122行「挿入位置が結合領域の途中に来るケース(挿入位置より下側だけ延びる、簡易な扱い)」)があるが、`delete` 側には対応するコメントもテストも無く、report.md の「未解決・申し送り」にも記載が無い。少なくとも insert 側と同様にコメントで簡略化を明示し、可能なら縮小処理を実装してほしい。

### 確認したこと

- `npm test`: 232 件全て `ok`(既存 137 + 新規 95)、`# fail 0`、終了コード 0(report.md の記載と一致)
- `OfficeDev/office-scripts-docs-reference` の YAML を `curl` で直接取得し、`types/excelscript.d.ts` に追加された全メンバ(`Worksheet.delete/getPosition/setPosition/getFreezePanes`、`Range.insert/delete/getRowHidden/getColumnHidden/getRow/getEntireRow/getEntireColumn/getImage/addConditionalFormat/getConditionalFormats/getMergedAreas`、`InsertShiftDirection`/`DeleteShiftDirection`、`RangeFormat.getColumnWidth/setColumnWidth/autofitColumns/getRangeBorder/getTextOrientation`、`WorksheetFreezePanes` 全メンバ、`BorderIndex`/`BorderLineStyle`/`RangeBorder`、`ConditionalFormatType`/`ConditionalFormat`/`CellValueConditionalFormat`/`ColorScaleConditionalFormat`/`DataBarConditionalFormat`/`ConditionalRangeFormat`/`ConditionalRangeFill`/`ConditionalCellValueRule`/`ConditionalCellValueOperator`、`RangeAreas`)を1つずつ突き合わせ、架空 API は見つからなかった(T003/T004 の教訓は踏襲できている)。`getRowHidden`/`getColumnHidden`/`getColumnWidth`/`getTextOrientation` を `boolean`/`number` に簡略化している点(実際は混在時に `null` を返す)も公式ドキュメントの記述と一致しており、コメントも正確
- 例外として `Range.getMergedAreas()` の公式ドキュメントには「結合領域が512を超えるとこのメソッドは結果の取得に失敗する」という上限の記載があるが、`src/meta-ops.ts:2381` のコメントは「上限なし」と書いており正確ではない(実運用でシートの結合セルが512個を超えることは考えにくく、`INTERNAL_ERROR` へのフォールバックも一応存在するため深刻度は低いが、コメントの訂正を推奨)
- `deleteSheet`/`deleteRows`/`deleteColumns` の `confirm`/`dryRun` の実行順序を実際に動かして確認: `requireConfirm(op)` が `isDryRun` の判定より先に呼ばれるため、`dryRun: true` を指定しても `confirm: true` が無いと `CONFIRM_REQUIRED` になり、確定前の安全なプレビューができない(`deleteSheet` で実測: `{ op: "deleteSheet", sheet: "Sheet2" }` に `dryRun: true` を付けても `CONFIRM_REQUIRED`)。docs/SPEC.md 設計方針5「安全弁: dryRun…破壊的操作の明示フラグ」の観点では、dryRun 本来の「確定前に安全に中身を覗く」という役割を破壊的操作についてだけ実質的に無効化する組み合わせであり、意図的な設計判断であれば report.md に理由を記録してほしい(brief.md の「dryRun 対応 + confirm 必須」という書き方はこの2つを独立とも AND とも読めるため、要判断)
- `applyFormat`/`autofitColumns`/`setColumnWidth`/`freezePanes`/`conditionalFormat`/`addSheet`/`renameSheet`/`createTable`/`insertRows`/`insertColumns`/`deleteRows`/`deleteColumns`/`getLayoutMap` の各テストファイルを読み、正常系・異常系(SHEET_NOT_FOUND/SHEET_EXISTS/CONFIRM_REQUIRED/INVALID_PARAMS/INVALID_RANGE/dryRun)が一通り揃っていることを確認。`mergeRegions`(領域単位の矩形連結成分検出)のロジックをコードレビューし、`getLayoutMap` の結合/塗り/罫線/非表示行列/列幅/テキスト方向のテスト(横方向ラン→縦方向連結の要約、`truncated` の境界)が仕様どおり動くことをテストコードとその期待値から確認
- `parseColumnsSpec` は正規表現 `^([A-Za-z]+)(?::([A-Za-z]+))?$` + `trim()` + `toUpperCase()` + `Math.min/max` で、逆順指定("F:A")・小文字・空白混在に対しても正しく解決できることをコードレビューで確認(ただしテストには逆順・小文字のケースが無く、should ではなく nit として言及するに留める)

### 再レビュー時の観点

- [must] 1: `conditionalFormats` の `area` が insert/delete で正しくシフトされること(または、シフトしない既知の制約として report.md・テストに明示されていること)
- [must] 2: `deleteRows`/`deleteColumns` が結合領域の内部だけを削除するケースで、結合領域の寸法が正しく縮む(または、insert 側と同様に簡略化としてコメント・report.md に明記され、その挙動を固定するテストがあること)
- confirm と dryRun の実行順序について、意図的な設計であればその理由を report.md に一言残す(必須ではないが、修正しない場合は記録を推奨)
- 上記2件の修正に伴うテスト追加漏れがないか(挿入/削除 × 結合/条件付き書式の組み合わせテスト)

## Round 2 (2026-08-10)

- 判定: OK

### Round 1 指摘への対応確認

1. [must 1] 解消。`tests/mock/excel-mock.ts` に `shiftAreaForInsertRows`/`shiftAreaForInsertColumns`/`shiftAreaForDeleteRows`/`shiftAreaForDeleteColumns`(101-193行)を新設し、`mergedAreas` と `conditionalFormats[].area` の両方に適用するよう修正されていた(1214-1219行・1245-1248行・1287行・1295行・1339行・1346行)。Round 1 の再現手順を今回のコードに対して再実行し、シフトが正しく行われることを確認した:
   ```
   onlyOld (A5:A6, 旧位置のみと重なる範囲, shift済みなら0): 0
   onlyNew (A11:A13, 新位置のみと重なる範囲, shift済みなら1): 1
   ```
   (初回の自分の再現手順は A5:A10/A8:A13 のように新旧領域が一部重なるクエリだったため、シフトされていなくても偶然ヒットしてしまい判定に使えなかった。今回は重ならない範囲で厳密に検証した。実装側が追加したテスト `tests/meta-ops.insert-rows.test.ts` 59-73行・`insert-columns.test.ts` 83-84行・`delete-rows.test.ts` 103-114行・`delete-columns.test.ts` 88-100行も同様に新旧領域が重ならないクエリで検証しており、確認手法として適切)
2. [must 2] 解消。`shiftAreaForDeleteRows`/`shiftAreaForDeleteColumns`(143-193行)に部分オーバーラップの縮小式が実装され、insert 側と対になるコメント(129-141行)も追加されていた。Round 1 の再現手順(結合 A3:A7 の内部行4-5を削除)を再実行し、`Sheet1!A3:A5` に正しく縮むことを確認した。`tests/meta-ops.delete-rows.test.ts` 90-101行・`delete-columns.test.ts` 75-86行に同じケースが固定テストとして追加されている
3. [should] 採用。`deleteSheet`(1646-1656行)/`deleteRows`(1779-1786行)/`deleteColumns`(1796-1809行)とも `requireConfirm` の呼び出しが `!dryRun` 分岐の内側に移動され、`dryRun: true` なら `confirm` 省略でもプレビューできるようになった。採否の理由が report.md 60-63行に明記されている(dryRun と confirm を独立した安全弁として扱う、という判断は docs/SPEC.md 設計方針5の記述と矛盾しない妥当な解釈)。「confirm 未指定・false は CONFIRM_REQUIRED」(実行時)と「dryRun:true では confirm 不要」の両方がテストで固定されており(3命令それぞれ)、後退がないことを確認した
4. [nit] 対応済み。`src/meta-ops.ts:2390-2396` のコメントが「上限なし」から、公式ドキュメントの 512 件上限と `INTERNAL_ERROR` へのフォールバックを明記する記述に修正されていた

### 確認したこと

- `npm test`: 242 件全て `ok`(既存 137 + 新規 105)、`# fail 0`、終了コード 0(report.md の記載と一致)
- Round 1 の2つの再現手順([must 1] conditionalFormat シフト、[must 2] 結合領域の部分削除縮小)を、更新後の `dist/` に対して直接 `node` で実行し、いずれも修正されていることを実測で確認した(上記「Round 1 指摘への対応確認」参照)
- `deleteSheet`/`deleteRows`/`deleteColumns` について `dryRun: true` かつ `confirm` 省略で `ok: true, dryRun: true` を返す(ブックは変更されない)ことと、`dryRun` 無しでは引き続き `confirm` が無いと `CONFIRM_REQUIRED` になることを実測で確認した
- 新規追加テスト(`insert-rows`/`insert-columns`/`delete-rows`/`delete-columns` の conditionalFormat・merge 再現ケース、`delete-sheet`/`delete-rows`/`delete-columns` の dryRun+confirm 省略ケース)を読み、新旧領域が重ならないクエリで検証するなど、検証方法として妥当であることを確認した
- `src/meta-ops.ts`・`tests/mock/excel-mock.ts` の差分を通読し、Round 1 の指摘 4 件以外に新規のリグレッションが無いことを確認(`shiftAreaFor*` はいずれも既存の `mergedAreas` 用ロジックを一般化したものであり、他の呼び出し箇所を壊していない)

### 残っている所見(ブロッキングではない)

- report.md 84行目に「`shiftAreaForDelete*` の縮小ロジックが3つ以上の領域が複雑に重なる稀なケースまで正しく扱えるかは…網羅的な境界値テストはしていない」と自己申告されており、妥当な範囲の限定。追加対応は不要と判断
- Round 1 で触れた `freezePanesState` が insert/delete 時にシフトされない点は、report.md 79行目で「モックの割り切り。T006で実機確認」と既知の制約として記録済みであり、本ラウンドでは指摘を見送る(must/should 化しない)

### 再レビュー時の観点

なし(OK でクローズ)
