# T005: 実装報告

- 結果: 完了(Round 2)
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

docs/SPEC.md の C 群(構造系)7 命令(`addSheet` / `renameSheet` / `deleteSheet` / `createTable` / `insertRows` / `insertColumns` / `deleteRows` / `deleteColumns`)、D 群(整形系)5 命令(`applyFormat` / `autofitColumns` / `setColumnWidth` / `freezePanes` / `conditionalFormat`)、A 群の残り 2 命令(`getLayoutMap` / `captureRangeImage`)を `src/meta-ops.ts` に実装した。これで v0.1 の命令カタログは E 群(集計・応用)を残すのみになった。

追加する全メンバは、実装前に公式リファレンス(`OfficeDev/office-scripts-docs-reference` の YAML を `curl` で直接取得)で実在シグネチャを確認してから `types/excelscript.d.ts` に追加し、`tests/mock/excel-mock.ts` にも対応する実装を追加した(T003/T004 の教訓を踏襲)。横断原則(破壊的操作の confirm 必須 + 全 C/D 群書き込みの dryRun 対応)も一貫して実装した。

**Round 1 レビュー(NG)で以下を修正した:**

- **[must 1]** `tests/mock/excel-mock.ts` の `_insertRows`/`_insertColumns`/`_deleteRows`/`_deleteColumns` で、`conditionalFormat` の対象領域(`MockWorksheet.conditionalFormats[].area`)が一切シフトされていなかった。結合セル領域(`mergedAreas`)のシフトロジックと共通化した `shiftAreaForInsertRows`/`shiftAreaForInsertColumns`/`shiftAreaForDeleteRows`/`shiftAreaForDeleteColumns` を新設し、`mergedAreas` と `conditionalFormats[].area` の両方に適用するよう修正した
- **[must 2]** `_deleteRows`/`_deleteColumns` で、削除範囲が結合セル領域の内部だけを削る部分オーバーラップのケースに対応していなかった(寸法が縮まらず古い範囲のまま残る不具合)。上記の共通ヘルパーに「削除範囲との重なり分だけ寸法を縮める」計算式(`newStart = start < deleteIndex ? start : deleteIndex` / `newEnd = end <= deleteEnd ? deleteIndex - 1 : end - count`)を実装し、insert 側にあった簡略化コメントと対になる形で明記した
- **[should]** `deleteSheet`/`deleteRows`/`deleteColumns` で `confirm` チェックを dryRun より先に行っていたため、`dryRun: true` を指定しても `confirm: true` が無いと `CONFIRM_REQUIRED` になり、確定前の安全なプレビューができない問題があった。レビュー提案どおり「dryRun はブックを変更しないため confirm 不要、実実行時のみ confirm 必須」という方針を**採用**し、3命令とも `confirm` チェックを `!dryRun` の分岐内に移動した(採用理由は本ドキュメント末尾に記録)
- **[nit]** `src/meta-ops.ts` の `getMergedAreas()` 呼び出し箇所のコメント「上限なし」が不正確(公式には結合領域 512 超で失敗すると明記)だったため、実際の上限と失敗時の扱い(`INTERNAL_ERROR` へのフォールバック)を明記するよう修正した

修正に伴い、`conditionalFormat` のシフトを固定するテスト 3 件(insertRows/insertColumns/deleteColumns)、結合セル領域の部分削除による縮小を固定するテスト 2 件(deleteRows/deleteColumns の再現ケース)、dryRun 時に confirm が不要であることを固定するテスト 3 件(deleteSheet/deleteRows/deleteColumns)を追加した。テストは新規 105 件、既存 137 件と合わせて `npm test` は **242 件**全て成功する。

## 実在 API 確認の結果

- `excelscript.worksheet.yml`: `delete()` / `getPosition()` / `setPosition(position)` / `getFreezePanes()` / `getRangeByIndexes(...)` 実在
- `excelscript.range.yml`: `insert(shift)`(挿入後の新レンジを返す)/ `delete(shift)` / `getRowHidden`/`setRowHidden` / `getColumnHidden`/`setColumnHidden` / `getRow(row)` / `getEntireRow()`/`getEntireColumn()` / `getImage(): string`(Base64 PNG)/ `addConditionalFormat(type)`/`getConditionalFormats()` 実在
- `excelscript.insertshiftdirection.yml` / `deleteshiftdirection.yml`: `down`/`right`、`left`/`up`
- `excelscript.rangeformat.yml`: `getColumnWidth`/`setColumnWidth`(列幅は列単位のプロパティと公式サンプルで確認)/ `autofitColumns()` / 配置・折り返し・`getRangeBorder(index)`・テキスト方向系 実在
- `excelscript.worksheetfreezepanes.yml`: `freezeRows(count?)` / `freezeColumns(count?)` / `freezeAt(frozenRange)` / `getLocation()` / `unfreeze()` 実在
- `excelscript.conditionalformattype.yml`: `cellValue`/`colorScale`/`dataBar` がプリセット名とそのまま一致(変換テーブル不要)
- 条件付き書式系(`getCellValue()`/`setRule({formula1, formula2?, operator})`/`getFormat().getFill().setColor()` チェーン)を公式サンプルで確認
- `RangeBorder.getStyle`/`setStyle`/`getColor`/`setColor`、`RangeFont.getItalic`/`setItalic`/`getSize`/`setSize`、`RangeFill.clear()` 実在

## 変更・成果物

- `types/excelscript.d.ts`: 上記の全メンバを追加
- `tests/mock/excel-mock.ts`:
  - `MockWorkbook` のアクティブシート管理をオブジェクト参照に変更(`setPosition`/`delete` に安全に追従)
  - 行・列単位の内部状態(非表示・列幅・フリーズ・条件付き書式)を追加し、挿入/削除時に全内部ストレージを一括シフトする `shiftKeyedMap` を実装
  - `insert`/`delete`/`getEntireRow`/`getEntireColumn` は実 Excel の上限値(1048576/16384)をセンチネルに、セルは疎 Map のまま
  - `autofitColumns()` は文字列長からの簡易シミュレーション
  - **(Round 2)** `shiftAreaForInsertRows`/`shiftAreaForInsertColumns`/`shiftAreaForDeleteRows`/`shiftAreaForDeleteColumns` を新設し、`mergedAreas` と `conditionalFormats[].area` の両方のシフト・部分削除時の縮小に共用
- `src/meta-ops.ts`: C/D 群 + A 群残り 2 命令のハンドラと共通ヘルパー(`requireConfirm`/`parseColumnsSpec`/`applyBordersPreset`/`mergeRegions`/`summarizeColumnWidths` 他)。**(Round 2)** `deleteSheet`/`deleteRows`/`deleteColumns` の `requireConfirm` 呼び出し位置を dryRun 分岐の内側に移動
- `tests/`: 新規 14 ファイル・105 件(add-sheet 5 / rename-sheet 6 / delete-sheet 7 / create-table 7 / insert-rows 6 / insert-columns 7 / delete-rows 9 / delete-columns 7 / apply-format 10 / autofit-columns 6 / set-column-width 6 / freeze-panes 8 / conditional-format 10 / capture-range-image 5 / get-layout-map 6)
- `tests/README.md`: 実装状況を更新

## 主要な設計判断(仕様との意図的な差異・解釈)

- **insertColumns/deleteColumns の `at`**: 行系と型を揃え、1-based の列番号(整数)とした(列文字ではない)
- **行列挿入の実装方式**: `count` 行/列分の部分レンジ → `getEntireRow()`/`getEntireColumn()` で拡張 → 1 回の `insert()`/`delete()`(公式サンプルのパターン)
- **applyFormat の borders**: `outline` = 外枠 4 辺のみ、`all` = 外枠 + 内側、`none` = 対角線含む全 6 種を none。太さは既定のまま(SPEC に指定項目なし)
- **freezePanes**: 片方指定は `freezeRows`/`freezeColumns`、両方指定は `freezeAt`。モックは「自分の次元だけ更新」の割り切り
- **conditionalFormat**: SPEC どおり最小実装。`colorScale`/`dataBar` は Excel 既定のまま、`cellValue` のみ `rule: {operator, formula1, formula2?, fill?}` を受ける
- **getLayoutMap**:
  - 結合セル: `getMergedAreas()` の 1 回 bulk 呼び出し
  - 非表示行・列・列幅: 行/列単位走査を上限 `MAX_LAYOUT_SCAN_LINES = 200` まで、連続番号は `{from, to}` に要約
  - 塗り・罫線・テキスト方向: `getCell()` 走査を上限 `MAX_LAYOUT_SCAN_CELLS = 400` まで(getSheetSchema と同じ「上限 + truncated」パターン)。罫線は `edgeTop`/`edgeLeft` の 2 辺のみの簡易判定
  - 領域要約: 同一値セルの矩形連結成分を `mergeRegions` で検出(L 字型は複数矩形に分割)
  - 極端な列幅: 列幅の最頻値の 2 倍超/半分未満を報告
- **createTable の名前重複**: 専用コードが SPEC に無いため `INVALID_PARAMS`
- **(Round 2)confirm と dryRun の実行順序**: `deleteSheet`/`deleteRows`/`deleteColumns` において、`confirm: true` のチェックは **dryRun のときは行わない**(実行時、つまり `!dryRun` のときのみ必須)という方針を採用した。
  - 採否: レビュー提案を**採用**した
  - 理由: docs/SPEC.md の設計方針5「安全弁: dryRun、maxCells上限、破壊的操作の明示フラグ」は、dryRun と confirm を並列に並べた別々の安全弁として説明しており、両者を AND 条件にして dryRun の効力を破壊的操作についてだけ実質無効化する記述にはなっていない。dryRun はブックを一切変更しないため、AI が「何が起きるか」を安全に確認してから確定させる、という段階的な自己修復ループ(SPEC「AIにとって使いやすいブック操作の原則」)にとって、破壊的操作こそ dryRun での事前確認が最も有用な場面である。confirm はあくまで「実際にブックを変更する瞬間」の暴発防止であるべきで、プレビューの段階まで confirm を要求するのは安全弁の二重取りであり、むしろ「まず dryRun で確認する」という推奨フローを阻害すると判断した
  - 他のパラメータ検証(`sheet` の存在確認、`at`/`count` の型・範囲など)は引き続き dryRun でも必ず実行する。confirm だけを「実行の確定操作に紐づく確認」として特別扱いする、という整理にした

## 検証

- `npm test` 全 **242 件**(既存137 + 新規105)`ok`、`# fail 0`、終了コード 0
- `npm run build`(`tsc -p tsconfig.json`)が型エラー無しで成功
- `tsc` 型チェック成功、import/export/Node/DOM API 不使用を grep 確認
- セル単位アクセスは既存 2 箇所 + `getLayoutMap` の上限付きスキャンの計 3 箇所のみであることを grep 確認
- 追加型宣言の全メンバを公式リファレンス YAML と突き合わせ済み
- **(Round 2)** レビューの再現手順([must 1] の `conditionalFormat` シフト漏れ、[must 2] の結合領域部分削除)を実際に動かして不具合を確認したうえで修正し、修正後は同じ手順をテスト化して `npm test` がパスすることを確認した(`tests/meta-ops.insert-rows.test.ts` / `insert-columns.test.ts` / `delete-rows.test.ts` / `delete-columns.test.ts` に追加)
- **(Round 2)** [should] の修正について、`dryRun: true` + `confirm` 未指定で `deleteSheet`/`deleteRows`/`deleteColumns` が `CONFIRM_REQUIRED` にならずプレビューできること、`dryRun` 無し(実行時)は引き続き `confirm` が必須であることの両方をテストで固定した

## 未解決・申し送り

- `getLayoutMap` の罫線検出は 2 辺のみの近似(右端・下端のみの罫線は検出不可。必要なら 4 辺に拡張、コスト 2 倍)
- 領域マージは矩形分割の単純化(L 字型は複数矩形)
- `freezePanes` の合成規則はモックの割り切り。T006 で実機確認
- `deleteSheet` で最後の 1 枚を消すとモックは汎用 Error → `INTERNAL_ERROR`(専用コードなし)
- `captureRangeImage` はローカルでは固定文字列。実機検証(PNG・maxSize)は T006
- `autofitColumns` の幅計算はモック内の近似
- E 群(sortRange / sortTable / filterTable / clearFilters / addChart)は次タスク
- `mergeRegions`(塗り・罫線の領域要約)や `shiftAreaForDelete*` の縮小ロジックが3つ以上の領域が複雑に重なる稀なケースまで正しく扱えるかは、今回のテストで代表的なケース(単純な部分オーバーラップ・完全包含・完全に前後)のみを固定しており、網羅的な境界値テストはしていない
