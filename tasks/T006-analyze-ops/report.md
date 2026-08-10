# T006: 実装報告

- 結果: 完了(Round 2)
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

docs/SPEC.md の E群(集計・応用)5命令(`sortRange` / `sortTable` / `filterTable` / `clearFilters` / `addChart`)を `src/meta-ops.ts` に実装した。これで v0.1 の命令カタログ(A〜F群)は全命令実装済みになった。

追加する全メンバは、実装前に公式リファレンス(`OfficeDev/office-scripts-docs-reference` の YAML を `curl` で直接取得)で実在シグネチャを確認してから `types/excelscript.d.ts` に追加し、`tests/mock/excel-mock.ts` にも対応する実装を追加した(T003〜T005 の教訓を踏襲)。dryRun 対応も横断的に実装した。

**Round 1 レビュー(NG)で以下を修正した:**

- **[must]** `filterTable` の custom フィルタ(`{operator, value}`)で、`value` に `*`/`?` を含む場合に Excel のワイルドカードとして誤解釈され、`equals` 指定でも意図しない行がヒットする不具合を修正した。
  - **修正内容**: `escapeFilterCriterionValue()` を新設し、チルダエスケープ(`~`→`~~`、`*`→`~*`、`?`→`~?` の順で変換)を `value` に適用してから criterion を組み立てる。適用対象は `equals`/`notEquals`/`contains`/`beginsWith`/`endsWith` の 5 演算子。`greaterThan` 系比較演算子は Excel 仕様上ワイルドカードを解釈しないため対象外(コメントに明記)
  - **モック側の対称修正**: `hasUnescapedWildcard()`/`unescapeFilterCriterionValue()` を新設し、`matchesCriterion()`/`wildcardToRegExp()` をチルダエスケープ対応に書き換え
  - **修正中に発見した副次バグ**: `escapeRegExpChar()` の文字クラスに `*`/`?` が無く、エスケープ解除後のリテラル `*` が正規表現でワイルドカードとして機能していた。新テストの失敗(2/6)で発見し修正
  - **再現テストの固定**: レビューの再現手順(`equals` + `value: "A*B"` → `"A*B"` のみヒット)+ `notEquals`/`contains`/`beginsWith`/`endsWith`/チルダリテラル/`greaterThan` 無影響の計 6 件を追加

## 実在 API 確認の結果

(Round 1 と同じ。追加のみ)

- **(Round 2)** Excel カスタムオートフィルタのチルダエスケープ構文(`~*`/`~?`/`~~`)を採用(`applyCustomFilter` の criterion は「ユーザー設定オートフィルタ」ダイアログと同じ文字列構文という前提)

主な実在確認(Round 1): `RangeSort.apply` / `TableSort.apply` / `SortField{key: 0-based}` / `Filter.applyValuesFilter`/`applyCustomFilter`/`clear` / `FilterOperator`(`and`/`or` のみ)/ `Table.getSort`/`getColumn`/`clearFilters` / `TableColumn.getFilter` / `Worksheet.addChart`/`getCharts` / `ChartType` 全 68 メンバ / `Chart.getTitle`/`setPosition` / `ChartTitle.setText`/`setVisible`

## 主要な設計判断(仕様との意図的な差異・解釈)

1. **`keys.column` の非対称**: `sortRange` は範囲内 1-based 列番号(number)、`sortTable`/`filterTable` はヘッダ名(string)。生レンジと構造化テーブルの性質差を反映。`sortTable` はヘッダ無しテーブルを `INVALID_PARAMS`
2. **`filterTable.criteria` のマッピング**: 独自語彙 `FILTER_OPERATORS`(equals/notEquals/greaterThan/greaterThanOrEqual/lessThan/lessThanOrEqual/contains/beginsWith/endsWith)→ criterion 文字列変換。(Round 2)5 演算子でチルダエスケープによりリテラル一致を保証。`between` 系は非対応(`INVALID_PARAMS` + hint)。配列は `applyValuesFilter`
3. **`addChart.chartType` 対応表**: `line→line`、`pie→pie`、`scatter→xyscatter`、`bar→columnClustered`(一般用法優先)。`title` 指定時は `setText` + `setVisible(true)`
4. **モック実装範囲**: sort は実並べ替え(書式は移動しない割り切り)、filter は実評価・非表示化、`sortTable` 後のフィルタ可視状態再計算あり

## 変更・成果物

- `types/excelscript.d.ts`: `SortField`/`RangeSort`/`TableSort`/`TableColumn`/`Filter`/`FilterOperator`/`FilterDatetime(Specificity)`/`Chart`/`ChartTitle`/`ChartType`/`ChartSeriesBy` + `Range.getSort`、`Table.getSort`/`getColumn`/`clearFilters`、`Worksheet.addChart`/`getCharts`
- `src/meta-ops.ts`: E 群 5 命令ハンドラ + `escapeFilterCriterionValue`(Round 2)含む共通ヘルパー。全命令 dryRun 対応
- `tests/mock/excel-mock.ts`: ソート実並べ替え・フィルタ実評価・グラフ + チルダエスケープ対応(Round 2)
- `tests/`: 新規 5 ファイル・50 件(sort-range 13 / sort-table 7 / filter-table 16 / clear-filters 4 / add-chart 10)
- `tests/README.md`: E 群モックのトレードオフを記録

## 検証

- `npm test` 全 **292 件**(既存 242 + 新規 50)`ok`、`# fail 0`、終了コード 0
- `npm run build` 型エラーなし
- (Round 2)レビューの再現手順で不具合を確認 → 修正 → 同手順のテスト化 → パスを確認。第一版修正でのテスト失敗(`escapeRegExpChar` 文字クラス漏れ)も特定・修正済み

## 未解決・申し送り

- sort のモックはセル書式を追従させない(実機は追従)。書式付きソートの検証は実機統合テストへ
- `matchesCriterion` は自プロジェクト生成形式のみ対応の簡易実装(日付・アイコン/色・動的フィルタ非対応)
- `between` 系は非対応(必要なら value 配列受けの拡張を検討)
- `chartType: "bar"` → `columnClustered` の見た目確認は実機で
- 行非表示状態はシート単位共有のため、フィルタ再計算が既存非表示行を上書きする可能性
- v0.1(A〜F 群、全命令)実装完了。次は実機統合テスト(T007)
