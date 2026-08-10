# T006: 集計・応用系(E 群)の TDD 実装 — v0.1 カタログ完成

- 関連タスク: T003〜T005(A/B/C/D/F 群実装済み。コミット済み)

## 目的

docs/SPEC.md の E 群(集計・応用)5 命令を実装し、v0.1 の命令カタログを完成させる。

## やること

1. **E 群命令**(docs/SPEC.md「E. 集計・応用」)
   - `sortRange`(`target`, `keys`: [{column, ascending}])/ `sortTable`(`table`, `keys`)
   - `filterTable`(`table`, `column`, `criteria`: values 配列 or {operator, value})
   - `clearFilters`(`table`)
   - `addChart`(`sheet`, `sourceRange`, `chartType`("line"|"bar"|"pie"|"scatter"), `title?`, `position?`)。v0.1 は基本 4 種のみ
2. **モック・型定義の拡張**: ソート(`RangeSort`/`TableSort` の `apply`)、フィルタ(`Filter` の `applyValuesFilter`/`applyCustomFilter`/`clear` 等)、グラフ(`Worksheet.addChart(chartType, sourceData, seriesBy?)`、`Chart` の title/位置設定)。**全メンバを公式リファレンス(OfficeDev/office-scripts-docs-reference の YAML を curl 取得)で実在確認してから宣言する(確立済みの規律)**
   - `criteria` の {operator, value} は実在の `FilterOperator`/`FilterCriteria` にマップできる範囲で受け、対応不能な operator は `INVALID_PARAMS` + hint
   - `keys.column` は「ヘッダ名 or 1-based 列番号」のどちらを受けるか、既存命令(fillFormulaColumn の headerName 等)との一貫性を考えて決め、report に記録する
3. **dryRun 対応**: sortRange/sortTable/filterTable/clearFilters/addChart も「何をするはずだったか」を返す
4. **テスト**: 各命令の正常系 + 異常系(TABLE_NOT_FOUND / INVALID_RANGE / INVALID_PARAMS / 未対応 chartType・operator)。モックのソートは実際に並べ替えを実装して結果を検証(値・数式・書式の行単位の一貫性まで再現するかは実装コストと相談し、割り切りは tests/README.md に明記)

## 対象・入力

- 読む: CLAUDE.md、docs/SPEC.md(E 群)、tests/README.md、tasks/T005-structure-format-layout/report.md
- 書く: `src/meta-ops.ts`、`tests/`、`types/excelscript.d.ts`

## 完了条件

- `npm test` が全件成功(既存 242 件 + 新規)
- E 群 5 命令が SPEC の表どおりに動作し、v0.1 カタログ(A〜F 群)が全命令実装済みになる
- 実在 API 確認の結果と設計判断を report.md に記録

## 制約・注意

- CLAUDE.md の制約に従う。外部ライブラリ追加禁止。コミットはしない
- バルク API 厳守。モックにだけ存在する API を作らない
- report.md の Write が拒否されたら報告全文をテキスト返却
