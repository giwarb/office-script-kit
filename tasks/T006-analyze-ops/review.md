# T006: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: NG

### 指摘(重要度順)

1. **[must] `filterTable` の custom フィルタ(`{operator, value}`)は、`value` に含まれる `*`/`?` が Excel のワイルドカードとして解釈され、意図しない行がヒットする(エスケープ処理が皆無)。**
   `src/meta-ops.ts` の `buildCustomFilterCriterion()`(約 L2369〜L2392)は `equals`/`notEquals`/`greaterThan`/…/`contains`/`beginsWith`/`endsWith` のいずれでも、ユーザー指定の `value` をそのまま文字列連結して `criterion` を組み立てている(例: `equals` → `"=" + value`、`contains` → `"* + value + "*"`)。実在の `Filter.applyCustomFilter()` の criterion 構文では `*`/`?` はワイルドカード、リテラルとして扱うには `~` でエスケープする必要がある(Excel のカスタムオートフィルタの標準仕様。`excelscript.filteroperator.yml` の実行例 `applyCustomFilter(">0", "<=60", ...)` 自体は数値比較のみで問題を露呈しないが、文字列値では顕在化する)。しかし本実装にはこのエスケープが一切なく、`tests/mock/excel-mock.ts` の `wildcardToRegExp()`(L369)も `~` を解釈しない(=同じ穴を持つモックで再現テストしている)。
   再現(実際に `npm test` 環境で確認済み。テストファイルは今回のレビュー用に作成し、レビュー後に削除済み):
   ```ts
   // A2="A*B"(リテラルの部分文字列としてユーザーが意図した値), A3="AxyzB"(無関係な値)
   filterTable: { table: "T", column: "名前", criteria: { operator: "equals", value: "A*B" } }
   // => criterion: "=A*B" 
   // 結果: A2("A*B" 本来ヒットすべき行)も A3("AxyzB" 本来ヒットしてはいけない行)も
   //       どちらも非表示にならない(＝どちらも「一致」と判定される)
   ```
   `equals` のはずが実質「ワイルドカード一致」になり、`AxyzB` が `A*B` と「等しい」と誤判定される。これは SPEC.md の原則4「『評価できた』と『正しい』は別物」がまさに警告している種類の不具合(エラーは出ず、静かに間違った絞り込み結果を返す)。`value` に `*`/`?`/`~` を含むデータ(型番・注記・正規表現もどきの文字列等)は現実にあり得るため、`INVALID_PARAMS` で弾く手当てもされておらず、AI が自己修復する手がかりもない。
   修正方針の一案: `buildCustomFilterCriterion()` で `value` 中の `~`→`~~`、`*`→`~*`、`?`→`~?` の順にエスケープしてから criterion に埋め込む。あわせて `tests/mock/excel-mock.ts` の `wildcardToRegExp()`/`matchesCriterion()` 側も `~` エスケープを解釈するよう対応しないと、モック上でこの修正の効果を検証できない(現状のモックは実 Excel の `~` エスケープ構文自体を認識しない)。
   report.md の「未解決・申し送り」にもこの制約は記載されておらず、リスクが読者に伝わらない(SPEC.md 原則7「仮定はセルに残す」と同じ精神で、既知の制約は文書化が必要)。

### 確認したこと

- `npm test`: **286/286 成功**(`# fail 0`、終了コード 0)。既存 242 + 新規 44 件(sort-range 13 / sort-table 7 / filter-table 10 / clear-filters 4 / add-chart 10)。
- 追加された型宣言(`SortField`/`RangeSort`/`TableSort`/`Filter`/`FilterOperator`/`FilterDatetime`/`FilterDatetimeSpecificity`/`Table.getSort`/`getColumn`/`clearFilters`/`TableColumn.getFilter`/`Worksheet.addChart`/`getCharts`/`Chart`/`ChartTitle`/`ChartType`(68メンバ)/`ChartSeriesBy`/`Range.getSort`)を、`OfficeDev/office-scripts-docs-reference` の該当 YAML(`excelscript.sortfield.yml`/`excelscript.rangesort.yml`/`excelscript.tablesort.yml`/`excelscript.filter.yml`/`excelscript.filteroperator.yml`/`excelscript.filterdatetime.yml`/`excelscript.filterdatetimespecificity.yml`/`excelscript.table.yml`/`excelscript.tablecolumn.yml`/`excelscript.worksheet.yml`/`excelscript.chart.yml`/`excelscript.charttitle.yml`/`excelscript.charttype.yml`/`excelscript.chartseriesby.yml`/`excelscript.range.yml`)を `curl` で直接取得して突き合わせ。シグネチャ・メンバ名とも実在を確認。特に `ChartType` は公式が69メンバ(`invalid` 含む)、宣言側は `invalid` を除いた68メンバで完全一致。架空 API は見つからなかった(過去タスクで指摘された前例の再発なし)。
- `sortRange.keys[].column`(1-based 列番号、`target` 内の相対位置)と `sortTable.keys[].column`/`filterTable.column`(ヘッダ名の文字列)の非対称設計を確認。既存の `insertRows`/`insertColumns` の `at`(`src/meta-ops.ts` L1741, L1764)が同じ 1-based 位置指定であることを確認し、`sortRange` 側の流儀と整合していることを確認。各エラーメッセージ・hint(例: 「sortRange の column は target の左端からの1-based列番号です。」「sortTable の column はテーブルのヘッダ名です。」)は型不一致時にその流儀を明示しており、AI が自己修復できる情報量になっている。
- `filterTable` の `mode: "custom"` 時の `applyCustomFilter()` 呼び出しと、`mode: "values"` 時の `applyValuesFilter()` 呼び出しの分岐(`filterTableOp`)を確認。上記 [must] を除けば operator → criterion 変換ロジック自体(比較演算子の記号選択)は正しい。
- モックのソート実装(`MockWorksheet._sortRows`)を読み、値・数式が行単位で一緒に移動すること、書式は追従しないこと(report.md 記載どおり)、ブランクは昇順・降順を問わず末尾に来ること(`compareForSortField` L284-306、`ascending` 分岐をブランク判定より後に行っているため常に末尾)を確認。`sortTable._applySort()`(L1968）がソート後に `columnFilters.size > 0` なら `_recomputeFilterVisibility()` を呼んでおり、フィルタ後ソートでも可視状態が破綻しない設計になっていることを確認(テスト `tests/meta-ops.sort-table.test.ts` には filterTable と組み合わせた直接のテストはないが、実装ロジックは妥当)。
- 上記 [must] の再現を、一時テストファイル(`tests/zzz-repro.test.ts`)を作成してビルド・実行して確認した後、`dist/tests/zzz-repro.*` ともに削除済み(リポジトリに変更は残していない)。`git status` で作業ツリーに新規ファイルが残っていないことを確認済み。
- ソースコードは変更していない。

### 再レビュー時の観点

- `buildCustomFilterCriterion()` に `~`/`*`/`?` のエスケープが入っているか。エスケープ後の criterion 文字列を使って、上記再現手順(`value: "A*B"` で `A*B` のみがヒットし `AxyzB` はヒットしないこと)が通ることを確認する。
- `tests/mock/excel-mock.ts` の `matchesCriterion`/`wildcardToRegExp` が `~` エスケープを正しく解釈するよう更新されているか(でなければ src 側の修正をモック上で検証できない)。
- `contains`/`beginsWith`/`endsWith` 側でも、`value` 自身に `*`/`?` を含むケースのテストが `tests/meta-ops.filter-table.test.ts` に追加されているか。
- 上記対応により生じる副作用(例えば数値比較系 `greaterThan` 等で `value` が文字列化されたときの影響)がないか。
- `npm test` が全件成功すること。
- report.md の「未解決・申し送り」または該当箇所に、エスケープ方針(対応した場合)または既知の制約(対応しない判断をした場合)が明記されているか。

## Round 2 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

1. [should] `tests/README.md` の「E群(集計・応用系)モックの実装範囲とトレードオフ」節(custom フィルタの段落)が Round 2 のチルダエスケープ対応を反映していない。現状の記述は「先頭の比較演算子を取り除いた残りをワイルドカード(`*`/`?`)付き文字列と数値のどちらとして扱うか自動判定する」のままで、`hasUnescapedWildcard()`/`unescapeFilterCriterionValue()` によるチルダエスケープの解釈(`~*`/`~?`/`~~` をリテラルとして扱う)が新設された事実に触れていない。誤りではないが、Round 1 の must 対応で導入した重要な仕様(どの演算子がエスケープ対象か等)が実装トレードオフ集から読み取れないままなので、次にこのファイルを読む人(AI 含む)のために一言追記した方がよい。ブロッカーではない。

### 確認したこと

- **Round 1 再現手順の再検証**: `src/meta-ops.ts` の `escapeFilterCriterionValue()`(新設)が `equals`/`notEquals`/`contains`/`beginsWith`/`endsWith` の5演算子で `value` に `replace(/~/g, "~~").replace(/\*/g, "~*").replace(/\?/g, "~?")` を適用してから criterion に埋め込むよう修正されていることを確認。`tests/mock/excel-mock.ts` 側も `hasUnescapedWildcard()`/`unescapeFilterCriterionValue()`/`wildcardToRegExp()` の書き換えでチルダエスケープに対応済み。
  - Round 1 の指摘と同じ手順を独自に一時テストファイル(`tests/zzz-repro2.test.ts`、レビュー後削除済み)で再実行し、`criteria: { operator: "equals", value: "A*B" }` に対して `"A*B"` の行のみ表示・`"AxyzB"` の行は非表示になることを確認(修正前は両方表示のままだった不具合が解消されている)。追加で `value: "A?*B"`(`?` と `*` が連続するケース)でも同様に正しくリテラル一致することを確認。
  - `tests/meta-ops.filter-table.test.ts` に実装が追加した固定テスト6件(`equals`/`notEquals`/`contains`/`beginsWith`・`endsWith`/`~` 自体を含む値/`greaterThan` の非影響確認)を読み、いずれも妥当な検証内容であることを確認。
- **エスケープ順序(`~`→`~~` を先に行う)の正しさ**: `escapeFilterCriterionValue()` を手でトレースし、例えば生の値 `"~*"`(チルダの直後にアスタリスク)が `"~~~*"` に変換され、モック側の `unescapeFilterCriterionValue()` で正しく `"~*"` に復元されること、`hasUnescapedWildcard()` がこれを「エスケープ済みでワイルドカードなし」と判定することを手動トレースで確認。もし `*`→`~*` を先に行っていたら、その後の `~`→`~~` 置換で自分が挿入したエスケープ用 `~` まで再エスケープしてしまい二重エスケープになるところ、実装は `~` を最初に処理しているため問題なし。
- **比較演算子(`greaterThan`/`greaterThanOrEqual`/`lessThan`/`lessThanOrEqual`)を対象外にした判断**: 妥当と判断。Excel のカスタムオートフィルタのワイルドカード解釈は等価判定(`=`/`<>`、および `contains` 等が組み立てる `*`/`?` を伴う等価判定)に紐づく機能であり、`>`/`>=`/`<`/`<=` は数値・順序比較でありワイルドカード構文自体が意味を持たない、という実装コメントの説明は Excel の一般的な仕様理解と整合する。本プロジェクトの `FILTER_OPERATORS` でもこれら4演算子は数値比較用途が主眼であり、`tests/meta-ops.filter-table.test.ts` の「`greaterThan` は数値比較のまま影響を受けない(副作用確認)」テストで非対象化による回帰がないことも確認済み。実務上、比較演算子に `*`/`?` を含む文字列を渡すユースケース自体が想定しにくく、スコープを絞った判断として妥当(YAGNI)。
- モック側 `escapeRegExpChar()` の文字クラスに `*`/`?` を追加した副次バグ修正も確認。修正前は `~*`/`~?` をアンエスケープした後、そのリテラル `*`/`?` を正規表現に埋め込む際にエスケープされず、結局ワイルドカードとして再解釈されてしまう二次バグがあったはずで、報告どおりの修正内容になっている。
- `npm test`: **292/292 成功**(`# fail 0`、終了コード 0。既存 242 + 新規 50 件)。自分で再実行して確認した。
- `git status` で作業ツリーに一時ファイルが残っていないことを確認(レビュー用に作成した `tests/zzz-repro2.test.ts` とそのビルド成果物は削除済み)。
- ソースコードは変更していない。

### 再レビュー時の観点

(次ラウンドがあれば)上記 [should] の `tests/README.md` 追記が反映されているか程度で、他に大きな懸念はない。
