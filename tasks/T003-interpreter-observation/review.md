# T003: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: NG

### 指摘(重要度順)

1. [must] `Range.getCellProperties()` は実在しない ExcelScript API であり、`getSheetSchema` の書式ベース入力セル検出がこの架空 API の上に構築されている。
   - 該当: `types/excelscript.d.ts:95`(`getCellProperties` の宣言)、`types/excelscript.d.ts:117-134`(`CellPropertiesLoadOptions`/`CellProperties` 系型)、`src/meta-ops.ts:257`(`used.getCellProperties(...)` 呼び出し)、`tests/mock/excel-mock.ts:242-268`(モック実装)
   - 確認方法: 公式 ExcelScript API リファレンス(`OfficeDev/office-scripts-docs-reference` リポジトリ、`docs/docs-ref-autogen/excelscript/excelscript.range.yml`。`learn.microsoft.com/.../excelscript.range` の内容と同一のソース)を取得し、`Range` インターフェースの全メソッド名(100件超)を列挙したところ `CellProperties` を含むメソッドは一件も存在しなかった。リポジトリ全体の `docs-ref-autogen`(`toc.yml` 含む)を `cellpropert` で検索しても0件。プレビュー API 一覧(`preview-apis.md`)にも `Range` 関連の項目はゼロ。`getCellProperties`/`setCellProperties` は Office Add-ins 向けの **Excel JavaScript API**(`Excel.Range`、requirement set 1.9)には存在するが、これは Office Scripts が使う **ExcelScript** とは別の API 面であり、本プロジェクトが対象とする ExcelScript には存在しない。
   - 影響: report.md の「意図的な差異・解釈」8 は「クラウド統合テストでの実機確認待ち」という扱いだが、実際には公式ドキュメントだけで存在しないことが確定できる事実であり、確認するまでもなく誤り。このままでは、実際の Office Scripts エディタに `src/meta-ops.ts` を貼り付けた時点で `getCellProperties` が未定義のメンバとして型エラー(コンパイル不可)になり、`getSheetSchema` の書式ベース入力セル検出(docs/SPEC.md の表で明記された機能。「AIにとって使いやすいブック操作の原則」6 とも直結)がそもそも動作しない。ローカルの 67 件のテストは、実装ではなく「架空 API を実装した自作モック」が仕様通りに動いていることしか証明していない。
   - 補足: 実在する `RangeFont.getColor()` / `RangeFill.getColor()`(単一値、レンジ全体で書式が揃っている場合のみ有効な値を返す)は確認できたが、これは report.md 自身が指摘している通り「複数セルにまたがる書式の混在を判定できない」。かつ、セル単位ループ(`getCell(r,c).getFormat()...`)は brief.md の絶対制約で禁止されているため、「セル単位ループを使わずに書式ベースの入力セル検出を実現する」という要求は、少なくとも現時点の ExcelScript 公開 API だけでは実現できない可能性が高い。実装をやり直すか、あるいは SPEC.md 側の仕様(書式ベース検出の粒度をレンジ単位に緩めるなど)を見直すか、implementer 側で再検討してほしい。「後で実機確認すればよい」という先送りではなく、代替実装方針(または SPEC.md 改訂の提案)をこのラウンドで詰めてから再提出してほしい。

2. [should] `sampleRows` は `sheet` 指定時、ヘッダの有無に関わらず常に先頭行をヘッダとして扱う(`src/meta-ops.ts:637-641`)。`getSheetSchema` はヘッダ行推定ヒューリスティック(`isHeaderRow`)を持っているのに、`sampleRows` は同じシートに対して機械的に「1行目=ヘッダ」を適用するため、ヘッダ行のない生データシート(例: 数値だけが並ぶ行)に対して `sheet` パラメータで `sampleRows` を呼ぶと、本来のデータ1行目が `header` として返され、`rows` から欠落する。report.md の意図的な差異 6 で「より単純な実装」として明記されている既知の割り切りだが、この挙動を固定するテストが無い(`tests/meta-ops.sample-rows.test.ts` は常にヘッダ行のあるデータで検証している)。挙動をこのまま残すとしても、ヘッダなしシートでの `sampleRows` の挙動を1件テストで固定し、AI 向けの `error.hint` やドキュメントで「sheet 指定時は先頭行を常にヘッダとして扱う」ことを明示することを推奨する。

3. [nit] `getWorkbookInfo` の `definedNames` を文字列配列のみにしている点(`src/meta-ops.ts:182`, `types/excelscript.d.ts:149-152` で `NamedItem.getRange()`/参照式取得のメソッドを追加していない)。実際の `ExcelScript.NamedItem` には `getFormula()` 等、参照式を取得できるメンバが存在する(モック側 `MockNamedItem._getReference()` はテスト用に保持しているにもかかわらず、`getWorkbookInfo` の返却データには反映されていない)。report.md 意図的差異 3 で明記済みの割り切りであり許容範囲だが、AI が定義名の意味を推測する材料が名前だけになるため、将来的に参照式も返す拡張を検討する価値はある。ブロッカーではない。

### 確認したこと

- `tasks/T003-interpreter-observation/brief.md` / `report.md`、`CLAUDE.md`、`docs/SPEC.md`(封筒仕様・命令カタログ A 群・エラーコード一覧・原則)、`docs/TESTING.md`、`tasks/T001-cloud-test-foundation/review.md`・`tasks/T002-local-test-harness/review.md` を読了。
- 変更ファイルを全文読了: `src/meta-ops.ts`、`types/excelscript.d.ts`、`tests/mock/excel-mock.ts`、`tests/meta-ops.get-workbook-info.test.ts`、`tests/meta-ops.get-sheet-schema.test.ts`、`tests/meta-ops.read-range.test.ts`、`tests/meta-ops.scan-formula-errors.test.ts`、`tests/meta-ops.find-cells.test.ts`、`tests/meta-ops.sample-rows.test.ts`、`tests/README.md`、`tools/Invoke-Flow.ps1`(該当箇所)。
- `npm test` を実行し、`tsc -p tsconfig.json` の型チェック通過後、`node --test "dist/tests/**/*.test.js"` で 67 件 `ok`(`# fail 0`、終了コード 0、`duration_ms 1589.6389`)を確認。report.md の主張(既存14件+新規53件=67件全成功)と一致。
- `src/meta-ops.ts` に `import`/`export` が無いこと、B〜F 群のハンドラが未実装のままであること(`getLayoutMap`/`captureRangeImage` を含め T003 スコープ外)を目視確認。
- 観察系ハンドラがレンジ単位で `getValues()`/`getFormulas()`/`getNumberFormat()`/`getCellProperties()` を1回だけ呼ぶ構造になっており、セル単位ループでの「API 呼び出し」自体は無いことを確認(ただし `getCellProperties()` 自体が架空 API のため、この設計判断は前提から崩れている。[must] 参照)。
- 公式 ExcelScript API リファレンス(`OfficeDev/office-scripts-docs-reference` の `docs/docs-ref-autogen/excelscript/excelscript.range.yml` 他)を取得し、`Range`/`RangeFont`/`RangeFill`/`RangeFormat`/`Worksheet`/`Workbook`/`Table` の実在メンバと `types/excelscript.d.ts` の宣言を突き合わせた。`getCellProperties`/`CellProperties` 系以外(`getVisibility`/`setVisibility`、`addTable(address, hasHeaders): Table`、`getHeaderRowRange()`、`getRangeBetweenHeaderAndTotal()`、`getNames()`、`addNamedItem(name, reference, comment?)`、`RangeFont.setColor/setBold`、`RangeFill.setColor` 等)はすべて実在するシグネチャと一致することを確認した。
- report.md の「仕様との意図的な差異・解釈」9項目のうち、1(sheet 必須/省略パラメータの解釈)・3(definedNames を文字列配列に)・4(空列の定義)・5(書式検出の対象行)・7(sheet/table 同時指定時に table 優先)・9(addTable の先行実装)は SPEC.md の記述と整合し、解釈として妥当と判断した。2(LIMIT_EXCEEDED の2階層設計)は SPEC.md が発火条件を定義していない中で一貫した設計であり妥当。6(sampleRows のヘッダ扱い)は妥当な割り切りだがテスト・文書化が不足([should] 2 参照)。8(`getCellProperties` の実在性)は上記の通り実機確認を待つまでもなく誤りと判明したため [must] とした。

### 再レビュー時の観点

- [must] 1: `getCellProperties` に依存しない実装(または SPEC.md 側の仕様調整)に置き換えられているか。置き換え後は `types/excelscript.d.ts` から架空メンバを削除し、モック(`tests/mock/excel-mock.ts`)も実在 API のみで構成されていることを、今回と同様に公式リファレンスと突き合わせて再確認する。`getSheetSchema` の書式ベース入力セル検出の関連テストが新しい実装方式に合わせて更新・グリーンになっているか。
- [should] 2: `sampleRows` のヘッダなしシート(`sheet` 指定)の挙動を固定するテストが追加されているか、または `error.hint`/コメントでの文書化が行われているか。

## Round 2 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

なし。Round 1 の [must] 1 件・[should] 1 件・[nit] 1 件はいずれも解消を確認した。

### 確認したこと

- report.md(Round 2 分の追記)を通読。「[must] 対応の詳細」節で、架空 API と判明した経緯・実在 API との突き合わせ方法・却下した代替案(候補 (a) 一様性チェック+再帰分割)・採用方式(候補 (b) 走査上限付きセル単位読み取り)・性能特性の判断根拠が具体的に記録されていることを確認した。
- **[must] 1 の解消を確認**: `types/excelscript.d.ts` を再読し、`Range.getCellProperties()` / `CellPropertiesLoadOptions` / `CellProperties` 系の宣言がすべて削除され、代わりに実在の `getCell(row, column): Range`、`RangeFont.getColor()`/`getBold()`、`RangeFill.getColor()`、`getNumberFormats()`/`setNumberFormats()`、`NamedItem.getFormula()` が追加されていることを確認した。これらすべてを Round 1 と同じ手法(`OfficeDev/office-scripts-docs-reference` の `docs/docs-ref-autogen/excelscript/*.yml` を `curl` で直接取得)で再度突き合わせ、以下の実在シグネチャと一致することを確認した:
  - `Range#getCell`: `getCell(row: number, column: number): Range;`
  - `RangeFont#getColor`: `getColor(): string;` / `RangeFont#getBold`: `getBold(): boolean;`
  - `RangeFill#getColor`: `getColor(): string;`
  - `Range#getNumberFormat`(単数形、未使用であることも確認): 実際に「複数セルの場合は先頭セル(行0列0)のみ返す」という単一値 API であることをドキュメント本文で確認し、report.md の説明と一致
  - `Range#getNumberFormats`(複数形): `getNumberFormats(): string[][];`(真のバルク API)。`Range#setNumberFormats`: `setNumberFormats(numberFormats: string[][]): void;`
  - `NamedItem#getFormula`: 存在を確認(Round 1 では未検証だった `formula` 追加の根拠)
  - リポジトリ全体を `getCellProperties`/`CellPropert` で再検索し、ヒットなし(プレビュー API 一覧含む)を確認済み(Round 1 と同じ結論の再確認)
  - `src/meta-ops.ts`・`types/excelscript.d.ts`・`tests/` 配下を `grep -rn "getCellProperties\|CellPropert"` した結果、`src/meta-ops.ts:227` のコメント内(「架空 API だった」という説明のための言及であり、呼び出しではない)以外にヒットなし。型定義・モック・実装のいずれからも架空メンバが完全に消えていることを確認した。
- `src/meta-ops.ts` の `getSheetSchema`(240-328行目)を読み、`used.getCell(r, c)` を `MAX_FORMAT_SCAN_CELLS = 300` の上限まで呼び、上限到達時は `truncated: true` で打ち切る実装になっていること、`readRange`/`findCells`/`scanFormulaErrors` と同じ「non-fatal truncation」設計に統一されていることを確認した。この 1 箇所に限りセル単位の `getCell()` 呼び出しが残る点は、brief.md の「セル単位ループでの API 呼び出し禁止」の例外として、型定義コメント(`types/excelscript.d.ts:95-104`)・実装コメント(`src/meta-ops.ts:225-238`)・report.md の3箇所で理由が一貫して記録されていることを確認した。実在 API(`RangeFont`/`RangeFill` の単一値 `getColor()`/`getBold()`、真のバルクではない)の制約を踏まえると、この設計は妥当な落とし所と判断した。
- 却下案(候補 (a): 一様性チェック+再帰分割)の不採用理由(`getColor()` が複数セルレンジに対して「混在検知可能な特別値」を返す保証がないため、正しさを保証しようとすると結局 1×1 まで再帰することになり (b) と同等かそれ以下の走査量になる)を読み、論理的に妥当と判断した。
- **[should] 2 の解消を確認**: `SampleRowsResult` に `headerAssumed: boolean` が追加され(`src/meta-ops.ts:632`)、`sheet` 指定時は常に `true`(先頭行を機械的にヘッダとみなした推測値であることを示す)、`table` 指定時は常に `false`(テーブル自身の設定に基づくため)になることをコードで確認した。`tests/meta-ops.sample-rows.test.ts` に「sheet 指定時はヘッダ行推定をせず常に先頭行をヘッダ扱いする(既知の制約。headerAssumed: true で明示)」というテスト(71-89行目)が追加され、ヘッダ無しシート(数値だけの先頭行)で `headerAssumed: true` かつ本来のデータ1行目が `header` に取られる既知の挙動を固定していることを確認した。`table` 指定時のテスト(175行目付近)で `headerAssumed: false` も確認した。
- **[nit] 3 の解消を確認**: `getWorkbookInfo` の `definedNames` が `{ name, formula }` の配列に変更され(`src/meta-ops.ts:153-156, 187-193`)、`NamedItem.getFormula()` の実在確認と合わせて反映されていることを確認した。
- `npm test` を実行し、`tsc -p tsconfig.json` の型チェック通過後、`node --test "dist/tests/**/*.test.js"` で **70 件 `ok`、`# fail 0`、終了コード0**(`duration_ms 1649.8538`)を確認。report.md の主張(既存14件+新規56件=70件)と一致。新規/更新テストの中に `getSheetSchema` の 300 セル上限超過時の `truncated: true` を固定するテスト(`tests/meta-ops.get-sheet-schema.test.ts` の「書式ベース入力セル検出はデータセル数が上限(300)を超えると打ち切り」)があり、602 データセル中 300 件で打ち切られることを検証していることを確認した。
- `readRange`/`scanFormulaErrors`/`findCells` 関連のテストファイルは report.md の主張通り Round 1 から無変更であることを diff 相当の目視比較で確認した(このラウンドで壊れていないことの確認)。
- `src/meta-ops.ts` に `import`/`export` が無いこと、単一ファイル構成が維持されていることを再確認した。

### 申し送り(参考。ブロッカーではない)

- `MAX_FORMAT_SCAN_CELLS = 300` は目安値であり、report.md の「未解決・申し送り」に「クラウド統合テストで実測して調整する」旨が明記されている。T006(クラウド統合テスト整備タスク)でこの値の妥当性を実機で確認することを推奨する。
- `RangeFont.getColor()`/`RangeFill.getColor()` の複数セルレンジに対する「先頭セル方式」は公式ドキュメントに明記がなく推定である旨も report.md に明記されている。現在の実装は 1×1 セルに対してのみこれらを呼ぶため正しさには影響しないことをコードでも確認済み。
