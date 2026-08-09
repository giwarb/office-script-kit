# T004: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: NG

### 指摘(重要度順)

1. [must] `autoQuoteSheetNames`(`src/meta-ops.ts:1301-1340`)が、空白を含む**非 ASCII(日本語等)のシート名**を自動クオートしない。走査ロジックが `/[A-Za-z0-9_ ]/` という ASCII 限定の文字クラスでシート名候補の「ラン」を検出しており、日本語の文字(例: `売上`)に当たった時点でラン検出そのものが成立せず、直後の `!` チェックまで到達しない。
   - 再現(reviewer が一時テストで確認済み。`tests/` には該当ケースなし):
     ```ts
     const workbook = new MockWorkbook(["Sheet1", "売上 集計"]);
     runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=SUM(売上 集計!A1:A10)"]] });
     // 期待: "=SUM('売上 集計'!A1:A10)"
     // 実際: "=SUM(売上 集計!A1:A10)"(未クオートのまま)
     ```
   - 影響: docs/SPEC.md 原則9「シート名の引用符は機械が付ける」・brief.md 3「シート名の自動クオート」が要求する機能そのものが、日本語シート名に対して働かない。本プロジェクトの CLAUDE.md・docs はすべて日本語であり、実運用でのシート名(「売上 集計」「在庫 一覧」等、空白を含む日本語名)はごく普通に想定されるケースであって、稀なエッジケースではない。未クオートのまま Excel に書き込まれた数式は `#NAME?`/構文エラーになり、AI が `scanFormulaErrors` で検知はできるものの、`autoQuoteSheetNames` 自身が「AI に構文の枝葉を考えさせない」ために導入された機構である以上、この欠落は原則9の実装として未達と判断する。
   - 対応方針の一案: ラン検出の文字クラスを ASCII 限定ではなく「`"`(文字列リテラル開始)でも `!`・`(`・`)`・`,`・演算子でもない文字」という除外方式に変更するか、Unicode 文字クラス(`\p{L}` 等、ES2018 の `u` フラグ)を使う。テストに日本語シート名のケースを追加すること。

2. [should] `checkMergedCellWrite`(`src/meta-ops.ts:1249-1272`)が、結合領域の「アンカーが書き込み範囲に含まれるか」だけを見ており、結合領域全体が書き込み範囲に収まっているか(＝結合領域の右下端も範囲内か)までは見ていない。そのため、書き込み範囲が結合領域の一部だけを含み、かつアンカーも含む場合(結合領域を「はみ出す」書き込み)がすり抜ける。
   - 再現(reviewer が一時テストで確認済み):
     ```ts
     const workbook = new MockWorkbook(["Sheet1"]);
     const sheet = workbook.getWorksheet("Sheet1")!;
     sheet.getRange("A1:B2").merge(); // 結合領域 A1:B2、アンカー A1
     // A1:C1 は A1(アンカー)を含むが、結合領域全体(A1:B2)を包含していない
     runOp(workbook, { op: "writeRange", target: "A1:C1", values: [[1, 2, 3]] });
     // 現状: ok:true で書き込み成功(MERGED_CELL にならない)
     ```
   - 影響: docs/SPEC.md「結合セルの非アンカーセルを含む範囲への書き込みは MERGED_CELL エラー」の文言は「範囲が非アンカーセルを含むかどうか」を条件にしており、「アンカーを含むかどうか」だけでは不十分と読める。上記の例では B1 が結合領域(A1:B2)の非アンカーセルであり、この書き込み範囲(A1:C1)に含まれている。実 Excel での `setValues()` の挙動(範囲全体に対して一括で値を割り当てた場合、非アンカーセルに対応する値がどう扱われるか)は未検証だが、既存テスト(`tests/meta-ops.write-range.test.ts:118-126`)がカバーしているのは「結合領域と完全一致する範囲への書き込み」のみで、この「部分的にはみ出す」ケースは report.md にも記載がなく未検討と見える。
   - [must] にしなかった理由: 実 Excel の実際の挙動(値が黙って失われるのか、エラーになるのか)を reviewer 側で実機確認できておらず、「静かに間違う」ことを断定できないため。ただし、brief.md が要求する「クラウド統合テスト(T006)での検証」の対象として明示的に申し送ること、または `checkMergedCellWrite` を「結合領域全体を包含していなければアンカーを含んでいてもエラーにする」方向に強化することを推奨する。report.md に一切言及が無い点も含め、少なくとも申し送り事項としての記録が必要。

3. [nit] `tests/README.md` の「src/meta-ops.ts のスケルトン」節が「現時点(T002)では以下のみを実装している」のまま T003・T004 の内容(A〜F群の実装)を反映せず古いまま(T003 でも未修正)。ドキュメントとして紛らわしいので、次に触るタスクで更新することを推奨(ブロッカーではない)。

### 確認したこと

- `tasks/T004-write-and-meta-ops/brief.md`・`report.md`、`tasks/T003-interpreter-observation/report.md`、実際の `CLAUDE.md`(office-script-kit プロジェクトのもの)、`docs/SPEC.md`(B群・F群の表、エラーコード一覧、原則1〜10)、`tests/README.md` を読了。
- 変更・追加ファイルを全文読了: `src/meta-ops.ts`(全1725行)、`types/excelscript.d.ts`(全222行)、`tests/mock/excel-mock.ts`(全900行)、新規テスト8ファイル(`write-range`/`set-formulas`/`fill-formula-column`/`append-rows`/`clear-range`/`assert`/`comment`/`add-cell-comment`)。
- **実在 API 確認(観点1)**: `OfficeDev/office-scripts-docs-reference` の `docs/docs-ref-autogen/excelscript/*.yml`(`excelscript.range.yml`・`excelscript.rangeareas.yml`・`excelscript.worksheet.yml`・`excelscript.comment.yml`・`excelscript.contenttype.yml`・`excelscript.table.yml`・`excelscript.clearapplyto.yml`)を `curl` で直接取得し、T004 で新規追加された全メンバ(`Range.clear`/`getMergedAreas`/`merge`/`getColumn`/`getWorksheet`、`RangeAreas.getAreas`/`getAreaCount`/`getAddress`、`Worksheet.addComment`、`Comment.getContent`、`ContentType`(`plain`/`mention`)、`ClearApplyTo`(`all`/`contents`/`formats`/`hyperlinks`/`removeHyperlinks`/`resetContents`)、`Table.addRow`/`addRows`/`getRowCount`)のシグネチャを1件ずつ突き合わせた。すべて実在し、`types/excelscript.d.ts` の宣言と一致することを確認した(架空 API の混入なし。T003 Round 1 の教訓は活かされている)。`getMergedAreas()` の戻り値型が公式リファレンスの `syntax.content` では `RangeAreas`(non-optional)だが `summary` に「結合が無ければ undefined を返す」と明記されているため `RangeAreas | undefined` として宣言した判断も、`getUsedRange()` の既存の扱い方(T003)と一貫しており妥当と判断した。
- **文字列処理のエッジケース(観点2)**: `autoQuoteSheetNames`・`shiftFormulaRows` を読み、既存テスト(文字列リテラル内の `!`、既クオート済みシート名の二重クオート回避、空白なしシート名は素通し、絶対行参照 `C$1` は不変、関数名 `LOG10(...)` との衝突回避)をコードトレースで検証し正しく機能することを確認した。加えて reviewer 独自に一時テストを追加して以下を検証し、[must] 1 の日本語シート名の欠落を発見した(検証後に一時テストは削除済み)。
- **MERGED_CELL 判定ロジック(観点3)**: `checkMergedCellWrite` を読み、「アンカーが書き込み範囲内にあるか」だけを条件にしていることを確認。単一の非アンカーセルへの書き込み(既存テストでカバー)は正しく検出するが、[should] 2 の部分的はみ出しケースは検出しない。
- **dryRun の一貫性(観点4)**: `writeRange`/`setFormulas`/`fillFormulaColumn`/`appendRows`/`clearRange` の5命令すべてで、バリデーション(`SIZE_MISMATCH`・`MERGED_CELL`・必須パラメータ等)は dryRun でも実行され、実書き込み(`setValues`/`setFormulas`/`addRows`/`clear`)だけがスキップされる構造になっていることを確認した。結果オブジェクトの `dryRun` フィールドも5命令すべてに存在し一貫している。`addCellComment` は dryRun 非対応だが、これは report.md に理由(brief.md の dryRun 記述が B群を指すという解釈)が明記されており、妥当な設計判断と判断した。
- `npm test` を実行し、`tsc -p tsconfig.json` の型チェック通過後、`node --test "dist/tests/**/*.test.js"` で **133 件 `ok`、`# fail 0`、終了コード 0**(`duration_ms` 約4.3〜4.8秒)を確認。report.md の主張(既存70件+新規63件=133件)と一致。
- `grep` で `src/meta-ops.ts` に `import`/`export`/`require`/`fetch`/`process.`/`Buffer`/`document.`/`window.` の使用が無いことを確認(コメント内の言及を除く)。書き込み系ハンドラがいずれもレンジ単位の `setValues`/`setFormulas`/`addRows`/`clear` を1回だけ呼ぶ構造(セル単位ループでの書き込みなし)であることを目視確認した。`fillFormulaColumn` は数式配列を JS 側でループ構築するが、Excel API 呼び出し自体は `setFormulas()` の一括呼び出し1回のみであり、brief.md の「セル単位ループでの書き込み禁止」に抵触しない。
- reviewer が追加した一時検証用テストファイル(`tests/_tmp-review-check.test.ts` およびその `dist/` 出力)は検証後に削除し、`npm test` が 133/133 のクリーンな状態に戻ることを再確認済み。

### 再レビュー時の観点

- [must] 1: `autoQuoteSheetNames` が日本語を含む非 ASCII シート名(空白入り)も正しく自動クオートするか。修正後、非 ASCII シート名のテストケースが追加されているか。
- [should] 2: `checkMergedCellWrite` の部分的はみ出しケースについて、(a) ロジックを強化して検出するようにしたか、(b) 既知の制約として report.md に明記し、T006(クラウド統合テスト)での実機確認を申し送ったか、のいずれかの対応がなされているか。

## Round 2 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

なし。Round 1 の [must] 1 件・[should] 1 件・[nit] 1 件はいずれも解消を確認した。

### 確認したこと

- report.md(Round 2 分の追記)を通読し、Round 1 の3指摘それぞれへの対応方針・変更箇所が明記されていることを確認した。
- **[must] 1 の解消を確認**: `src/meta-ops.ts:1309-1374` を読み、`autoQuoteSheetNames` のラン検出方式が ASCII 限定の許可リスト(`/[A-Za-z0-9_ ]/`)から、`FORMULA_BOUNDARY_CHARS = "!()+-*/^&=<>,;:{}%\"'"`(`src/meta-ops.ts:1314`)に**含まれない**文字はすべてラン継続とみなす除外方式に書き換えられていることを確認した。この方式なら日本語を含む任意の非 ASCII 文字がラン検出に参加できるため、Round 1 で reviewer が発見した欠落パターン(ASCII 限定の許可リストだと "売" 等の非 ASCII 文字がランの構成文字として認識されない)が構造的に解消されていることをコードトレースで確認した。
  - Round 1 の再現手順(`=SUM(売上 集計!A1:A10)` → `'売上 集計'` にクオートされるべき)がそのままテスト化されていることを確認した(`tests/meta-ops.set-formulas.test.ts:120-127`、テスト名に「T004 レビュー Round 1 [must]」と明記)。`npm test` で該当テストが green であることを確認(下記)。
  - 追加で、空白なし日本語シート名はクオートしない回帰確認(`tests/meta-ops.set-formulas.test.ts:129-136`、`在庫一覧`)、全角スペース(U+3000)を含むシート名も空白として検出してクオートすること(`tests/meta-ops.set-formulas.test.ts:138-145`、`売上　集計`)がテスト化されていることを確認した。JS の正規表現 `\s` は Unicode 空白分離子(カテゴリ Zs、U+3000 含む)にマッチするため、この判定ロジック(`/\s/.test(run)`)は全角スペースも正しく検出できることをコードトレースで確認した。
  - 既存の ASCII シート名テスト(`Sales Data` のクオート、`'Sales Data'` の二重クオート回避、`Sheet2`(空白なし)は素通し、文字列リテラル内 `"Hello world!"` の `!` を誤検出しない)が全て green のままであることを確認し、除外方式への書き換えによる回帰が無いことを確認した。
- **[should] 2 の解消を確認**: `checkMergedCellWrite`(`src/meta-ops.ts:1259-1286`)を読み、判定条件が「アンカーが書き込み範囲内にあるか」から「結合領域**全体**(`mergeRowStart`/`mergeRowEnd`/`mergeColStart`/`mergeColEnd`)が書き込み範囲(`rStart`/`rEnd`/`cStart`/`cEnd`)に完全に含まれているか」に変更されていることを確認した。この条件なら、結合領域が範囲に完全に含まれていればアンカーも自動的に含まれるため、旧来の「非アンカーセル単体への書き込み」ケースと Round 1 で新たに発見した「アンカーは含むが結合領域の残りがはみ出すケース」の両方を同じ条件式で検出できることをコードトレースで確認した。
  - Round 1 の再現手順(結合領域 `A1:B2`、書き込み範囲 `A1:C1` → アンカー A1 は含むが B2 が範囲外 → MERGED_CELL になるべき)がそのままテスト化されていることを確認した(`tests/meta-ops.write-range.test.ts:128-141`、テスト名に「T004 レビュー Round 1 [should]」と明記)。hint に結合領域全体のアドレス(`Sheet1!A1:B2`)も含まれるようになっており、AI の自己修復ヒントとして情報量が増えている点も確認した。
  - 既存の「単一の非アンカーセルへの書き込みは MERGED_CELL」(`tests/meta-ops.write-range.test.ts:105-116`、`tests/meta-ops.set-formulas.test.ts:81-91`)、「結合領域全体と完全一致する範囲への書き込みはエラーにならない」(`tests/meta-ops.write-range.test.ts:118-126`)のテストが全て green のままであることを確認し、判定強化による回帰が無いことを確認した。
- **[nit] 3 の解消を確認**: `tests/README.md` の「src/meta-ops.ts の実装状況」節(124行目以降)が、T002 時点の骨格の説明と、T003(A群)・T004(B群+F群+横断原則)・未実装(C〜E群、`getLayoutMap`/`captureRangeImage`)の状況を分けて記載する形に更新されていることを確認した。
- `npm test` を実行し、`tsc -p tsconfig.json` の型チェック通過後、`node --test "dist/tests/**/*.test.js"` で **137 件 `ok`、`# fail 0`、終了コード 0**(`duration_ms` 約4.4秒)を確認。report.md の主張(既存70件+新規67件=137件)と一致。
- report.md の「Round 2 の修正は型定義変更なし」という記述どおり、`types/excelscript.d.ts` に差分が無い(今回の2指摘はいずれも `src/meta-ops.ts` 内のロジックのみの修正)ことを確認した。
- `grep` で `FORMULA_BOUNDARY_CHARS`/`checkMergedCellWrite`/`autoQuoteSheetNames` の呼び出し箇所を再確認し、`writeRange`/`setFormulas`/`fillFormulaColumn` の3命令すべてで新しい `checkMergedCellWrite` が使われていること、`setFormulas`/`fillFormulaColumn` の2命令で新しい `autoQuoteSheetNames` が使われていることを確認した(呼び出し箇所自体は Round 1 から変更なし)。
