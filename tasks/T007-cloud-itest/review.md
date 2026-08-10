# T007: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

1. [should] `tools/_itest-funcs-debug3.ps1` という未追跡のデバッグ用スクラッチファイルが `tools/` 直下に残っている(`git status` で `??` の untracked)。中身は `itest.ps1` の初期開発版で、`New-OskMetaOpsOstsContent` 内に `Convert-OskLineCommentsToBlockComments`(「型注釈付き複数行オブジェクトリテラルの直前に非ASCIIの `//` 行コメントがあると RunScriptProdV2 のコンパイラが TS1109 で落ちる」という仮説への回避策として `//` を `/* */` に変換する関数)が実装されている。この仮説は最終版の `tools/itest.ps1` には引き継がれておらず(該当関数が存在しない)、`docs/TESTING.md`・`report.md` の「実機で発見した不具合」6件のリストにも載っていない。今回の実機実行(後述)は最終版 `itest.ps1`(コメント変換なし)で全 91 アサーション PASS しており、実際の原因は不具合4(`Get-Content -Raw` のエンコーディング未指定によるコメント文字化け)であって、このデバッグファイルの仮説は誤診断のまま放棄されたものと判断できる。機能上の実害はない(未追跡なので `git add <特定ファイル>` の運用ではコミットに混入しない)が、誤った仮説を含む書きかけコードが `tools/` に残っているのは今後の読者を混乱させる。削除を推奨
2. [should] レビュー時に自分で `tools\itest.ps1` を1回実行したところ、終了時の後片付けで `.osts` は削除できたが `.xlsx`(`itest-workbook-20260810-101734.xlsx`)が Excel Online のセッションロック(423)でリトライ後も削除できず、SPO の `office-script-kit/` フォルダに残存した。`Remove-OskSpoFileBestEffort` の「1回リトライしてダメなら警告して続行」という設計自体は brief.md の要求どおりで妥当であり、コード上の不具合ではない(report.md が記録する既知の実機挙動と一致)。Graph DELETE を直接叩いての手動削除はサンドボックスの許可分類器にブロックされ、reviewer からは削除できなかった。ロックは時間経過で自然解除される見込みだが、現時点で1ファイルが残存している旨をユーザーに申し送る(this review 起因の残留であり、実装側の post-cleanup の欠陥ではない)

### 確認したこと

- `tasks/T007-cloud-itest/brief.md`・`report.md`、`CLAUDE.md`、`docs/TESTING.md`(RunScriptProdV2 確定事実節・itest.ps1 節)を通読
- `src/meta-ops.ts` の3修正を `git diff` で確認:
  - `createTable`: `sheet.addTable(range.getAddress(), ...)` → `sheet.addTable(parsed.rangeAddress, ...)`(ローカルアドレス化)。コメントで理由が明記されている
  - `findTable`: `{ table: t, sheet: sheets[i] }` → `{ table: t, sheet: t.getRange().getWorksheet() }`。実機の `getTable()` がブック全体検索である旨のコメントも整合
  - `resolveWriteRange`: 戻り値を自前の `WriteTarget { range, sheetName }` から `ExcelScript.Range` 直接返却に変更。呼び出し側(`writeRange`/`setFormulas`)も `range.getWorksheet().getName()` の直接メソッドチェーンに追従済み。`grep` で `WriteTarget` の残存参照が無いことを確認
  - 3箇所とも「取得直後の直接メソッドチェーンは可、自前オブジェクトのプロパティ経由での代入/引数渡しは不可」というエイリアシング制約の説明とコード側の実装が一致している
- `npm test` を実行 → **292/292 PASS**、終了コード 0(report.md の記載と一致)
- `tools\itest.ps1` を実テナントに対して **1回だけ実行**(認証はキャッシュ済みトークン、対話サインイン不要):
  - 5シナリオすべて Success=True、**PASS: 91 FAIL: 0**、`itest 完走: 全シナリオ PASS。` を確認(report.md / docs/TESTING.md の「全91アサーション PASS」と一致)
  - Structure/Format シナリオの envelope summary は `succeeded=14 failed=1` だったが、これは `mergePartial`(結合セルの一部だけへの書き込み)が意図的に `MERGED_CELL` で失敗する設計どおりの op であり、`Test-OskOpError` で正しく検証されているため異常ではない
  - `getSheetSchema(Big)` の書式走査は今回 **45,167ms**(report.md の実測値 35,484ms とは差があるが、フロー往復込みのネットワーク変動によるものと考えられ、「明確に重い」という定性的結論に影響しない)
  - 終了時の後片付け: `.osts` は削除成功、`.xlsx` は 423 ロックでリトライ後も失敗(上記指摘2参照)
- `itest.ps1` のアサーション内容を精読し、(b) の観点で「ok:true だけでなく値の正しさ」を検証しているか確認:
  - `fillFormulaColumn`/`setFormulas` の `preview` が実際の計算値(30/100/30、160、`#DIV/0!`)であることを個別に検証
  - `readRange` の実測値(D2=30, F2=160)、`getSheetSchema` の `truncated`/`scannedCells`(300)/`totalDataCells`(327)、書式ベース入力セル検出(`blueFont`/`fill` の reasons)、`scanFormulaErrors` の `errorType`、`captureRangeImage` の PNG マジックナンバー、`MERGED_CELL` エラーのヒント文字列(アンカー B2)、`sortTable` 降順後の実際の行順(Gadget→…→Gizmo)など、brief.md が名指しした「実機でしか検証できない項目」はすべて値レベルで検証されている
  - 単純な構造操作(`addSheet`/`insertRows`/`autofitColumns`/`comment` 等)は ok:true のみの確認に留まるが、後続 op が正常動作していることで間接的に裏付けられており、この粒度は妥当と判断
- `docs/TESTING.md` の追記(itest.ps1 節・実機検証申し送り5項目の結論・発見不具合6件)を通読し、brief.md の申し送り事項(書式走査の実行時間・結合セル・freezePanes・chartType bar・scanFormulaErrors)すべてに結論が記載されていることを確認。CLAUDE.md の `tools\itest.ps1` という記載と実体(新規作成された `tools/itest.ps1`)が一致することを確認
- `tools/ping-cloud.ps1`・`tests/README.md` の diff を確認し、brief.md の3件の小修正(`.DESCRIPTION` 更新/チルダエスケープ追記/SPO後片付け追加)がすべて反映されていることを確認
- `[System.Management.Automation.Language.Parser]::ParseFile` で `tools/itest.ps1` を構文チェック → エラーなし。`tools/itest.ps1`・`tools/ping-cloud.ps1` の先頭バイトが `EF BB BF`(UTF-8 BOM)であることを確認
- `git status`/`git diff --stat` で変更ファイル一覧を確認し、意図しない変更が無いことを確認(コミットはしていない)

### 再レビュー時の観点

本ラウンドは OK 判定であり再レビュー不要。もし対応する場合は以下を確認する。

- [should] 1: `tools/_itest-funcs-debug3.ps1` が削除されているか
- [should] 2: SPO 上に残存した `itest-workbook-20260810-101734.xlsx`(このレビュー実行由来)が手動またはロック解除後の再実行で削除されているか(実装側の対応不要、ユーザー確認事項)
