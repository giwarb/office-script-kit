# T007: 実装報告

- 結果: 完了
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

`tools/itest.ps1`(クラウド統合テストの入口)を新規作成し、`src/meta-ops.ts` の内容をそのまま body に埋め込んだ `.osts` を実テナント(SPO + Power Automate + Excel Online)にアップロードして、v0.1 全命令(A〜F群)を 5 回のフロー呼び出しにまとめて実行した。

実行の過程で、ローカル単体テストでは検出できない**実機特有の不具合を計 6 件**発見した。うち 2 件は `src/meta-ops.ts` 自体の実バグ(`createTable`/`findTable`)で修正し `npm test`(292件)を維持、1 件は実機プラットフォームの制約(Office Scripts API のエイリアシング禁止)への設計対応、残り 3 件は `tools/itest.ps1`(PowerShell 5.1)側のツール不具合で itest.ps1 内で回避した。最終実行は**全 91 アサーション PASS(終了コード 0)**。brief.md が指定した実機検証の申し送り事項にもすべて結論を出し、`docs/TESTING.md` に記録した。T001/T006 review の申し送り 3 件(nit 1・should 2)もあわせて解消した。

## 変更・成果物

- `tools/itest.ps1`(新規): `.osts`/`.xlsx` 生成 → アップロード → 5 シナリオ(Setup/Timing/Observe/Structure-Format/Analyze、計 57 op)をフロー経由で実行 → PASS/FAIL 集計 → SPO 側テストファイルのベストエフォート削除
- `src/meta-ops.ts`(実バグ 2 件 + 設計対応 1 件):
  - `createTable`: `sheet.addTable()` へのアドレスをシート名接頭辞つきからローカルアドレスに変更
  - `findTable`: 所属シートを `sheets[i]`(誤り)から `t.getRange().getWorksheet()`(正)に変更
  - `resolveWriteRange`: 戻り値を自前インターフェースから `ExcelScript.Range` 直接返却に変更(エイリアシング制約対応)
- `tools/ping-cloud.ps1`: `.DESCRIPTION` 修正(T001 nit)+ 終了時ベストエフォート削除追加(T001 should)
- `docs/TESTING.md`: 「クラウド統合テスト(全命令実行): itest.ps1」節を新設(実行方法・シナリオ構成・実機検証の結論 5 項目・発見不具合 6 件)
- `tests/README.md`: チルダエスケープ対応を追記(T006 should)

## 実機で発見した不具合

### A. `src/meta-ops.ts` の実バグ(修正・npm test 維持)

1. **`createTable` がテーブルを意図しないシートに作成**: `sheet.addTable()` にシート名接頭辞つきアドレス(`"Data!A1:D4"`)を渡すと実機では意図しないシートに作成される。ローカルアドレスを渡すよう修正
2. **`findTable()` の所属シート判定ミス**: 実機の `Worksheet.getTable(name)` はシート固有でなくブック全体から見つけて返すため、走査順で最初のシートを誤って所属シートとしていた。`t.getRange().getWorksheet()` で真の所属シートを取得するよう修正

### B. 実機プラットフォームの制約(設計変更で対応)

3. **`Aliasing or assignment of Office Scripts APIs is not allowed`**: RunScriptProdV2 のリンタは、自前インターフェースのプロパティ経由で取得した Range 等の変数代入・関数引数渡しを拒否する(取得直後のメソッドチェーンは可)。ローカルの transpile では検出不能。`resolveWriteRange()` を `ExcelScript.Range` 直接返却に設計変更して解消。今後のハンドラ追加の設計指針として docs/TESTING.md に明記

### C. `tools/itest.ps1`(PowerShell 5.1)側の不具合(itest 内で対処)

4. **`Get-Content -Raw` の既定エンコーディング**: BOM なし UTF-8 の src を CP932 として誤読 → 文字化けした body がコンパイルエラーに(切り分けに最も時間を要した落とし穴)。`-Encoding UTF8` 明示で解決
5. **`ConvertTo-Json` の巨大文字列 + 高 `-Depth` での指数的膨張**(PS 5.1 の再現性ある不具合): `JavaScriptSerializer` + 手動 JSON 組み立てで回避
6. **1 行だけの 2 次元配列リテラルのフラット化**: `@(@('x'))` → `["x"]` になる問題を `@(, @('x'))` で回避

## 検証

- **`npm test`**: 292/292、終了コード 0(src 修正後も維持)
- **`tools\itest.ps1` の実テナント実行(最終)**: 全 5 シナリオ・57 op・**91 アサーション全 PASS**、終了コード 0
  - `fillFormulaColumn` の `preview` が実際の計算値(Qty×Price)を返すことを実測確認(ローカルでは不可能だった本丸の検証)
  - `setFormulas` の `preview` 実測値確認、`=1/0` の `preview` が実機の `#DIV/0!` を反映
  - `getSheetSchema` の書式走査(327 セル中 300 打ち切り)はフロー往復込み **35,484ms**
  - `scanFormulaErrors` が実機の `#DIV/0!` を正しく検出。`captureRangeImage` は有効な PNG
  - 結合セル: 全体を含む書き込みは成功、一部のみは `MERGED_CELL` — 両方を実測確認
  - `sortTable`/`filterTable`/`addChart` 実機成功
- **SPO 後片付け**: `office-script-kit/` フォルダを 0 件まで削除完了(ロック残存 1 件も時間経過後の再試行で削除。過去タスクの残存ファイルも清掃)
- 全 `.ps1` を ParseFile 構文チェック、UTF-8 BOM 確認

## 未解決・申し送り

- `MAX_FORMAT_SCAN_CELLS = 300` は実機で明確に「重い」(書式走査含むシナリオが 35 秒)。次タスクで 100〜150 への引き下げ、または書式検出のオプトイン化を検討
- エイリアシング制約は docs/TESTING.md にのみ記録(docs/SPEC.md「既知の制約」への転記を推奨。brief の書き込み対象外だったため)
- `freezePanes`/`addChart` は成功確認のみ(ヘッドレスのため見た目の目視は未実施)
- `sortRange` は実機成功のみ確認(行順の値検証はローカルでカバー済み)
