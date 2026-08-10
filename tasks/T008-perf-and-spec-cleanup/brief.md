# T008: getSheetSchema 書式走査のオプトイン化と SPEC 追随

- 関連タスク: T003(書式走査の実装)、T007(実機計測: 書式走査を含むシナリオがフロー往復込み 35 秒と重いことを確認)

## 目的

T007 で実測された「getSheetSchema の書式ベース入力セル検出が実機で重い」問題を解消し、あわせて実機検証で確定した制約を docs/SPEC.md に反映して仕様と実装の乖離を無くす。

## やること

1. **書式ベース入力セル検出のオプトイン化**(設計判断済み。この方針で実装する)
   - `getSheetSchema` に `detectInputCells?: boolean`(既定 **false**)を追加
   - 既定(false)では `getCell()` による書式走査を一切行わず、`inputCells` は返さない(フィールド自体を省略)。ヘッダ推定・型推定・行数・空列は従来どおり返す
   - `detectInputCells: true` のときのみ従来の走査(上限 `MAX_FORMAT_SCAN_CELLS = 300` + truncated)を実行。上限値は据え置き(オプトインなら 300 セルのコストは許容範囲)
   - 走査をスキップした場合、AI が「検出したければ detectInputCells: true で再実行」と分かるよう、結果に軽いシグナル(例: `inputCellsSkipped: true`)を含めるかは実装判断に任せる(採否と理由を report に)
2. **docs/SPEC.md の更新**
   - A 群の表の `getSheetSchema` 行に `detectInputCells?` を反映(書式ベース入力セル検出はオプトインである旨)
   - 「既知の制約」節に追記: (a) Office Scripts のリンタ制約「API オブジェクト(Range/Worksheet/Table 等)のエイリアス(変数代入・自前インターフェース経由の受け渡し)は禁止。取得直後のメソッドチェーンで書く」(T007 で確定。詳細は docs/TESTING.md 参照の旨も)、(b) `getMergedAreas()` は結合領域 512 超で失敗、(c) セル単位の書式読み取りにバルク API が無いため書式走査系はコストが高くオプトイン + 上限付きである旨
   - 「バージョニングと拡張の指針」の v0.2 候補に、開発中に見送った項目を追記: `filterTable` の between(value 配列受け)、`clearRange` の hyperlinks 系、`getLayoutMap` の罫線 4 辺判定
3. **テスト更新**: 既定で走査しないこと(モックの getCell 呼び出しが発生しないことを検証できるならなお良い)、`detectInputCells: true` で従来の検出・truncated が機能することを固定。既存テストの期待値を新仕様に追随
4. **tools/itest.ps1 の追随**: Timing シナリオは `detectInputCells: true` で従来計測を維持しつつ、既定(false)の `getSheetSchema` が高速に返ることを確認するアサーションを追加。**実テナントで 1 回再実行して全 PASS を確認**(レート制限注意)
5. docs/TESTING.md の該当記述(書式走査の性能)にオプトイン化の結論を追記

## 対象・入力

- 読む: docs/SPEC.md、docs/TESTING.md(T007 の実測記録)、tasks/T007-cloud-itest/report.md、src/meta-ops.ts の getSheetSchema まわり
- 書く: `src/meta-ops.ts`、`tests/`、`docs/SPEC.md`、`docs/TESTING.md`、`tools/itest.ps1`

## 完了条件

- `npm test` 全件成功(既存 292 件 + 追随・追加分)
- `tools\itest.ps1` が実テナントで全 PASS(再実行 1 回で確認)
- docs/SPEC.md が実装と一致(detectInputCells、既知の制約、v0.2 候補)

## 制約・注意

- CLAUDE.md の制約に従う。コミットはしない。.ps1 は UTF-8 BOM・PS 5.1 互換
- SPEC の変更は上記指示の範囲に留める(命令カタログの他の行を書き換えない)
- SKILL.md / tools/deploy-osts.ps1 / docs/M365-SETUP.md は並行タスク T009 の担当なので触らない
- report.md の Write が拒否されたら報告全文をテキスト返却
