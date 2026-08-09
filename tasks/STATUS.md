# タスク状況

最終更新: 2026-08-10

状態: 実装中 → レビュー中 → 完了(NG なら 差戻 → レビュー中 を繰り返す)

## 進行中

| ID | タイトル | 状態 | エージェント |
| --- | --- | --- | --- |
| T005 | 構造系 + 整形系 + getLayoutMap / captureRangeImage | レビュー中 | implementer: aa7da308c95737539 / reviewer: ac768accd72df7df0 |

## 待機中

| ID | タイトル | 依存 |
| --- | --- | --- |
| T006 | 集計・応用系 + クラウド統合テスト itest.ps1(ping-cloud の後片付け改善含む) | T005 |

## 完了

| ID | タイトル | 結果 |
| --- | --- | --- |
| T004 | 書き込み系 + メタ命令の TDD 実装 | レビュー 2 ラウンドで OK(Round 1 must: 日本語シート名の自動クオート未対応 → Unicode 対応)。テスト 137 件パス。結合セル実機挙動・エコーバック計算値検証は T006 に申し送り |
| T003 | インタプリタ基盤と観察系命令の TDD 実装 | レビュー 2 ラウンドで OK(Round 1 must: 架空 API getCellProperties 依存 → 実在 API の上限付き走査に作り直し)。テスト 70 件パス。走査上限 300 の実機計測は T006 に申し送り |
| T001 | クラウドテスト実行の土台と疎通確認 | レビュー 1 ラウンドで OK。payload 往復含む完全疎通を実測確認。should 2 件(Invoke-Flow の古いコメント → T003 に、ping-cloud の SPO 後片付け → T006 に申し送り) |
| T002 | ローカルテスト環境(ExcelScript モック + node:test) | レビュー 1 ラウンドで OK。テスト 14 件パス。should 1 件(tests/README.md のコマンド記載)と nit 1 件(activeSheetName のリネーム追従)は T003 に申し送り |
