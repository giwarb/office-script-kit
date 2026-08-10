# タスク状況

最終更新: 2026-08-11

状態: 実装中 → レビュー中 → 完了(NG なら 差戻 → レビュー中 を繰り返す)

## 進行中

| ID | タイトル | 状態 | エージェント |
| --- | --- | --- | --- |

## 待機中

| ID | タイトル | 依存 |
| --- | --- | --- |

## 完了

| ID | タイトル | 結果 |
| --- | --- | --- |
| T008 | getSheetSchema 書式走査のオプトイン化と SPEC 追随 | レビュー 1 ラウンドで OK。detectInputCells オプトイン化で既定 6.0 秒(従来 36.3 秒)。実機 95 アサーション PASS。SPO に itest 残骸 2 件(次回実行の後片付けで削除見込み) |
| T010 | SKILL.md エージェントスキル・ベスプラ準拠 + .osts 同梱 | レビュー 2 ラウンドで OK(Round 1 must: 本文 5k トークン超過 → 52% 圧縮で 8,954 文字)。osts/meta-ops.osts 同梱 + osts-sync テスト。Copilot Studio 実機検証(payload の渡り方)は未実施の申し送り |
| T009 | SKILL.md(Copilot Studio 直接コネクタ前提の AI 利用ガイド)+ deploy-osts.ps1 | レビュー 2 ラウンドで OK(Round 1 must: SKILL.md への未検証注記欠落)。meta-ops.osts を SPO に配置済み(再デプロイでも scriptId 不変を実測)。SKILL.md は T010 で全面改訂 |
| T007 | クラウド統合テスト itest.ps1 | レビュー 1 ラウンドで OK。実テナントで 57 op・91 アサーション全 PASS(レビュアーも再実行で確認)。実機特有の不具合 6 件を発見・対処(src 実バグ 2 件修正含む) |
| T006 | 集計・応用系(E 群)の TDD 実装 | レビュー 2 ラウンドで OK(Round 1 must: フィルタ値のワイルドカード未エスケープ)。テスト 292 件パス。v0.1 カタログ(A〜F 群)完成 |
| T005 | 構造系 + 整形系 + getLayoutMap / captureRangeImage | レビュー 2 ラウンドで OK(Round 1 must: モックの行列シフトの条件付き書式未追従・結合領域縮小漏れ)。テスト 242 件パス。dryRun 時は confirm 不要に整理。freezePanes 合成規則・captureRangeImage 実機検証は T007 に申し送り |
| T004 | 書き込み系 + メタ命令の TDD 実装 | レビュー 2 ラウンドで OK(Round 1 must: 日本語シート名の自動クオート未対応 → Unicode 対応)。テスト 137 件パス。結合セル実機挙動・エコーバック計算値検証は T006 に申し送り |
| T003 | インタプリタ基盤と観察系命令の TDD 実装 | レビュー 2 ラウンドで OK(Round 1 must: 架空 API getCellProperties 依存 → 実在 API の上限付き走査に作り直し)。テスト 70 件パス。走査上限 300 の実機計測は T006 に申し送り |
| T001 | クラウドテスト実行の土台と疎通確認 | レビュー 1 ラウンドで OK。payload 往復含む完全疎通を実測確認。should 2 件(Invoke-Flow の古いコメント → T003 に、ping-cloud の SPO 後片付け → T006 に申し送り) |
| T002 | ローカルテスト環境(ExcelScript モック + node:test) | レビュー 1 ラウンドで OK。テスト 14 件パス。should 1 件(tests/README.md のコマンド記載)と nit 1 件(activeSheetName のリネーム追従)は T003 に申し送り |
