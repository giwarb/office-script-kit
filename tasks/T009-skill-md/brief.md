# T009: SKILL.md(AI 利用ガイド)と .osts デプロイツール — Copilot Studio 直接コネクタ呼び出し前提

- 関連タスク: T001(接続形式の確定事実)、T007(実機検証済みの全命令)

## 目的

このメタ命令セットを **AI エージェントに使わせるための利用ガイド(SKILL.md)** を作る。想定ホストは **Microsoft Copilot Studio** のエージェントで、ツールとして**標準コネクタ Excel Online (Business) の「SharePoint ライブラリからスクリプトを実行する」(RunScriptProdV2)を直接呼ぶ**構成(Power Automate フロー経由は開発時のテスト経路であり、本番の想定ではない)。

この構成では:
- **固定値(ツール設定時に作成者が固定)**: `scriptSource` / `scriptDrive` / `scriptId`(= SPO に配置した meta-ops.osts への参照)。ブック側の `source` / `drive`(サイト・ライブラリ)も通常は固定
- **可変(AI が実行時に埋める)**: `file`(対象 Excel ブックへの参照)と `ScriptParameters.payload`(命令列 JSON の文字列)

## やること

1. **`tools/deploy-osts.ps1`(新規)**: `src/meta-ops.ts` を本番用 `meta-ops.osts` にパッケージして SPO の固定パス(既定: `office-script-kit/meta-ops.osts`。パラメータで変更可)へアップロードし、**drive item ID(= Copilot Studio に設定する固定 scriptId)と drive ID を表示**する。.osts 生成ロジックは tools/itest.ps1 に実績があるので共通化 or 流用(itest.ps1 は触らない。T008 が並行編集中)。上書き更新(再デプロイ)でも item ID が変わらないことを確認して report に記録する(変わる場合はその旨を SKILL.md の運用注意に書く)
2. **`SKILL.md`(リポジトリルート、新規)**: AI エージェント(Copilot Studio)の instructions にそのまま貼れる/参照させることを想定した利用ガイド。構成の目安:
   - **What this is**: 1 リクエスト = ops 配列のバッチで Excel ブックを観察・操作するツールであること。リクエスト封筒とレスポンス封筒の形式(docs/SPEC.md の実物準拠。`parameterJson`/`payload` は JSON **文字列**である点を明確に)
   - **ツールの呼び方**: 可変パラメータは `file`(ブック参照)と `payload` のみ。ScriptParameters は `{ "payload": "<エンベロープ JSON 文字列>" }` になること
   - **命令カタログ**: docs/SPEC.md の A〜F 群の表を AI 向けに要約(op 名・必須/任意パラメータ・返却の要点。実装済みの実仕様に合わせる。sortRange の column は 1-based 数値 / sortTable・filterTable はヘッダ名、filterTable の operator 語彙、addChart の 4 種、`getSheetSchema` の `detectInputCells` オプトイン ※T008 が並行実装中の新仕様。既定 false で走査なし、true で書式ベース入力セル検出)
   - **運用プロトコル**(docs/SPEC.md「AI 側システムプロンプトの要点」+ 原則を実践形に): 不明な構造のブックは `getWorkbookInfo` → `getSheetSchema` → `sampleRows` の順で観察してから書く / 計算はハードコードせず数式で / 書き込みバッチの締めに `scanFormulaErrors` / 破壊的操作(delete 系・clearRange)は単独バッチ + 直前 `assert` + `confirm: true`(dryRun でのプレビューを推奨)/ `error.hint` を読んで自己修復(最大 N 回)/ 視覚把握のエスカレーション(getSheetSchema → getLayoutMap → captureRangeImage)
   - **制約・注意**: maxCellsPerRead と truncated の扱い、レート制限(Run script 10 秒 3 回・1 日 1600 回 → バッチにまとめる動機)、ペイロード上限、同一ブックへの並行書き込み禁止
   - **セットアップ(作成者向け節)**: `tools\deploy-osts.ps1` で .osts を配置 → 表示された ID を Copilot Studio のツール設定に固定値として設定 → 可変は file と payload、という手順。Copilot Studio 側 UI の細かい操作手順は書きすぎない(変わりやすいため要点のみ)
3. **`docs/M365-SETUP.md` に「Copilot Studio から直接呼ぶ構成」の節を追記**: 開発時(Power Automate フロー経由、ScriptParameters に json() 変換が必要)と本番想定(コネクタ直接呼び出し、ScriptParameters はツール定義でオブジェクトとして渡るため json() 相当は不要のはず)の違いを対比表で。**コネクタ直接呼び出しでの ScriptParameters の渡り方は実機未検証である旨を明記**(検証は Copilot Studio 側の環境が要るためスコープ外。SKILL.md にも注記)
4. SKILL.md は日本語で書く(リポジトリの他ドキュメントと同様)。ただし op 名・パラメータ名は実装どおり英語

## 対象・入力

- 読む: docs/SPEC.md(封筒・カタログ・原則・AI 側システムプロンプトの要点)、docs/M365-SETUP.md・docs/TESTING.md(接続形式の確定事実: scriptId は drive item ID、.osts の構造、レート制限)、tools/itest.ps1(.osts 生成の実装)、tasks/T008-perf-and-spec-cleanup/brief.md(並行タスクの getSheetSchema 新仕様)
- 書く: `SKILL.md`(ルート)、`tools/deploy-osts.ps1`、`docs/M365-SETUP.md`

## 完了条件

- `tools\deploy-osts.ps1` が実テナントで動作し、meta-ops.osts が SPO に配置され scriptId(item ID)が表示される(実行して確認)
- SKILL.md が「Copilot Studio のツール instructions として使える」自己完結した内容になっている(このリポジトリの他ファイルを読まなくても AI が命令セットを正しく使える)
- 命令カタログの記載が実装(src/meta-ops.ts)と一致している(パラメータ名・既定値・エラーコード)

## 制約・注意

- CLAUDE.md の制約に従う。コミットはしない。.ps1 は UTF-8 BOM・PS 5.1 互換。公開リポジトリなのでテナント固有値を書かない
- `src/` `tests/` `tools/itest.ps1` `docs/SPEC.md` `docs/TESTING.md` は並行タスク T008 の担当領域なので触らない
- report.md の Write が拒否されたら報告全文をテキスト返却
