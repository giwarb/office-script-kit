# office-script-kit

AI レディな Excel メタ命令セット(Office Scripts インタプリタ)を開発するキット。AI が JSON の命令列(ops)を HTTP で送り、Power Automate 経由で SharePoint Online 上の Excel ブックに対して .ots(Office Scripts)が実行し、構造化された結果を返す。命令セットの仕様は docs/SPEC.md。

## 絶対制約(要約)

- 成果物の中核は Office Scripts 用 TypeScript **単一ファイル**(src/meta-ops.ts)。`function main(workbook: ExcelScript.Workbook, payload: string): string` 形式。`import`/`require` 不可、ExcelScript API のみ、`fetch`・DOM・Node API 不可
- Office Scripts の性能特性: セルアクセス毎の同期コストが高い。`getValues()` / `setValues()` の一括操作を厳守。ループ内の逐次セルアクセス禁止
- ローカル開発は Node 22 + TypeScript(devDependencies のみ)。テストは `node:test` + 自作 ExcelScript モック(tests/mock/)。それ以外の外部ライブラリは追加しない
- クラウドテストは Power Automate HTTP トリガー経由(tools/*.ps1)。SPO へのファイル配置は Graph API
- **公開リポジトリ**。テナント固有値(URL・ID・sig・トークン・エンドポイント)をコミットしない。実設定は office-script-kit.settings.json(gitignore 済)、書式は office-script-kit.settings.sample.json
- .ps1 は UTF-8 BOM 付きで保存し、Windows PowerShell 5.1 互換で書く
- クラウド(SPO)上のファイル削除は「自セッションで作成したファイル」か本リポジトリのテストツールの命名パターン(`itest-*` / `ping-cloud-test-*` 等)に合致するものに限る。**ツール実行が権限で拒否された操作を、スクリプトへのラップ等の別経路で再試行しない**(拒否は報告して停止する)

## 詳細ドキュメント(作業前に該当箇所を読むこと)

| 場面 | 参照先 |
| --- | --- |
| メタ命令セットの仕様(命令カタログ・封筒・エラーコード・設計原則) | docs/SPEC.md |
| テストの書き方・実行(ローカル単体 / クラウド統合)、疎通手順 | docs/TESTING.md |
| M365 側の構成(SPO サイト、Power Automate フロー、Graph アプリ) | docs/M365-SETUP.md |

テスト実行: ローカル単体 `npm test` / クラウド統合 `tools\itest.ps1`。

## 開発ワークフロー

開発タスクの依頼は task-resolver スキルで進める: tasks/ フォルダ(STATUS.md + T0xx フォルダの brief / report / review)で管理し、implementer / reviewer サブエージェントに委任する。メインセッションはオーケストレーションに専念する。**タスクがレビュー OK でクローズするたびに、メインセッションが `T0xx: <タイトル>` 形式でコミットする(タスク単位コミット。サブエージェントはコミットしない)。**

コード探索・広範囲の調査は標準の Explore サブエージェントに任せる。その際 model: sonnet(Sonnet 5)を明示的に指定すること。
