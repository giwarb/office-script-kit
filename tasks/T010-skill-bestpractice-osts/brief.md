# T010: SKILL.md のエージェントスキル・ベスプラ準拠への全面改訂 + .osts のリポジトリ同梱

- 関連タスク: T009(SKILL.md 初版・deploy-osts.ps1。コミット済み)。T008(src/docs の一部を並行編集中 — 触ってよいファイルに注意)

## 目的

ユーザ要望による T009 成果物の作り直し:
1. SKILL.md を「生成 AI エージェント(Copilot Studio)が Excel を操作して目的を達成しやすくするためのエージェントスキル」としてベストプラクティスに準拠させる。**スキル説明(frontmatter)が必要。他ファイルへの参照なしで自己完結。ツールの使い方の説明が中心**
2. ビルド済みの **meta-ops.osts をリポジトリに同梱**し、「実運用では .osts を SPO に配置して使う」流れの使い方説明を整備する

## やること

### 1. SKILL.md 全面改訂(エージェントスキル形式)

**参考資料(必ず読むこと)**:
- Anthropic 公式の xlsx スキル(エージェントスキルの手本。構成・トーン・ワークフロー中心の書き方を参考に): `https://raw.githubusercontent.com/anthropics/skills/main/skills/xlsx/SKILL.md`
- エージェントスキルの仕様・テンプレート: `https://api.github.com/repos/anthropics/skills/contents/spec` と `.../contents/template` 配下(curl で取得して読む)
- ローカルの skill-creator スキル(書き方のベスプラ): `C:\Users\yoshi\.claude\plugins\marketplaces\claude-plugins-official\plugins\skill-creator\skills\skill-creator\SKILL.md`

**要件**:
- 冒頭に YAML frontmatter: `name`(例 excel-meta-ops)と `description`。description は「いつこのスキルを使うか」をエージェントが判定できるトリガー記述(Excel ブックの読み取り・分析・編集・整形・集計の依頼が来たら、等)を含める
- **自己完結**: docs/ や README への参照を書かない。このファイル 1 枚で命令セットを正しく使えること
- **ツールの使い方が中心**: ツール呼び出しの可変パラメータ(`file` = 対象ブック、`payload` = リクエスト封筒の JSON 文字列)、封筒の形式、レスポンスの読み方(results の id 対応・error.hint・summary)
- **ワークフロー中心の構成**(xlsx スキルの流儀): 「未知のブックを調べる」「表データを分析・集計する」「ブックに書き込む・数式を入れる」「帳票・不定形レイアウトを扱う」「レポート/グラフを作る」「構造を変更する(破壊的操作)」のような目的別セクションで、使うべき命令列の具体例(payload の JSON 例)を示す
- **原則の埋め込み**(docs/SPEC.md の「AI にとって使いやすいブック操作の原則」を SKILL.md 内に自己完結で転記・凝縮): 観察してから書く(getWorkbookInfo → getSheetSchema → sampleRows)/ 計算はハードコードせず数式で / 少数の数式を書いて preview を確認してから全体展開 / 書き込みバッチの締めは scanFormulaErrors / 破壊的操作は単独バッチ + assert + dryRun プレビュー + confirm / error.hint による自己修復(最大 3 回目安)/ 視覚把握のエスカレーション(getSheetSchema → getLayoutMap → captureRangeImage)
- **命令カタログ**: 全命令の簡潔なリファレンス(op 名・パラメータ・返却の要点・エラー)。実装(src/meta-ops.ts)と一致させること(T009 版 SKILL.md のカタログは実装と突き合わせ済みなので流用してよいが、T008 が getSheetSchema の detectInputCells 等を変更していないか最新の src を確認)
- ScriptParameters の渡り方が Copilot Studio 直接呼び出しで未検証である旨の注記(T009 Round 2 で入れたもの)は簡潔に維持(初回は getWorkbookInfo 1 件で疎通確認)
- 日本語で書く(op 名・パラメータ名は英語のまま)
- **作成者向けセットアップ手順は SKILL.md から削除**し、docs/M365-SETUP.md に移す(下記 3)

### 2. meta-ops.osts のリポジトリ同梱

- `tools/build-osts.ps1`(新規): `tools/lib/OstsBuilder.ps1` を使って `src/meta-ops.ts` → `osts/meta-ops.osts` を生成(コミット対象。dist/ は gitignore 済みなので使わない)
- `tools/deploy-osts.ps1` を「`osts/meta-ops.osts` があればそれをアップロード、無ければ生成してからアップロード」or「build-osts を内部呼び出し」の形に整理(挙動・表示は現状維持)
- **同期テスト**: `tests/osts-sync.test.ts`(新規 1 ファイルのみ。既存テストは触らない): `osts/meta-ops.osts` をパースし、`body` が `src/meta-ops.ts` の内容と一致すること、`parameterInfo`/`apiInfo` が期待構造であることを検証。src を変更して .osts を再生成し忘れると `npm test` が落ちる仕組み
- `osts/meta-ops.osts` を実際に生成して配置する(最新の src から。T008 の src 変更が入る場合はコミット直前の再生成が必要になる旨を report に明記)

### 3. docs/M365-SETUP.md の使い方説明整備

- T009 で SKILL.md に書いていた作成者向けセットアップをこちらへ移設・統合: (a) `osts/meta-ops.osts` を SPO に配置する 2 つの方法(`tools\deploy-osts.ps1` での自動配置 / リポジトリ同梱の .osts をブラウザで SPO ライブラリに手動アップロード)、(b) 手動アップロード時の scriptId(drive item ID)の取得方法、(c) Copilot Studio のツール設定(固定値と可変値の対応表)、(d) SKILL.md をエージェントの instructions として貼る運用
- README.md のリポジトリ構成表に `osts/` と `SKILL.md` を反映

## 対象・入力

- 読む: 上記参考資料、現行 SKILL.md、src/meta-ops.ts(最新)、docs/M365-SETUP.md、tools/deploy-osts.ps1・tools/lib/OstsBuilder.ps1
- 書く: `SKILL.md`、`osts/meta-ops.osts`、`tools/build-osts.ps1`、`tools/deploy-osts.ps1`、`tests/osts-sync.test.ts`(新規のみ)、`docs/M365-SETUP.md`、`README.md`

## 完了条件

- SKILL.md が frontmatter(name/description)を持ち、他ファイル参照なしで自己完結し、ワークフロー中心・使い方中心の構成になっている
- `osts/meta-ops.osts` がコミット対象として存在し、`npm test`(同期テスト含む)が全件成功
- `tools\build-osts.ps1` 実行で .osts が再生成でき、`tools\deploy-osts.ps1` の動作が維持されている(実テナント実行はメインセッションが行うので不要。ローカル生成までの確認でよい)
- docs/M365-SETUP.md に .osts 配置(自動/手動)と Copilot Studio 設定の説明が揃っている

## 制約・注意

- **T008 が並行編集中**: `src/`、`docs/SPEC.md`、`docs/TESTING.md`、`tools/itest.ps1`、既存の `tests/*.test.ts` は触らない(tests/ への追加は osts-sync.test.ts の 1 ファイルのみ)
- CLAUDE.md の制約に従う。.ps1 は UTF-8 BOM・PS 5.1 互換。公開リポジトリなのでテナント固有値を書かない。コミットはしない
- report.md の Write が拒否されたら報告全文をテキスト返却
