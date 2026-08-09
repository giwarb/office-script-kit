# T001: クラウドテスト実行の土台と疎通確認

- 関連タスク: なし

## 目的

このリポジトリの成果物は「AI が JSON 命令列を HTTP で送ると、Power Automate 経由で SPO 上の Excel ブックに対して Office Scripts(.osts)が実行される」仕組み(仕様: docs/SPEC.md)。その開発に先立ち、**ローカルから SPO へのファイル配置 → Power Automate フロー呼び出し → Office Scripts 実行 → 結果取得** の一連の経路を PowerShell ツール群として整備し、hello-world スクリプトで疎通を通す。

## やること

1. **Graph 認証ライブラリ** `tools/lib/GraphAuth.ps1`(dot-source 用)
   - `tmp/Get-SharePointSiteTitle.ps1` に動作実績のある実装(PKCE + 埋め込み WebBrowser サインイン + DPAPI トークンキャッシュ + リフレッシュ)があるので、これを関数ライブラリに再構成する
   - 設定はハードコードせず、リポジトリルートの `office-script-kit.settings.json` から読む(書式は `office-script-kit.settings.sample.json`。実ファイルは gitignore 済で存在する)
   - トークンキャッシュはリポジトリルートの `graph-token-cache.json`(gitignore 済)
   - 公開関数の目安: `Get-OskSettings` / `Get-GraphAccessToken`(必要なら `-ResetToken`)
2. **SPO コンテキスト解決** `tools/Get-SpoContext.ps1`
   - Graph でサイト ID・「ドキュメント」ライブラリの drive ID を解決して返す(サイト: settings の `SiteHost` + `TestSitePath`)
3. **ファイルアップロード** `tools/Publish-SpoFile.ps1`
   - ローカルファイルを Documents ライブラリの指定パス(既定 `office-script-kit/` フォルダ配下)へ PUT アップロードし、drive item ID を返す
4. **フロー呼び出し** `tools/Invoke-Flow.ps1`
   - settings の `TestFlowEndpoint` に JSON を POST する。トリガーが受け取るボディのキーは `source` / `drive` / `file` / `scriptSource` / `scriptDrive` / `scriptId` / `parameterJson`(フローはこれをそのまま Excel Online (Business) の RunScriptProdV2 アクションに渡し、スクリプトの戻り値を「応答」アクションで返す)
5. **疎通スクリプト** `tools/ping-cloud.ps1`(上記を組み合わせた一発実行)
   - hello-world の .osts(`main(workbook: ExcelScript.Workbook, payload: string): string` — payload の JSON をパースして echo + ブック名を返す程度)を生成して SPO にアップロード
   - テスト用の最小 .xlsx を用意して SPO にアップロード(生成方法は下記「技術情報」)
   - フローを呼び出し、スクリプトの戻り値が取得できたら疎通成功として結果を表示
6. **ドキュメント** `docs/M365-SETUP.md`(前提となる M365 側構成: Entra アプリ、SPO サイト、Power Automate フローのトリガー/アクション構成)と `docs/TESTING.md`(クラウド疎通の実行手順)。公開リポジトリなのでテナント固有値は書かない(settings 参照の形にする)

## 対象・入力

- 読む: CLAUDE.md、docs/SPEC.md(背景)、`tmp/Get-SharePointSiteTitle.ps1`(認証実装の流用元)、`office-script-kit.settings.json`(実設定値)
- 書く: `tools/`、`docs/M365-SETUP.md`、`docs/TESTING.md`

## 技術情報(事前調査済み)

- **RunScriptProdV2 のパラメータ形式**(Excel Online (Business) コネクタ公式ドキュメントより):
  - `source` / `scriptSource`: SharePoint サイト URL 文字列(例 `https://<host>/sites/<site>`)
  - `drive` / `scriptDrive`: ドキュメントライブラリ。ドライブ ID(Graph の `b!...`)を渡すのが確実
  - `file`: drive item ID、または Drive 起点の相対パス(例 `office-script-kit/test.xlsx`)のどちらも受け付けるとされる
  - `scriptId`: `ms-officescript://sharepoint_itemlink/<.osts の drive item ID>` 形式(URL エンコードが必要な可能性あり: `ms-officescript%3A%2F%2Fsharepoint_itemlink%2F<itemId>`)。どちらで通るかは疎通実験で確定させ、結果を docs/TESTING.md に記録すること
  - `ScriptParameters`: オブジェクト。今回のフローは `{ "ScriptParameters": { ...payload... } }` 相当として `parameterJson` を渡すので、スクリプト側 main の第 2 引数 `payload`(string)に対応するよう `{"payload": "<JSON文字列>"}` を `parameterJson` に入れる想定。これも実験で確定させる
- **.osts の内部構造**: JSON で概ね `{ "version": "0.3.0", "body": "<TypeScript コード>", "description": "...", "parameterInfo": "<stringified JSON: パラメータスキーマと関数シグネチャ>", "apiInfo": "<stringified JSON: {\"variant\":\"synchronous\",\"variantVersion\":2} 等>" }`。`parameterInfo` が payload 引数(string)を正しく宣言していないと ScriptParameters の受け渡しに失敗する可能性が高い。フィールドの正確な値は実験しながら詰める(エラーメッセージが手掛かりになる)
- **最小 .xlsx の生成**: .xlsx は zip なので、`[Content_Types].xml` / `_rels/.rels` / `xl/workbook.xml` / `xl/_rels/workbook.xml.rels` / `xl/worksheets/sheet1.xml` の 5 ファイルを PowerShell で書いて `Compress-Archive` → リネームで生成できる(Compress-Archive の既定圧縮で問題ない)。Excel Online で開ける最小構成にする
- **Power Automate フロー**(構成済み・変更不可): HTTP トリガー(エンドポイントは settings の `TestFlowEndpoint`、認証なし・sig 付き URL)→ RunScriptProdV2(トリガーボディの各キーをそのまま渡す)→ 応答。フロー側の実行履歴は見えない前提で、応答ボディとステータスコードから診断する
- Graph 呼び出しは `Invoke-RestMethod` + Bearer トークンで十分。Graph SDK 等は導入しない

## 完了条件

- `tools\ping-cloud.ps1` を実行すると、(初回はサインインウィンドウを経て).osts と .xlsx が SPO に配置され、フロー経由で hello-world スクリプトが実行され、スクリプトの戻り値(echo した JSON)がコンソールに表示される
- 全 .ps1 が UTF-8 BOM 付き・Windows PowerShell 5.1 で動作する
- docs/M365-SETUP.md / docs/TESTING.md が作成され、テナント固有値を含まない
- report.md に、実験で確定した事実(scriptId の正確な形式、.osts の通ったフィールド構成、parameterJson の受け渡し形)を明記する

## 制約・注意

- CLAUDE.md の制約に従う(公開リポジトリのためテナント固有値・sig・トークンをコミット対象ファイルに書かない。.ps1 は UTF-8 BOM 付き)
- コミットはしない(メインセッションが行う)
- **初回の Graph サインインは対話ウィンドウが出る**。ウィンドウが出たらユーザ(人間)の操作待ちになる。5 分でタイムアウトした場合や応答がない場合は、そこまでの成果を report.md に書いて「サインイン待ちで停止」と報告して終了してよい(次ラウンドで再開する)
- フロー呼び出しはレート制限あり(Run script は 10 秒に 3 回まで)。リトライは控えめに
- tmp/ は gitignore 済の実験場。参照はするが成果物は置かない
