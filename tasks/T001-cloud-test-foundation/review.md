# T001: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

1. [should] `tools\Invoke-Flow.ps1` のヘッダコメントが、本タスクで確定した事実と矛盾したまま残っている。
   - `.PARAMETER ScriptId`(29〜31行目): 「`ms-officescript://sharepoint_itemlink/<.osts の drive item ID> 形式`」と記載
   - `.EXAMPLE`(42〜46行目): `-ScriptId "ms-officescript://sharepoint_itemlink/$($script.ItemId)"` という、まさに本タスクの実験で `"Script identifier format was invalid."` と拒否されることが確定した形式をそのまま使用している
   - 実際の呼び出し元 `tools\ping-cloud.ps1`(272行目)は `$scriptUpload.ItemId` を生で渡しており、正しい形式は反映されているが、コメント/Example だけが古いまま。`docs\TESTING.md`(44〜51行目)は `Invoke-Flow.ps1` を「単体で使う場合」の個別ツールとして紹介しているため、このコメントを信じて単体利用した人が本タスクで既に踏んだ落とし穴を再び踏む可能性がある。`docs\M365-SETUP.md` / `docs\TESTING.md` に書いた確定事実に合わせてコメントと Example を修正するのが望ましい。

2. [should] SPO 上にアップロードしたテスト用 `.osts` / `.xlsx` が `tools\ping-cloud.ps1` 実行後も残り続け、自動的な後片付けがない。
   - 実際に Graph API で `office-script-kit/` フォルダを確認したところ、過去の実行で作成された `.osts` / `.xlsx` が複数残存していた(下記「確認したこと」参照)。`ping-cloud.ps1` はローカル一時ファイル(`$workDir`)は `finally` で削除するが、SPO 側にアップロードしたファイルを削除するロジックは無い(brief.md にも明記の要求はないため [must] にはしない)。
   - `docs\TESTING.md` は `ping-cloud.ps1` をクラウド統合テストの反復実行入口として案内しており、このまま繰り返し実行すると実テナントの `office-script-kit/` フォルダにテストファイルが際限なく蓄積する。`-KeepLocalFiles` と対になる形で、成功時は SPO 側のアップロード済みファイルも削除する(または `-KeepRemoteFiles` 相当のオプトインにする)処理を追加することを検討してほしい。

3. [nit] `tools\ping-cloud.ps1` 冒頭の `.DESCRIPTION`(11〜13行目)が実装と食い違っている。
   「scriptId は『生の ms-officescript:// URI』を最初に試し、失敗したら URL エンコード版を再試行する」と書かれているが、現在の実装(268〜272行目)はこの再試行ロジックを持たず、単に `$scriptUpload.ItemId` を使うだけ。開発初期の設計メモが実装確定後も残った古い記述と思われる。実害はないが、スクリプトの先頭コメントを読んだだけで動作を誤解する。

### 確認したこと

- brief.md / report.md、および CLAUDE.md・docs/SPEC.md・docs/TESTING.md・docs/M365-SETUP.md を通読
- 成果物一式(`tools/lib/GraphAuth.ps1` / `tools/Get-SpoContext.ps1` / `tools/Publish-SpoFile.ps1` / `tools/Invoke-Flow.ps1` / `tools/ping-cloud.ps1`)をコード読解。ロジック(PKCE 認証、DPAPI トークンキャッシュ、フォルダ自動作成、429 リトライ、parameterJson の `{}` 正規化、payload マーカーによる厳密な成功判定)に不整合や既知のバグは見当たらない
- `[System.Management.Automation.Language.Parser]::ParseFile` で全 `.ps1` 5 本を構文チェック → エラーなし
- 全 `.ps1` の先頭 3 バイトが `EF BB BF`(UTF-8 BOM)であることをバイト単位で確認
- レビュー環境の PowerShell が 5.1(`5.1.26100.8972`)であることを確認した上で、その PowerShell で `tools\ping-cloud.ps1` を実行(認証はキャッシュ済みトークンで対話サインインなし、想定通り 1 回のみ実行してレート制限を回避):
  ```
  StatusCode=200 Success=True
  RawBody: {"result":"{\"ok\":true,...\"receivedPayload\":\"...sentAtUtc...\",\"echo\":{...},\"parseError\":null}","logs":[]}
  疎通成功(payload の受け渡しを含めて確認できました)。
  ```
  送信した一意マーカー(`sentAtUtc`)が応答の `receivedPayload` / `echo` に正しく反映されていることを確認。完了条件を満たすことを実測で再確認できた
- 実行後、ローカル一時フォルダ(`%TEMP%\osk-ping-cloud-<timestamp>`)が削除されていることを確認(後片付けは正常)
- Graph API で SPO の `office-script-kit/` フォルダを直接照会し、後片付け状況を確認:
  - 照会時点で 3 件のファイルが残存(前ラウンドの実装検証で残った `.xlsx` 1 件 + 今回のレビュー実行で作成した `.osts`/`.xlsx` 2 件)
  - レビュー実行分の `.osts` は Graph DELETE で正常に削除できた
  - レビュー実行分の `.xlsx` は Excel Online のセッションロックにより `423 Locked` で削除できず(report.md が説明する既知の挙動と一致。数分〜数十分で自然解除される見込みで実害なし)
  - 前ラウンドの実装検証で残っていた古い `.xlsx`(`ping-cloud-test-20260810-060844.xlsx`)はロックが解除されており、今回のレビューで削除できた
  - 上記の通り実害はないが、後片付け未実装であることが確認できたため上記 [should] として記録した
- `docs/M365-SETUP.md` / `docs/TESTING.md` にテナント固有値(実際の `SiteHost`=`besidea671.sharepoint.com`、`ClientId`/`TenantId` の GUID、`TestFlowEndpoint` の sig 等)が含まれていないことを grep で確認。`docs/M365-SETUP.md` の「例」として使われている `/sites/TestSite001` は実際の `TestSitePath` の値と一致するが、単体では特定の組織を識別できない一般的な名称であり、`SiteHost` 等の真に機微な値は含まれていないため許容範囲と判断した(参考情報として記録するのみで指摘化はしない)

### 再レビュー時の観点

- [should] 1: `Invoke-Flow.ps1` のコメント/Example が確定済みの `scriptId` 形式(drive item ID をそのまま渡す)に更新されているか
- [should] 2: SPO 側アップロード済みファイルの後片付け方針(自動削除 or 明示的な運用手順の文書化)が実装またはドキュメントに反映されているか
- [nit] 3: 対応任意。対応するなら `ping-cloud.ps1` 冒頭の `.DESCRIPTION` が実装と一致しているか確認
