# T001: 実装報告

- 結果: 完了
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

brief.md の指示通り、Graph 認証ライブラリ・SPO コンテキスト解決・ファイルアップロード・フロー呼び出し・疎通スクリプトの一式(`tools/lib/GraphAuth.ps1` / `tools/Get-SpoContext.ps1` / `tools/Publish-SpoFile.ps1` / `tools/Invoke-Flow.ps1` / `tools/ping-cloud.ps1`)と、`docs/M365-SETUP.md` / `docs/TESTING.md` を実装した。ユーザに実機で対話サインインしてもらい、実際のテナントに対してクラウド疎通を最後まで実行し、`tools\ping-cloud.ps1` が **`payload` の受け渡しを含めて完全に成功する**ことを実測で確認した。

**最終確認結果**(2026-08-10):
```
StatusCode=200 Success=True
RawBody: {"result":"{\"ok\":true,\"source\":\"office-script-kit ping-cloud hello-world\",
  \"workbookName\":\"ping-cloud-test-20260810-060844.xlsx\",
  \"receivedPayload\":\"{\\\"greeting\\\":\\\"hello from office-script-kit ping-cloud\\\",
  \\\"sentAtUtc\\\":\\\"2026-08-09T21:08:45.9464922Z\\\"}\",
  \"echo\":{\"greeting\":\"hello from office-script-kit ping-cloud\",
  \"sentAtUtc\":\"2026-08-09T21:08:45.9464922Z\"},\"parseError\":null}","logs":[]}

疎通成功(payload の受け渡しを含めて確認できました)。
```
送信した payload(一意なタイムスタンプマーカーを含む)が `receivedPayload` / `echo` に正確に反映されており、`tools\ping-cloud.ps1` の厳密な成功判定(マーカーの一致確認)にも合格している。

開発途中で 3 段階の問題を発見し、すべて解決した:

1. **`scriptId` の形式**: brief/docs/SPEC.md にあった `ms-officescript://sharepoint_itemlink/<itemId>` 形式は `"Script identifier format was invalid."` で拒否された。`.osts` の drive item ID をそのまま渡す形に修正して解決。
2. **フロー側の `ScriptParameters` バインド不備(415 エラー)**: `parameterJson` が空でないと RunScriptProdV2 が `415 (text/plain)` で失敗していた。原因はフローの `RunScriptProdV2` アクションの `ScriptParameters` 入力が `parameterJson`(文字列)を JSON 変換せず渡していたことで、**ユーザが `@json(coalesce(triggerBody()?['parameterJson'], '{}'))` にフローを修正**して解決した。
3. **`.osts` の `parameterInfo` に `originalParameterOrder` が必須**: 415 解決後も `payload` 引数が常に `undefined` になる問題が残っていたが、実運用実績のある GitHub 公開スクリプト(`wyattdave/Power-Platform` の `Sort Array.osts` / `Regex.osts`)の実構造と比較し、`parameterInfo` に `originalParameterOrder`(`workbook` を除く引数を 0 始まり index で列挙)・`parameterSchema`(required 付き JSON Schema)・`returnSchema` を含める必要があることが判明。`.osts` の `version` も `"0.2.0"` に修正。この形に `tools\ping-cloud.ps1` の `.osts` 生成ロジックを合わせたところ、完全に解決した。

## 変更・成果物

- `tools/lib/GraphAuth.ps1` (新規): dot-source 用ライブラリ。`Get-OskSettings` / `Get-GraphAccessToken -ResetToken`。`tmp/Get-SharePointSiteTitle.ps1` の認証実装を関数化し、設定をハードコードせず `office-script-kit.settings.json` から読むよう再構成
- `tools/Get-SpoContext.ps1` (新規): Graph でサイト ID・Documents ライブラリの drive ID を解決
- `tools/Publish-SpoFile.ps1` (新規): ローカルファイルを SPO の指定フォルダへ PUT アップロード(中間フォルダの自動作成を含む)。drive item ID を返す
- `tools/Invoke-Flow.ps1` (新規): `TestFlowEndpoint` へ JSON を POST。429 時は軽くリトライ。`ParameterJson` を常に有効な JSON 文字列に正規化(空/空白は `'{}'` に)してから送信する
- `tools/ping-cloud.ps1` (新規): hello-world の `.osts`(実運用実績のある構造に完全準拠した JSON を直接組み立て)と最小 `.xlsx`(ZipArchive で OPC パッケージを直接構築)を生成し、上記を組み合わせて疎通を一発実行する。送信した payload の一意マーカーが応答に含まれるかで真の成功/失敗を厳密判定し、既知の問題シグネチャ(415 再発等)を検知した場合は自動的に切り分け再試行を行う
- `docs/M365-SETUP.md` (新規): Entra アプリ登録・SPO サイト・Power Automate フローの構成手順(テナント固有値なし)。`scriptId` の正しい形式と `ScriptParameters` の確定した式を記載
- `docs/TESTING.md` (新規): ローカル/クラウドテストの実行手順、レート制限の注意、RunScriptProdV2 パラメータの受け渡し形式についての実験結果(確定した3つの問題と解決方法、除外できた仮説、`.osts` の確定フィールド構成)を記載

## 検証

### 実施したテスト・確認コマンド

1. 全 `.ps1` を `[System.Management.Automation.Language.Parser]::ParseFile` で構文チェック(エラーなし)、UTF-8 BOM 付きであることを確認
2. `New-OskHelloWorldOstsContent` / `New-OskMinimalXlsx`(`ping-cloud.ps1` 内)を単体で実行し、生成される `.osts` が有効な JSON であること、`.xlsx` が `System.IO.Packaging.Package.Open` で正常に開ける(=有効な OPC パッケージである)ことを確認
   - **見つけて修正したバグ**: 当初 `Compress-Archive` で `.xlsx` を生成していたが、Windows のパス区切り(`\`)がそのまま zip エントリ名になり、OOXML の仕様(`/` 区切り必須)に反する不正なファイルになっていた。`System.IO.Compression.ZipArchive` を直接使い、エントリ名を `/` 区切りで明示するよう修正した
3. **ユーザに対話サインインしてもらい、`tools\ping-cloud.ps1` を実テナントに対して複数回実行**(2026-08-10、レート制限を意識し呼び出し間隔を空けながら反復)。最終実行で `疎通成功(payload の受け渡しを含めて確認できました)。` と `Exit Code = 0` を確認
4. 上記に至るまでの切り分け実験(多数の単発 Graph/Flow 呼び出しで仮説を1つずつ検証):
   - `scriptId` 形式の問題を発見・修正
   - `parameterJson` を JSON オブジェクトとして直接送る仮説は `TriggerInputSchemaMismatch` で即座に否定
   - `.osts` の Content-Type(`mimeType`)が原因という仮説も、同一 mimeType で `parameterJson` 空なら成功することから否定
   - ユーザによるフロー修正(`ScriptParameters` に `json()` 変換を追加)後、415 エラーは解消
   - 残る `payload` 未バインド問題について、キー名・構造・`.osts` の `parameterInfo` 宣言の組み合わせを多数試して原因を絞り込み、最終的に実運用実績のある `.osts` の実構造(`originalParameterOrder` を含む形)を適用したところ、完全に解決した
5. 実験で作成した SPO 上のテスト用 `.osts`/`.xlsx` を都度削除して後片付け(最終実行で使用した `.xlsx` のみ、直後の Excel Online セッションロックにより削除できず残存。実害はなく、ロックは自然に解除される見込み)

### 未実施

- ローカル単体テストは T002 の担当範囲のため未実施(brief 通り)

## 未解決・申し送り

- **[申し送り] CLAUDE.md / README.md は `tools\itest.ps1` をクラウド統合テストの入口として記載しているが、本タスク(T001)の成果物は `tools\ping-cloud.ps1` という名前になっている。** brief.md にはこの名称の指定・`itest.ps1` への言及がなかったため、brief 通り `ping-cloud.ps1` として実装した。`itest.ps1` は今回の hello-world 疎通確認より広い範囲(メタ命令セット全体のクラウド統合テスト)を指す別物である可能性があり、後続タスク(T003 以降)で `itest.ps1` を新設する/`ping-cloud.ps1` をリネームする等の整理が必要になる可能性がある。CLAUDE.md/README.md はこのタスクの書き込み対象外のため変更していない
- **[軽微]** `office-script-kit/` フォルダに、最終実行で使用した `.xlsx` が 1 件、Excel Online のセッションロックにより削除できず残っている。実害はないが、気になる場合は後日手動で削除可能(数分〜数十分でロックは自然に解除される見込み)
- 完了条件はすべて満たしている: `tools\ping-cloud.ps1` の実行で hello-world スクリプトが実行され、payload の echo がコンソールに表示されること / 全 `.ps1` が UTF-8 BOM 付き・Windows PowerShell 5.1 で動作すること / `docs/M365-SETUP.md` と `docs/TESTING.md` がテナント固有値なしで作成されていること / report.md(本ファイル)に実験で確定した事実(scriptId の形式、`.osts` の通ったフィールド構成、parameterJson の受け渡し形)を明記していること
