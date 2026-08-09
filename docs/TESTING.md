# テスト

このリポジトリには 2 段階のテストがあります。

1. **ローカル単体テスト**: `node:test` + 自作 ExcelScript モック上で `src/meta-ops.ts` を検証する
   (整備は別タスクで進行中。詳細は `tests/README.md` を参照)
2. **クラウド統合テスト(疎通確認)**: 本物の SharePoint Online + Power Automate + Office Scripts
   の経路を実際に通す。レートが低く実行も遅いため、開発中の主なテストはローカル単体テストで行い、
   クラウド統合テストは経路自体の確認・最終検証に使う

## 前提

- `docs/M365-SETUP.md` の手順で M365 側の構成が完了していること
- `office-script-kit.settings.sample.json` をコピーした `office-script-kit.settings.json` に
  実値が設定されていること

## クラウド統合テスト(疎通確認)の実行手順

```powershell
tools\ping-cloud.ps1
```

初回実行時は Graph への対話サインインが必要です。埋め込みウィンドウ(Windows Forms の
WebBrowser コントロール)が表示されるので、対象テナントのアカウントでサインインしてください
(既定タイムアウト 300 秒)。成功するとトークンが `graph-token-cache.json`(gitignore 済)に
DPAPI 保護で保存され、2 回目以降はリフレッシュトークンによる自動更新のみでウィンドウは
表示されません。

`ping-cloud.ps1` は以下を順に行います。

1. hello-world の `.osts` と Excel Online で開ける最小構成の `.xlsx` をローカル一時フォルダ
   (`%TEMP%\osk-ping-cloud-<日時>`)に生成する
2. Graph でアクセストークンを取得し、SPO のサイト ID / Documents ライブラリの drive ID を解決する
3. 生成した2ファイルを Documents ライブラリの `office-script-kit/` フォルダへアップロードする
4. `office-script-kit.settings.json` の `TestFlowEndpoint` へ JSON を POST し、フロー経由で
   hello-world スクリプトを実行、戻り値(echo した JSON)をコンソールに表示する

成功するとコンソール末尾に `疎通成功(payload の受け渡しを含めて確認できました)。` が表示され、
`payload` に送信した内容がスクリプトの応答(`receivedPayload` / `echo`)に正しく反映されている
ことまで確認できます(2026-08-10、下記「RunScriptProdV2 パラメータの受け渡し形式」参照)。
ローカル一時ファイルは既定で実行後に削除されます(`-KeepLocalFiles` で保持可能、`-ResetToken`
でトークンキャッシュを破棄して再サインイン可能)。

### 個別ツール(単体で使う場合)

| スクリプト | 役割 |
| --- | --- |
| `tools\lib\GraphAuth.ps1` | dot-source 用ライブラリ。`Get-OskSettings` / `Get-GraphAccessToken -ResetToken` |
| `tools\Get-SpoContext.ps1` | サイト ID・Documents ライブラリの drive ID を解決して返す |
| `tools\Publish-SpoFile.ps1` | ローカルファイルを SPO の指定フォルダへ PUT アップロードし drive item ID を返す |
| `tools\Invoke-Flow.ps1` | `TestFlowEndpoint` へ JSON を POST し、ステータスコード・応答本文を返す |

## RunScriptProdV2 パラメータの受け渡し形式(実験結果・2026-08-10 全確定)

実際にユーザのテナントでサインインし、`tools\ping-cloud.ps1` および補助スクリプトで多数の
バリエーションを切り分けた。3 段階の問題が見つかり、**すべて解決済み**。`payload` の受け渡しを
含めた完全な疎通(送信した内容がスクリプトの応答に正しく反映されること)を実測で確認している。

### 確定した事実

1. **`scriptId` は drive item ID をそのまま渡す**。
   `docs/SPEC.md` に記載していた `ms-officescript://sharepoint_itemlink/<itemId>` 形式
   (生・URL エンコード済みのいずれも)は **`"Script identifier format was invalid."`** で
   拒否される。`scriptId` に `.osts` の drive item ID 文字列だけを設定すると通る。
   `tools\ping-cloud.ps1` はこの形式を使用(`$scriptUpload.ItemId` をそのまま渡す)。
2. **【解決済み】`parameterJson` を空文字列以外にすると 415 で失敗する問題**。
   当初、`.osts` の scriptId・file・drive・source を正しく設定していても、`parameterJson` に
   何かしら値を入れると RunScriptProdV2 が次のエラーで失敗していた:
   ```
   {"statusCode":415, ..., "body":{"Message":"The request entity's media type 'text/plain' is not supported for this resource. ..."}}
   ```
   原因はフロー側の `RunScriptProdV2` アクションの `ScriptParameters` 入力が
   `triggerBody()?['parameterJson']`(文字列をそのまま)になっており、JSON への変換が
   行われていなかったことだった。**ユーザが `@json(coalesce(triggerBody()?['parameterJson'],
   '{}'))` に修正**し、以降 415 は再現しなくなった。この修正に伴い、`parameterJson` は
   **必ず有効な JSON 文字列**でなければならなくなった(`coalesce` は `null` にしかフォール
   バックせず、空文字列 `''` は `json('')` の失敗を招くため不可)。`tools\Invoke-Flow.ps1` は
   空/空白の `ParameterJson` を自動的に `'{}'` に正規化するよう対応済み。
3. **【解決済み】`.osts` の `parameterInfo` に `originalParameterOrder` が必須**。
   415 の解決後も、`parameterJson` に `{"payload":"<JSON文字列>"}` を渡すとスクリプトは
   HTTP 200 で実行されるが、スクリプト内の `payload` 引数の値が常に `undefined` になる問題が
   残っていた(キー名を `payload`/`value`/`Payload` に変えても、構造をオブジェクト/配列に
   変えても、`parameterInfo` の `type` をフラット/ネストに変えても再現)。
   実運用で引数付き呼び出しの実績がある GitHub 公開スクリプト(`wyattdave/Power-Platform` の
   `Sort Array.osts` / `Regex.osts`)の実物と比較した結果、**`.osts` の `parameterInfo` は
   `parameters`/`type` の素朴な形式ではなく、以下の構造が正しい**ことが判明した:
   ```jsonc
   // parameterInfo(この内容自体を stringify して .osts の parameterInfo フィールドに入れる)
   {
     "originalParameterOrder": [{"name":"payload","index":0}],
     "parameterSchema": {
       "type": "object",
       "required": ["payload"],
       "properties": { "payload": { "type": "string" } }
     },
     "returnSchema": {
       "type": "object",
       "properties": { "result": { "type": "string" } }
     }
   }
   ```
   **`originalParameterOrder`**(`workbook` を除く引数を 0 始まりの `index` 付きで列挙)が
   欠けていたのが、named パラメータバインドが効かなかった直接の原因だった。これを追加した
   `.osts` で再テストしたところ、`payload` に送信した JSON がスクリプトの `receivedPayload` /
   `echo` に正しく反映されることを確認した(下記「`.osts` のフィールド構成」参照)。
   また `.osts` 全体の `version` も `"0.3.0"`(未確認の推測値)ではなく **`"0.2.0"`** が実績の
   ある値だったため、これに合わせた。

### 切り分けにより除外できた仮説

調査中に浮上した以下の仮説は、実測により**否定**された。記録として残す。

- **仮説「`parameterJson` を JSON 文字列でなく JSON オブジェクトとして送るべき」**:
  トリガー本文の `parameterJson` キーに JSON オブジェクト(例 `{"payload": "..."}`)を直接
  設定して送ったところ、フローの HTTP トリガー自体が次のエラーで即座に拒否した:
  ```
  {"error":{"code":"TriggerInputSchemaMismatch","message":"...Invalid type. Expected String but got Object..."}}
  ```
  → トリガーの入力スキーマは `parameterJson` を **文字列型**と定義しているため、クライアント側
  から JSON オブジェクトとして送ることはできない。この仮説は成立しない。
- **仮説「`.osts` アップロード時の Content-Type(text/plain)が原因」**:
  Graph 経由で `.osts` を PUT する際の Content-Type(`application/octet-stream` /
  `application/json` を明示的に試行)に関わらず、SharePoint は未知の拡張子として常に
  `mimeType: application/octet-stream` を返した(サーバー側が拡張子で判定しクライアントの
  Content-Type ヘッダを無視するため、アップロード側からは制御できない)。しかし **同一の
  `.osts`(同じ mimeType)で `parameterJson` を空にした場合は成功する**ため、`.osts` の
  Content-Type は 415 の原因ではないと判断できる(なお 415 自体は上記の通り解決済み)。
- **仮説「フローの `RunScriptProdV2` アクションに `payload` 専用の入力欄がある」**:
  `.osts` の `parameterInfo` に `originalParameterOrder` を追加した時点で解決したため、
  フロー側の追加修正は不要だった。フローの `ScriptParameters` 入力(`@json(coalesce(
  triggerBody()?['parameterJson'], '{}'))`)はそのままで問題ない。

`tools\ping-cloud.ps1` は `payload` に一意なマーカー文字列(実行時刻の ISO 8601 タイムスタンプ)
を含めて送信し、応答にそのマーカーが実際に含まれているかで真の成功/失敗を厳密に判定する
(単に HTTP 200 や `workbookName` の有無だけで判定すると、`payload` 未バインドのケースを
誤って「成功」と判定してしまうため)。2026-08-10 の最終実行では、このマーカーが正しく応答に
含まれることを確認し、`疎通成功(payload の受け渡しを含めて確認できました)。` が表示された。

### `.osts` のフィールド構成(確定・採用した形)

```jsonc
// .osts 本体(JSON)
{
  "version": "0.2.0",
  "body": "function main(workbook: ExcelScript.Workbook, payload: string): string { ... }",
  "description": "",
  "parameterInfo": "<上記 parameterInfo を JSON.stringify したもの>",
  "apiInfo": "{\"variant\":\"synchronous\",\"variantVersion\":2}"
}
```

生成ロジックは `tools\ping-cloud.ps1` の `New-OskHelloWorldOstsContent` を参照。`parameterJson`
(トリガー本文のキー)は `main(workbook, payload: string)` の `payload` に対応させるため、
`{"payload": "<ペイロードを JSON 文字列化したもの>"}` という形の JSON 文字列を渡す。

## レート制限

Excel Online (Business) の「スクリプトの実行」アクションは **10 秒に 3 回まで**のレート制限が
あります。`tools\Invoke-Flow.ps1` は 429 応答時のみ `Retry-After` ヘッダ(無ければ既定 4 秒)を
見て軽くリトライしますが(既定最大 3 試行)、連続してツールを実行する場合は手動でも間隔を
空けてください。

## トラブルシューティング

- **`設定ファイルが見つかりません` エラー**: `office-script-kit.settings.sample.json` を
  `office-script-kit.settings.json` にコピーして値を設定してください
- **サインインウィンドウがタイムアウトする**: `tools\ping-cloud.ps1 -ResetToken` で再実行し、
  表示されたウィンドウで速やかにサインインしてください。ウィンドウが他のウィンドウの裏に
  隠れていないか確認してください
- **`リフレッシュトークンでの更新に失敗しました`**: リフレッシュトークンが失効(90日以上未使用、
  パスワード変更、管理者による失効等)している可能性があります。`-ResetToken` で再サインイン
  してください
- **フロー呼び出しが 4xx/5xx を返す**: `tools\Invoke-Flow.ps1` の戻り値(`RawBody`)にフロー
  からの応答本文がそのまま入っているので、その内容を確認してください
