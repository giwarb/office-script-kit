# M365 セットアップ

このドキュメントは、`tools/` 配下のクラウド疎通ツール(`ping-cloud.ps1` 等)を動かすために必要な
M365 テナント側の構成手順をまとめたものです。**公開リポジトリのため、テナント固有の値(ID・URL・
sig・トークン)はここに書きません。** 実際の値は `office-script-kit.settings.json`(gitignore 済)
に設定してください。書式は `office-script-kit.settings.sample.json` を参照。

## 全体構成

```
ローカル PC (tools/*.ps1)
  │  Graph API (PKCE 対話サインイン)
  ▼
Entra ID アプリ登録 ── SharePoint Online サイト(Documents ライブラリ)
  │                                   ▲
  │  HTTP POST (source/drive/file/scriptSource/scriptDrive/scriptId/parameterJson)
  ▼                                   │
Power Automate フロー(HTTP トリガー) ─┘ Excel Online (Business): スクリプトの実行 (RunScriptProdV2)
  │
  ▼
応答アクション(スクリプトの戻り値をそのまま返す)
```

## 1. Entra ID アプリ登録

1. Entra 管理センター(または Azure Portal)でアプリを新規登録する
2. **サポートされているアカウントの種類**: このテナントのみ(シングルテナント)で問題ない
3. **リダイレクト URI**: プラットフォームは「モバイルとデスクトップアプリケーション」を選び、
   `https://login.microsoftonline.com/common/oauth2/nativeclient` を登録する
   (`office-script-kit.settings.json` の `RedirectUri` と一致させること)
4. 「詳細設定」→「パブリック クライアント フローを許可する」を **有効化**する
   (PKCE ベースの対話サインインで動くパブリッククライアントのため、クライアントシークレットは不要)
5. 「API のアクセス許可」→ Microsoft Graph → **委任されたアクセス許可**を追加する
   - `Sites.ReadWrite.All`(SPO のサイト情報・drive・ファイルの読み書き)
   - `offline_access`(リフレッシュトークンの発行。`tools/lib/GraphAuth.ps1` が使用)
   - 組織のポリシーにより管理者の同意が必要な場合は同意させる
6. 登録後の「アプリケーション (クライアント) ID」と「ディレクトリ (テナント) ID」を控え、
   `office-script-kit.settings.json` の `ClientId` / `TenantId` に設定する

## 2. SharePoint Online サイト

1. テスト専用の SPO サイト(チーム サイト等)を 1 つ用意する。本番データが入っているサイトは
   使わないこと(疎通確認ツールはファイルの作成・実行を伴う)
2. サイトの既定のドキュメントライブラリ(表示名は `Documents` または `ドキュメント`。テナントの
   既定言語による)をそのまま使う。追加のライブラリ作成は不要
3. アップロード先フォルダ `office-script-kit/` はツール(`tools\Publish-SpoFile.ps1`)が
   初回実行時に自動作成する。手動作成は不要
4. サイトのホスト名(例 `contoso.sharepoint.com`)とサイトパス(例 `/sites/TestSite001`)を
   それぞれ `office-script-kit.settings.json` の `SiteHost` / `TestSitePath` に設定する

## 3. Power Automate フロー

構成済みで変更不可の前提(brief 記載)。新規に作る場合の構成は以下の通り。

1. **トリガー**: 「要求時に HTTP 要求を受信する」(HTTP トリガー)
   - 要求本文の JSON スキーマは次のキーを持つオブジェクト(すべて文字列):
     `source`, `drive`, `file`, `scriptSource`, `scriptDrive`, `scriptId`, `parameterJson`
   - 認証は追加設定せず、生成されるトリガー URL の `sig` クエリパラメータに委ねる
2. **アクション**: Excel Online (Business) コネクタの「スクリプトの実行 (ビジネス)」
   (`RunScriptProdV2`)
   - `Source` = トリガー本文の `source`
   - `Drive` = トリガー本文の `drive`
   - `File` = トリガー本文の `file`
   - `Script Source` = トリガー本文の `scriptSource`
   - `Script Drive` = トリガー本文の `scriptDrive`
   - `Script` = トリガー本文の `scriptId`
     (**2026-08-10 実験で確定**: `scriptId` は `.osts` の drive item ID をそのまま渡す形が
     通る。`ms-officescript://sharepoint_itemlink/<itemId>` 形式は
     `"Script identifier format was invalid."` で拒否される。詳細は docs/TESTING.md 参照)
   - `ScriptParameters` に相当する入力へ `parameterJson` を渡す。**2026-08-10 確定**:
     `@json(coalesce(triggerBody()?['parameterJson'], '{}'))` で正しく機能する
     (`triggerBody()?['parameterJson']` を JSON 変換せず素通しすると、RunScriptProdV2 が
     `415 (The request entity's media type 'text/plain' is not supported)` で失敗する不具合が
     あったため、`json()` 変換を追加して解決した)。トリガー側のスキーマが `parameterJson` を
     文字列型と定義しているため、`coalesce` の既定値 `'{}'` を含め、クライアント側は常に
     **有効な JSON 文字列**(最低でも `'{}'`)を送る必要がある(空文字列は `json('')` が
     失敗するため不可。`tools\Invoke-Flow.ps1` はこれを自動的に正規化する)。この設定のまま
     `payload` を含む呼び出しも正しく動作することを確認済み(下記参照)。
   - `payload` 引数がスクリプトに渡らない問題(2026-08-10 に発見)は、**フロー側ではなく
     `.osts` の `parameterInfo` に `originalParameterOrder` が欠けていたことが原因**と判明し、
     解決済み。フロー自体の追加修正は不要だった。詳細な切り分け結果と `.osts` の正しい
     フィールド構成は docs/TESTING.md の「RunScriptProdV2 パラメータの受け渡し形式」を参照
3. **アクション**: 「応答」
   - ステータス コード: 200
   - 本文: 直前の RunScriptProdV2 アクションの出力(スクリプトの戻り値)をそのまま設定する
4. フロー保存後、トリガーの「HTTP POST の URL のコピー」で取得した呼び出し URL
   (`sig` を含む)を `office-script-kit.settings.json` の `TestFlowEndpoint` に設定する

## 4. 設定ファイルの用意

1. `office-script-kit.settings.sample.json` をコピーして `office-script-kit.settings.json` を作成する
   (リポジトリルート直下。gitignore 済でコミットされない)
2. 上記手順で取得した値を埋める:

   | キー | 値の出所 |
   | --- | --- |
   | `ClientId` | 手順1で登録した Entra アプリのクライアント ID |
   | `TenantId` | テナント ID |
   | `SiteHost` | SPO サイトのホスト名 |
   | `RedirectUri` | 手順1で登録したリダイレクト URI(通常は sample と同じ値) |
   | `TestSitePath` | SPO サイトのパス(例 `/sites/TestSite001`) |
   | `TestDocumentsLibraryUrl` | ドキュメントライブラリの相対 URL(参考情報。実際の解決は Graph で行う) |
   | `TestFlowEndpoint` | 手順3で取得したフロー呼び出し URL(sig 含む) |

## 5. 初回の対話サインイン

`tools\ping-cloud.ps1`(または `tools\lib\GraphAuth.ps1` の `Get-GraphAccessToken`)を初めて実行すると、
埋め込みの WebBrowser コントロールでサインイン画面が表示されます。対象テナントのアカウントで
サインインしてください(既定タイムアウト 300 秒)。

成功するとトークンがリポジトリルートの `graph-token-cache.json`(gitignore 済)に Windows DPAPI で
保護されて保存され、以降の実行ではリフレッシュトークンによる自動更新のみが行われます
(再度サインイン画面が出ることはありません)。

トークンをリセットして再サインインしたい場合は `-ResetToken` スイッチを付けて実行してください
(例: `tools\ping-cloud.ps1 -ResetToken`)。

## 6. Copilot Studio から直接呼ぶ構成(本番想定)

ここまでの 1〜5 は、開発時の疎通確認・クラウド統合テスト(`tools\ping-cloud.ps1` /
`tools\itest.ps1`)が使う **Power Automate フロー経由**の経路の構成手順だった。本番の
想定は異なり、**Microsoft Copilot Studio のエージェントが標準コネクタ Excel Online
(Business) の「スクリプトの実行(ビジネス)」(RunScriptProdV2)を直接呼ぶ**構成になる
(Power Automate フローを介さない)。AI エージェント向けの使い方は `SKILL.md`(リポジトリ
ルート)を参照。ここでは両構成の違いだけを整理する。

### 開発時(Power Automate フロー経由)と本番想定(コネクタ直接呼び出し)の対比

| 項目 | 開発時: Power Automate フロー経由 | 本番想定: Copilot Studio から直接呼び出し |
| --- | --- | --- |
| 呼び出し元 | `tools\*.ps1`(HTTP POST) | Copilot Studio エージェント(ツールとして直接) |
| 経路 | ローカル PC → HTTP トリガー付きフロー → RunScriptProdV2 | Copilot Studio → RunScriptProdV2(直接) |
| `scriptId` の形式 | drive item ID をそのまま(docs/TESTING.md で確定) | 同左のはず(コネクタは同じ RunScriptProdV2 アクション)だが Copilot Studio 経由での実機検証はしていない |
| `ScriptParameters` の渡し方 | トリガー本文は `parameterJson`(**文字列型**)で受け取り、フロー内で `@json(coalesce(triggerBody()?['parameterJson'], '{}'))` により明示的に JSON へ変換してから `RunScriptProdV2` の `ScriptParameters` に渡す必要があった(変換しないと 415 エラー) | Copilot Studio のツール定義は `.osts` の `parameterInfo`(`parameterSchema`)を見て `payload` をツールの入力パラメータとして直接公開する想定。コネクタ呼び出し自体がオブジェクトとして `ScriptParameters` を組み立てるため、フロー側でやっていたような明示的な `json()` 変換は**不要なはず**(Copilot Studio 側が UI 経由でオブジェクトを渡す) |
| 固定値 vs 可変値 | フロー定義内で `source`/`drive`/`scriptSource`/`scriptDrive`/`scriptId` を固定し、`file`/`parameterJson` を呼び出し側から渡す | ツール設定時に `scriptSource`/`scriptDrive`/`scriptId`(および通常はブック側の `source`/`drive` も)を固定値として設定し、AI が実行時に埋めるのは `file` と `payload` のみ(SKILL.md 2節参照) |
| レート制限 | 同じ(RunScriptProdV2 呼び出し自体の制限。10 秒 3 回・1 日 1600 回) | 同じ |
| 検証状況 | docs/TESTING.md「RunScriptProdV2 パラメータの受け渡し形式」で `payload` 往復まで含めて実機確認済み(2026-08-10) | **未検証。** Copilot Studio 側の環境構築・ツール登録が必要で、本タスク(T009)ではスコープ外とした。上記「`ScriptParameters` の渡り方」の行は Copilot Studio のツール定義の一般的な挙動からの推測であり、実機で確認していない点に注意 |

### `.osts` の配置

ビルド済みの本番用 `.osts` は `osts/meta-ops.osts` としてリポジトリに同梱されている
(`src/meta-ops.ts` から生成したもの。生成ロジックは `tools\itest.ps1` の `.osts` 生成
(`parameterInfo` に `originalParameterOrder` を含む実機確定形式。docs/TESTING.md 参照)と
同じものを `tools\lib\OstsBuilder.ps1` に切り出して再利用している)。`src/meta-ops.ts` を
更新したときは、コミット前に `tools\build-osts.ps1` を実行して `osts/meta-ops.osts` を
再生成すること(`tests\osts-sync.test.ts` が両者の不一致を `npm test` で検出する)。

SPO への配置方法は 2 通りある。

**方法A: `tools\deploy-osts.ps1` による自動配置(推奨)**

```powershell
tools\deploy-osts.ps1
```

内部で `tools\build-osts.ps1` を呼んで `osts/meta-ops.osts` を最新化したうえで、Graph 認証
(トークンキャッシュ済みが前提。無ければ対話サインイン)を行い、SPO の固定パス(既定
`office-script-kit/meta-ops.osts`)へアップロードする。実行すると Copilot Studio のツール
設定にそのまま使える `scriptSource`(サイト URL)・`scriptDrive`(drive ID)・`scriptId`
(drive item ID)が表示される。

**方法B: リポジトリ同梱の `.osts` をブラウザで手動アップロード**

自動化ツールを使わずに配置したい場合(例: Graph アプリ登録前の暫定確認、CI を通さない
手作業運用)は、リポジトリの `osts/meta-ops.osts` をそのまま SPO の対象ドキュメント
ライブラリ(既定なら `office-script-kit/` フォルダ配下)へブラウザからドラッグ&ドロップ
またはアップロードすればよい。ファイル名・配置場所は方法Aの既定(`office-script-kit/
meta-ops.osts`)に揃えておくと、後述の scriptId 取得手順や再デプロイ時の運用と整合する。

手動アップロード時は `scriptId`(drive item ID)を別途取得する必要がある(下記(b)参照)。

**(b) 手動アップロード時の `scriptId`(drive item ID)の取得方法**

手動アップロードは Graph の drive item ID をその場で表示してくれないため、Graph API を
直接叩いて取得する。認証・サイト解決は既存ツールを流用できる:

```powershell
. .\tools\lib\GraphAuth.ps1
$accessToken = Get-GraphAccessToken
$ctx = .\tools\Get-SpoContext.ps1 -AccessToken $accessToken

$headers = @{ Authorization = "Bearer $($ctx.AccessToken)"; Accept = 'application/json' }
$item = Invoke-RestMethod -Method Get -Headers $headers `
  -Uri "https://graph.microsoft.com/v1.0/drives/$($ctx.DriveId)/root:/office-script-kit/meta-ops.osts"

$item.id       # これが scriptId(drive item ID)
$ctx.SiteUrl   # scriptSource
$ctx.DriveId   # scriptDrive
```

(フォルダ名・ファイル名を既定から変えた場合は URL の `office-script-kit/meta-ops.osts` を
実際のパスに置き換える。)

**再デプロイ時の `scriptId` の安定性(2026-08-10 実機確認済み)**: 同一パス
(`office-script-kit/meta-ops.osts`)への上書きアップロード(方法A の再実行、または方法B の
手動再アップロード)では、**drive item ID(scriptId)は変わらない**ことを実測で確認した
(1回目 `itemId=01FAYADNYWWWYDZYRCVRFJYGESX76UUIGC` に対し、2回目の再デプロイでも
同一の item ID)。したがって Copilot Studio 側に一度設定した `scriptId` は、`.osts` を
更新するたびに設定し直す必要はない。ただし SPO 上でファイルを**削除してから再作成**した
場合は新しい item ID が発行されるため、`.osts` の更新は必ず同じパスへの上書きで行い、
削除→再作成はしないこと。

### (c) Copilot Studio のツール設定(固定値と可変値の対応表)

Copilot Studio のエージェントにツール(標準コネクタ Excel Online (Business) の「スクリプトの
実行(ビジネス)」)を追加し、以下のように設定する。

| 入力パラメータ | 設定値 | 固定/可変 |
| --- | --- | --- |
| `Script Source` | 上記手順で得た `scriptSource`(SPO サイト URL) | 固定値 |
| `Script Drive` | 上記手順で得た `scriptDrive`(drive ID) | 固定値 |
| `Script` | 上記手順で得た `scriptId`(drive item ID) | 固定値 |
| `Source` | 対象ブックが同じサイトにあるなら `scriptSource` と同じ値 | 固定値(運用がブック1つ固定なら) |
| `Drive` | 対象ブックが同じライブラリにあるなら `scriptDrive` と同じ値 | 固定値(運用がブック1つ固定なら) |
| `File` | 操作対象の Excel ブック | **可変**(エージェントが呼び出し時に解決) |
| `payload`(`ScriptParameters`) | エンベロープ JSON を文字列化したもの | **可変**(エージェントが呼び出し時に組み立てる) |

**可変にするのは `File` と `payload` の2つだけ。** UI の細かい操作手順は Copilot Studio 側の
変更が早いためここでは扱わない。

### (d) SKILL.md をエージェントの instructions として貼る

エージェントの instructions(システムプロンプト相当)には、リポジトリルートの `SKILL.md` の
内容をそのまま設定する。`SKILL.md` は他ファイルへの参照なしで自己完結しており、命令セット
(ops)の組み立て方・ワークフロー別の使用例・命令カタログ・エラーコードまで1枚に収まっている。

**この構成(コネクタ直接呼び出しでの `payload` の渡り方)は Copilot Studio 環境での実機
検証をしていない**(6節の対比表を参照)。初回セットアップ時は、まず `SKILL.md` にも書いて
ある通り単純な命令(`getWorkbookInfo` 1件)で疎通を確認してから本運用に進むこと。もし
`payload` が期待通りに渡っていない挙動が見えたら、Copilot Studio 側のツール定義(パラメータ
の型指定・JSON への変換設定)を調整する必要がある。
