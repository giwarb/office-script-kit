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

## クラウド統合テスト(全命令実行): itest.ps1

`tools\ping-cloud.ps1` が経路の疎通確認(hello-world 1命令)であるのに対し、
`tools\itest.ps1` は `src/meta-ops.ts` の v0.1 全命令(A〜F群)を実テナントに対して
実行し、期待値と実測値を突き合わせて PASS/FAIL を判定するクラウド統合テストの本体。

```powershell
tools\itest.ps1
```

認証はトークンキャッシュ済みが前提(初回サインインが必要な場合は `-ResetToken` で
`ping-cloud.ps1` と同様に対話サインインする)。主なオプション:

| オプション | 内容 |
| --- | --- |
| `-ResetToken` | トークンキャッシュを破棄して再サインイン |
| `-KeepLocalFiles` | 生成したローカル一時ファイル(.osts/.xlsx)を実行後も保持 |
| `-KeepRemoteFiles` | SPO 上のテストファイルを実行後も削除しない(既定はベストエフォートで削除) |

### 何をするか

1. `src/meta-ops.ts` の内容をそのまま body に埋め込んだ `.osts` と、Sheet1 に実結合セル
   (B2:C3)を含む最小 `.xlsx` をローカルに生成する
2. SPO の `office-script-kit/` フォルダへアップロードする
3. 命令列(シナリオ)を **6 回のフロー呼び出し**にまとめて実行する(1 回の実行での
   フロー呼び出し回数の目安「10 回程度」を余裕を持って満たす)。シナリオ間は 5 秒空ける
   (T008: `getSheetSchema` の書式走査オプトイン化に伴い、Timing シナリオを
   `detectInputCells: true` 版と既定〈走査なし〉版の2回に分割したため 5→6 回に増えた)
4. 各 op の実測結果(`ok`/`data`/`error`)を期待値と突き合わせ、PASS/FAIL を集計する
5. 終了時に SPO 上のテストファイルをベストエフォートで削除する

### シナリオ構成

| # | シナリオ | 内容 |
| --- | --- | --- |
| 1 | Setup | `addSheet`/`writeRange`/`applyFormat`/`createTable`/`fillFormulaColumn`/`setFormulas`/`appendRows`/`addCellComment`/`assert`/`comment`。書式ベース入力セル検出用の青文字(`Data!A2`)・黄色塗り(`Data!B3`)、書式走査の実行時間計測用の 110 行 `Big` シート、`scanFormulaErrors` 検証用の `#DIV/0!`(`Errors!A3`)もここで用意する |
| 2 | Timing(detectInputCells:true) | `getSheetSchema(Big, detectInputCells: true)` を単独バッチで呼び、従来どおりの書式走査(300セル上限)の実行時間を計測する |
| 2b | Timing(既定) | `getSheetSchema(Big)`(`detectInputCells` 省略 = false)を単独バッチで呼び、書式走査なしの既定パスが `inputCells` を含まず高速に返ることを確認する |
| 3 | Observe | `getWorkbookInfo`/`getSheetSchema`(`detectInputCells: true`)/`readRange`/`scanFormulaErrors`/`sampleRows`/`findCells`/`getLayoutMap`/`captureRangeImage` |
| 4 | Structure/Format | 結合セルへの書き込み(成功/`MERGED_CELL` の両方)、`freezePanes`(rows/columns 同時指定)、`conditionalFormat`、`applyFormat`、`autofitColumns`、`setColumnWidth`、`renameSheet`、`insertRows`/`insertColumns`/`deleteRows`/`deleteColumns`、`addSheet`+`deleteSheet`(confirm) |
| 5 | Analyze | `sortTable`/`filterTable`/`clearFilters`/`sortRange`/`addChart`(bar・line)。テーブルの行順を変える命令を含むため最後に実行する |

最終実行(2026-08-10)は **全 91 アサーション PASS**(終了コード 0)。T008(`getSheetSchema` の
`detectInputCells` オプトイン化に伴うシナリオ構成変更)後の再実行(2026-08-11)は
**全 95 アサーション PASS**(終了コード 0)。

### 実機検証の申し送り事項への結論(T003〜T006 からの申し送り)

| 申し送り事項 | 結論 |
| --- | --- |
| `getSheetSchema` の書式走査(`MAX_FORMAT_SCAN_CELLS = 300`)の実行時間 | 327セル中300セルで打ち切りとなる `Big` シートに対する単独呼び出しで、フロー往復込み **約35秒**(実測 35,484ms、2026-08-10)。同時に実行した17命令の Setup シナリオが14秒、8命令の Observe シナリオ(スキーマ走査以外に画像取得等も含む)が19秒だったのに対し明確に遅く、書式走査(セル単位の `getFormat()` 呼び出し)が支配的コストと判断できる。**300 という上限値は AI のインタラクティブなループ用途にはやや重い**。上限を引き下げる(例: 100〜150)か、書式ベース入力セル検出を既定で無効化し明示的なオプトインにすることを次期改善候補として記録する(本タスクでは動作確認が主目的のため値そのものは変更しない)。**T008 で対応: `detectInputCells?: boolean`(既定 false)を追加し、書式走査をオプトイン化した。上限値(300)はオプトイン時のコストとして許容範囲のため据え置き。既定の高速パスは `tools\itest.ps1` シナリオ2で実測確認する(docs/SPEC.md「既知の制約」参照)** |
| 結合セルを含む範囲への `setValues` の実機挙動(`MERGED_CELL` 事前ブロックの妥当性) | 実結合セル(`Sheet1!B2:C3`)に対し、結合領域**全体**を含む範囲への書き込み(`B2:C3`)は成功し、結合領域の**一部だけ**を含む範囲への書き込み(`B1:C2`)は実機で正しく `MERGED_CELL` エラー(アンカーアドレスのヒント付き)になることを確認した。事前ブロックの判定ロジックは実機の挙動と一致しており妥当 |
| `freezePanes` の rows/columns 同時指定の実機挙動 | `rows: 1, columns: 1` を同時指定すると `freezeAt(sheet.getRangeByIndexes(1, 1, 1, 1))`(=B2 セルより上・左をフリーズ)が実機でエラーなく実行できることを確認した。メタ命令のレスポンス自体にフリーズ状態を含めていないため、視覚的な結果(実際にB2より上・左がフリーズされているか)の目視確認はスコープ外(呼び出しが例外を起こさず成功することをもって確認とした) |
| `chartType: "bar"` → `columnClustered` の妥当性 | `sourceRange` を指定した `addChart(chartType: "bar")` が実機でエラーなくチャートを生成できることを確認した(`ChartType.columnClustered` が実在の有効な値であることの間接確認)。生成されたチャートの見た目(縦棒グラフとして表示されるか等)の目視確認はスコープ外 |
| `scanFormulaErrors` が実機のエラー値(`#DIV/0!` 等)を正しく検出するか | `setFormulas` で `"=1/0"` を書き込むと実機で実際に `#DIV/0!` に評価され(`setFormulas` のエコーバック `preview` にも実測値として反映される)、`scanFormulaErrors`(全シート走査)がそのセルを `{ sheet: "Errors", address: "Errors!A3", errorType: "#DIV/0!" }` として正しく検出することを確認した |

### 実機で発見した不具合と対処

`itest.ps1` の開発過程で、ローカル単体テスト(`tsc` + 自作モック)では検出できない、
実機(Windows PowerShell 5.1 / RunScriptProdV2 / Office Scripts コンパイラ)特有の
不具合を複数発見した。詳細な再現手順は `tasks/T007-cloud-itest/report.md` を参照。

**`src/meta-ops.ts` 側の実バグ(修正済み。npm test 292件パス維持):**

1. **`createTable` が `Worksheet.addTable()` にシート名接頭辞つきアドレス
   (`range.getAddress()`、例 `"Data!A1:D4"`)を渡していた**。実機では
   `sheet.addTable()` の呼び出し先シートに関わらず、アドレスが期待するのは
   シート内のローカルなアドレス(接頭辞なし)であり、接頭辞つきを渡すと
   テーブルが意図しないシート(アクティブシート側)に作成されてしまうことが
   判明した。ローカルモックは接頭辞の有無を区別しないため検出できなかった。
   `parsed.rangeAddress`(ローカルアドレス)を渡すよう修正した
2. **`findTable()` が `Worksheet.getTable(name)` をシート単位の検索だと誤解していた**。
   実機の `Worksheet.getTable(name)` はテーブル名がブック全体で一意であることを前提に、
   呼び出したシートに関わらずブック内のどこにあるテーブルでも見つけて返す(=シート
   固有の検索ではない)。そのため `sheets[i].getTable(name)` が見つかった時点で
   `sheets[i]` を「所属シート」として返す実装は、常に走査順で最初にヒットしたシート
   (先頭シートになりがち)を誤って返す不具合があった。ローカルモックの `getTable()` は
   シート単位の検索として実装されていたため検出できなかった。真の所属シートを
   `t.getRange().getWorksheet()` で取得するよう修正した

**実機プラットフォームの制約(コーディング指針として記録):**

3. **`Aliasing or assignment of Office Scripts APIs is not allowed`**: RunScriptProdV2 の
   実行環境のリンタは、自前定義のインターフェース/オブジェクトのプロパティ経由で
   取得した Office Scripts API オブジェクト(`Range`/`Table`/`Worksheet` 等)を、
   **変数へ代入する**、または**別の関数の引数として渡す**とコンパイルエラーにする
   (`ts.transpileModule` を使うローカルテストではこの制約は検出されない)。
   実機で最小再現・切り分け済み:
   ```typescript
   interface Wrapped { range: ExcelScript.Range; sheetName: string; }
   function resolveIt(...): Wrapped { ...; return { range: range, sheetName: ... }; }
   function helper(range: ExcelScript.Range, sheetName: string): void { ... }

   function main(workbook: ExcelScript.Workbook, payload: string): string {
     const resolved = resolveIt(workbook, "A1");
     resolved.range.getAddress();        // OK: 取得直後に直接メソッドチェーン
     helper(resolved.range, ...);        // NG: 別関数の引数として渡す(実測で確認)
     const r = resolved.range;           // NG: 変数へ代入する(実測で確認)
     const range = resolveIt(...);       // これ自体は Range を返す関数の戻り値を
     helper(range);                      // 変数に代入 → OK(自前オブジェクトの
                                          // プロパティ経由でなければ問題ない)
   }
   ```
   この制約により `src/meta-ops.ts` の `resolveWriteRange()` は `{ range, sheetName }`
   を返す設計(`WriteTarget` インターフェース)から **`ExcelScript.Range` を直接返す**
   設計に変更した。シート名が必要な呼び出し側は `range.getWorksheet().getName()`
   (文字列を返すメソッドチェーンなので代入しても問題ない)をその都度呼び出す。
   **今後 `src/meta-ops.ts` に新しいハンドラを追加する際は、Range/Table/Worksheet を
   自前のインターフェース/オブジェクトのプロパティとして持ち回さない**(直後に
   メソッドチェーンする分には問題ないが、変数への代入・別関数への引数渡しは避ける)
   ことを設計指針とする

**`tools/itest.ps1`(Windows PowerShell 5.1)側の不具合(修正済み):**

4. **`Get-Content -Raw` の既定エンコーディング**。BOM なし UTF-8 ファイル
   (`src/meta-ops.ts`)を `-Encoding UTF8` を指定せずに読むと、Windows PowerShell 5.1
   はシステム既定の ANSI コードページ(日本語環境では CP932)として読み込み、日本語
   コメントが文字化けする。文字化けした内容を .osts として実機にアップロードすると
   コンパイルエラー(`TS1002 Unterminated string literal` 等が連鎖)になり、一見
   「実機コンパイラの不具合」のように見えたが、原因は完全にローカル側の読み込みに
   あった(`Get-Content -LiteralPath ... -Raw -Encoding UTF8` で解決)。**BOM なし
   UTF-8 のソースファイルを PowerShell 5.1 で読み込む際は、常に `-Encoding UTF8` を
   明示すること**
5. **`ConvertTo-Json` の巨大単一文字列 + 高い `-Depth` での指数的膨張バグ**。
   単一の文字列プロパティが大きい(`src/meta-ops.ts` は約110KB)オブジェクトを
   `-Depth` を上げて変換すると、出力サイズが `-Depth` にほぼ指数的に比例して膨張する
   (実測: `-Depth 3` で約15万文字のところ `-Depth 6` で約9600万文字)。回避策として
   `System.Web.Script.Serialization.JavaScriptSerializer.Serialize(string)`
   (単一文字列を渡す形。オブジェクトにネストさせると同じ環境で "circular reference"
   例外になる別の不具合があるため、必ずトップレベルの文字列として個別にシリアライズ
   してから手動で JSON を組み立てる)を使う
6. **単項カンマ演算子なしの1行だけの2次元配列リテラルが1階層フラット化される**。
   `@(@('x'))` は `.Count` こそ 1 だが要素が配列でなく文字列になってしまい(PowerShell
   の配列部分式が単一のネスト配列を1階層フラット化するため)、`ConvertTo-Json` すると
   `[["x"]]` ではなく `["x"]`(1次元)になる。1行だけの `values`/`formulas` を組み立てる
   際は `@(, @('x'))` のように単項カンマで防ぐ

**運用上の注意(T008 で観測。コードの不具合ではない):**

7. **前回実行の後片付けが失敗して残った SPO 上のテストファイル(Excel Online の
   セッションロック中)が、後続実行のフロー呼び出しを遅延させることがある**。T008 の
   実機再検証で、`getSheetSchema(detectInputCells: true)`(300セル書式走査、T007では
   単独で約35秒)を含むシナリオが2回連続でゲートウェイタイムアウト(HTTP 504、約120秒
   で打ち切り)になった。直前の2回の実行がいずれも `office-script-kit/` フォルダ配下に
   セッションロック中(423)のテストブック(`itest-workbook-<タイムスタンプ>.xlsx`)を
   残したまま終了しており、Graph API 経由でそれらを削除(ロックが自然に切れた後に
   `DELETE /drives/{driveId}/root:/{path}` で削除)してから再実行したところ、同じ
   シナリオが約36秒で正常完了した。**確証はないが、同一サイト/ドライブ内に残った
   セッションロック中のテストブックが Excel Online 側のリソース競合を招き、後続の
   スクリプト実行を遅延させた可能性がある。** `itest.ps1` は終了時に SPO 上のテスト
   ファイルをベストエフォートで削除するが、Excel Online 側のセッションロックが解けて
   いないと削除に失敗し警告のみで継続する仕様のため、**削除に失敗した場合は当該
   ファイルのパスを控えておき、次回実行前に(ロックが自然に切れるのを待ってから)
   手動で削除することを推奨する**。削除対象は「自分がそのセッションで作成した
   ファイル」または `itest-*` / `ping-cloud-test-*` など本リポジトリのツールが生成する
   命名パターンに一致するものに限定し、それ以外(他のテナント利用者のファイル等)は
   誤って削除しないこと。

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
