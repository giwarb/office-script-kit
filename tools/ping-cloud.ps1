<#
.SYNOPSIS
    hello-world スクリプトで SPO → Power Automate → Office Scripts の疎通確認を行う一発実行ツール。

.DESCRIPTION
    1. hello-world の .osts と最小の .xlsx をローカルに生成する
    2. Graph 認証(初回は対話サインイン)を行い、SPO のサイト/drive を解決する
    3. 両ファイルを Documents ライブラリの office-script-kit/ フォルダへアップロードする
    4. TestFlowEndpoint(Power Automate HTTP トリガー)を呼び出し、Office Scripts の戻り値を表示する

    RunScriptProdV2 の scriptId / parameterJson の正確な受け渡し形式は 2026-08-10 の実験で確定済み
    (docs/TESTING.md「RunScriptProdV2 パラメータの受け渡し形式」参照)。scriptId は .osts の drive
    item ID をそのまま渡す(`ms-officescript://sharepoint_itemlink/<itemId>` 形式は
    "Script identifier format was invalid." で拒否されるため使わない)。再試行ロジックは無く、
    確定した形式で一度だけ呼び出す。

.PARAMETER ResetToken
    Graph の対話サインインをやり直す(トークンキャッシュを破棄する)。

.PARAMETER KeepLocalFiles
    生成した一時ローカルファイル(.osts / .xlsx)を実行後も残す(既定は削除)。

.EXAMPLE
    .\ping-cloud.ps1
#>
[CmdletBinding()]
param(
    [switch]$ResetToken,
    [switch]$KeepLocalFiles
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')

function New-OskHelloWorldOstsContent {
    <#
    .SYNOPSIS
        hello-world の .osts(JSON)本文を生成する。

    .DESCRIPTION
        main(workbook, payload) は payload の JSON をパースして echo し、ブック名と受信した
        生の payload をあわせて JSON 文字列で返す。

        .osts / parameterInfo のスキーマは、実運用で引数付き呼び出し実績のある GitHub 公開
        スクリプト(wyattdave/Power-Platform の Sort Array.osts / Regex.osts)の実構造に
        完全準拠させている(2026-08-10 確定)。要点:
          - version は "0.2.0"
          - parameterInfo に **originalParameterOrder**(workbook を除く引数を 0 始まりの
            index で列挙)を含める。これが RunScriptProdV2 の named パラメータバインドに
            必須のフィールドだった(これが無いと ScriptParameters が JSON としては受理
            されてもスクリプト引数へは反映されず、常に undefined になる不具合があった)
          - parameterSchema は required 付きの JSON Schema
          - returnSchema も宣言する
        詳細は docs/TESTING.md の実験結果を参照。
    #>
    [CmdletBinding()]
    param()

    $scriptBody = @'
function main(workbook: ExcelScript.Workbook, payload: string): string {
  let parsed: unknown = null;
  let parseError: string | null = null;
  try {
    parsed = JSON.parse(payload);
  } catch (e) {
    parseError = String(e);
  }
  const result = {
    ok: true,
    source: "office-script-kit ping-cloud hello-world",
    workbookName: workbook.getName(),
    receivedPayload: payload,
    echo: parsed,
    parseError: parseError
  };
  return JSON.stringify(result);
}
'@

    $parameterInfoObject = [ordered]@{
        originalParameterOrder = @(
            [ordered]@{ name = 'payload'; index = 0 }
        )
        parameterSchema        = [ordered]@{
            type       = 'object'
            required   = @('payload')
            properties = [ordered]@{
                payload = [ordered]@{ type = 'string' }
            }
        }
        returnSchema            = [ordered]@{
            type       = 'object'
            properties = [ordered]@{
                result = [ordered]@{ type = 'string' }
            }
        }
    }
    $apiInfoObject = [ordered]@{
        variant        = 'synchronous'
        variantVersion = 2
    }

    $ostsObject = [ordered]@{
        version       = '0.2.0'
        body          = $scriptBody
        description   = ''
        parameterInfo = ($parameterInfoObject | ConvertTo-Json -Compress -Depth 6)
        apiInfo       = ($apiInfoObject | ConvertTo-Json -Compress -Depth 3)
    }

    return ($ostsObject | ConvertTo-Json -Depth 6)
}

function Remove-OskSpoFileBestEffort {
    <#
    .SYNOPSIS
        SPO 上のテストファイルをベストエフォートで削除する(T001 review [should] 対応)。

    .DESCRIPTION
        Graph DELETE で drive item を削除する。Excel Online のセッションロックにより
        423 (Locked) が返る場合(直前まで RunScriptProdV2 で開いていた .xlsx に多い)は
        4 秒待って 1 回だけリトライし、それでも失敗したら警告を表示して処理を続行する
        (呼び出し元は例外を投げられても困るため、ここでは例外を投げない)。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DriveId,
        [Parameter(Mandatory)][string]$ItemId,
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][string]$AccessToken
    )

    $headers = @{ Authorization = "Bearer $AccessToken" }
    $uri = "https://graph.microsoft.com/v1.0/drives/$DriveId/items/$ItemId"

    for ($attempt = 1; $attempt -le 2; $attempt++) {
        try {
            Invoke-RestMethod -Method Delete -Uri $uri -Headers $headers | Out-Null
            Write-Host "  SPO 上のテストファイルを削除しました: $DisplayName"
            return
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            if ($statusCode -eq 423 -and $attempt -eq 1) {
                Write-Host "  $DisplayName は Excel Online のセッションロック中(423)。4 秒待ってリトライします。"
                Start-Sleep -Seconds 4
                continue
            }
            Write-Warning "SPO 上のテストファイルを削除できませんでした($DisplayName)。手動での削除を検討してください。詳細: $(Get-OskOAuthErrorMessage -ErrorRecord $_)"
            return
        }
    }
}

function New-OskMinimalXlsx {
    <#
    .SYNOPSIS
        Excel Online で開ける最小構成の .xlsx をワークディレクトリに生成する。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DestinationPath,
        [Parameter(Mandatory)][string]$WorkDirectory
    )

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)

    $contentTypesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
'@

    $rootRelsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@

    $workbookXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
'@

    $workbookRelsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
'@

    $sheet1Xml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>office-script-kit ping-cloud</t></is></c>
    </row>
  </sheetData>
</worksheet>
'@

    if (Test-Path -LiteralPath $DestinationPath) {
        Remove-Item -LiteralPath $DestinationPath -Force
    }

    # ZIP(OPC パッケージ)のパート名はフォワードスラッシュ区切りが仕様。Compress-Archive は
    # Windows のパス区切り(バックスラッシュ)をそのままエントリ名に使ってしまい Excel が
    # 開けない不正な .xlsx になるため、ZipArchive を直接使いエントリ名を明示的に指定する。
    $entries = [ordered]@{
        '[Content_Types].xml'        = $contentTypesXml
        '_rels/.rels'                = $rootRelsXml
        'xl/workbook.xml'            = $workbookXml
        'xl/_rels/workbook.xml.rels' = $workbookRelsXml
        'xl/worksheets/sheet1.xml'   = $sheet1Xml
    }

    $zipStream = [System.IO.File]::Open($DestinationPath, [System.IO.FileMode]::Create)
    try {
        $archive = New-Object System.IO.Compression.ZipArchive($zipStream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($entryName in $entries.Keys) {
                $entry = $archive.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
                $entryStream = $entry.Open()
                try {
                    $bytes = $utf8NoBom.GetBytes($entries[$entryName])
                    $entryStream.Write($bytes, 0, $bytes.Length)
                }
                finally {
                    $entryStream.Dispose()
                }
            }
        }
        finally {
            $archive.Dispose()
        }
    }
    finally {
        $zipStream.Dispose()
    }
}

# --- 1. ローカルにテストアセットを生成する ---

$runStamp = '{0:yyyyMMdd-HHmmss}' -f (Get-Date)
$workDir = Join-Path $env:TEMP "osk-ping-cloud-$runStamp"
New-Item -ItemType Directory -Path $workDir -Force | Out-Null

# リモートファイル名にタイムスタンプを含める。固定名だと直前の実行で Excel Online に開かれた
# ままの(セッションロックが残った)ファイルに再アップロードしようとして失敗することがあるため。
$ostsRemoteName = "ping-cloud-hello-world-$runStamp.osts"
$xlsxRemoteName = "ping-cloud-test-$runStamp.xlsx"
$ostsLocalPath = Join-Path $workDir $ostsRemoteName
$xlsxLocalPath = Join-Path $workDir $xlsxRemoteName

Write-Host "== 1/4: ローカルにテストアセットを生成 ==" -ForegroundColor Cyan
$ostsContent = New-OskHelloWorldOstsContent
[System.IO.File]::WriteAllText($ostsLocalPath, $ostsContent, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "  .osts: $ostsLocalPath"

New-OskMinimalXlsx -DestinationPath $xlsxLocalPath -WorkDirectory $workDir
Write-Host "  .xlsx: $xlsxLocalPath"

try {
    # --- 2. Graph 認証 + SPO コンテキスト解決 ---

    Write-Host "== 2/4: Graph 認証 + SPO コンテキスト解決 ==" -ForegroundColor Cyan
    Write-Host '  初回サインインの場合は埋め込みウィンドウが表示されます(最大5分待機)。'
    $accessToken = Get-GraphAccessToken -ResetToken:$ResetToken
    $ctx = & (Join-Path $PSScriptRoot 'Get-SpoContext.ps1') -AccessToken $accessToken
    Write-Host "  SiteUrl: $($ctx.SiteUrl)"
    Write-Host "  DriveId: $($ctx.DriveId) ($($ctx.DriveName))"

    # --- 3. SPO へアップロード ---

    Write-Host "== 3/4: SPO へアップロード ==" -ForegroundColor Cyan
    $scriptUpload = & (Join-Path $PSScriptRoot 'Publish-SpoFile.ps1') -LocalPath $ostsLocalPath -DriveId $ctx.DriveId -AccessToken $ctx.AccessToken -RemoteFileName $ostsRemoteName
    Write-Host "  .osts をアップロード: $($scriptUpload.Path) (itemId=$($scriptUpload.ItemId))"

    $xlsxUpload = & (Join-Path $PSScriptRoot 'Publish-SpoFile.ps1') -LocalPath $xlsxLocalPath -DriveId $ctx.DriveId -AccessToken $ctx.AccessToken -RemoteFileName $xlsxRemoteName
    Write-Host "  .xlsx をアップロード: $($xlsxUpload.Path) (itemId=$($xlsxUpload.ItemId))"

    # --- 4. フロー呼び出し ---

    Write-Host "== 4/4: フロー呼び出し ==" -ForegroundColor Cyan

    # sentAtUtc はミリ秒精度のタイムスタンプで実行ごとに一意になるため、応答にこの文字列が
    # 含まれているかどうかで「payload が本当にスクリプトへ渡って echo されたか」を厳密に検証する
    # マーカーとして使う(単に "workbookName" 等が含まれるかだけを見ると、payload の受け渡しに
    # 失敗していても「実行はできた」ことをもって誤って成功と判定してしまうため)。
    $uniqueMarker = (Get-Date).ToUniversalTime().ToString('o')
    $innerPayload = [ordered]@{
        greeting  = 'hello from office-script-kit ping-cloud'
        sentAtUtc = $uniqueMarker
    } | ConvertTo-Json -Compress
    $parameterJson = ([ordered]@{ payload = $innerPayload } | ConvertTo-Json -Compress)

    # scriptId: 2026-08-10 の疎通実験で確定。ms-officescript://sharepoint_itemlink/<id> 形式
    # (docs/SPEC.md の技術情報にあった想定)は "Script identifier format was invalid." で
    # 拒否され、drive item ID をそのまま渡す形が通ることを確認済み。詳細は docs/TESTING.md 参照。
    $scriptId = $scriptUpload.ItemId

    $invokeFlowPath = Join-Path $PSScriptRoot 'Invoke-Flow.ps1'

    function Test-OskFlowSuccess {
        # 応答に送信した payload 由来の一意マーカーが含まれているかで、真に payload が
        # echo されたことを確認する(HTTP 200 かつ workbookName が含まれるだけでは、
        # payload の受け渡しが失敗していても "実行はできた" ケースと区別できない)。
        param($FlowResult, [string]$UniqueMarker)

        if (-not $FlowResult.Success) {
            return $false
        }
        $text = if ($FlowResult.Body -is [string]) { $FlowResult.Body } else { $FlowResult.RawBody }
        return ($null -ne $text) -and $text.Contains($UniqueMarker)
    }

    function Test-OskKnownParameterJsonBug {
        # 2026-08-10 に発見・修正されたフロー側の不具合のシグネチャ: 当時は parameterJson が
        # 空文字列以外だと RunScriptProdV2 が "The request entity's media type 'text/plain' is
        # not supported for this resource."(内部 statusCode 415)を返していた。原因はフロー側の
        # RunScriptProdV2 の ScriptParameters バインドに json() 変換が欠けていたことで、
        # `@json(coalesce(triggerBody()?['parameterJson'], '{}'))` に修正済み(詳細は
        # docs/TESTING.md 参照)。このチェックは万一の再発(デグレ)を切り分けるために残している。
        param($FlowResult)

        $text = $FlowResult.RawBody
        return ($null -ne $text) -and ($text -match "415") -and ($text -match "text/plain")
    }

    Write-Host "  scriptId: $scriptId"
    $result = & $invokeFlowPath -Source $ctx.SiteUrl -Drive $ctx.DriveId -File $xlsxUpload.ItemId `
        -ScriptSource $ctx.SiteUrl -ScriptDrive $ctx.DriveId -ScriptId $scriptId -ParameterJson $parameterJson

    Write-Host ''
    Write-Host '== 結果(payload あり)==' -ForegroundColor Cyan
    Write-Host "  StatusCode=$($result.StatusCode) Success=$($result.Success)"
    Write-Host "  RawBody: $($result.RawBody)"

    if (Test-OskFlowSuccess -FlowResult $result -UniqueMarker $uniqueMarker) {
        Write-Host ''
        Write-Host '疎通成功(payload の受け渡しを含めて確認できました)。' -ForegroundColor Green
        Write-Host "scriptId: $scriptId"
        Write-Host "parameterJson: $parameterJson"
    }
    elseif (Test-OskKnownParameterJsonBug -FlowResult $result) {
        Write-Host ''
        Write-Warning 'parameterJson が非空だと RunScriptProdV2 が 415 (text/plain) で失敗する、2026-08-10 に修正されたはずの問題のシグネチャを検出しました(デグレの可能性)。'
        Write-Host '  切り分けのため parameterJson を最小の JSON ({}) にして再試行します(payload なしでスクリプト自体が実行できるかの確認)。'
        Start-Sleep -Seconds 4
        $fallbackResult = & $invokeFlowPath -Source $ctx.SiteUrl -Drive $ctx.DriveId -File $xlsxUpload.ItemId `
            -ScriptSource $ctx.SiteUrl -ScriptDrive $ctx.DriveId -ScriptId $scriptId -ParameterJson '{}'

        Write-Host ''
        Write-Host '== 結果(payload なし・切り分け用)==' -ForegroundColor Cyan
        Write-Host "  StatusCode=$($fallbackResult.StatusCode) Success=$($fallbackResult.Success)"
        Write-Host "  RawBody: $($fallbackResult.RawBody)"

        if ($fallbackResult.Success) {
            Write-Host ''
            Write-Warning '部分疎通: 認証・アップロード・フロー呼び出し・スクリプト実行の経路自体は正常です。parameterJson(ScriptParameters)の受け渡しのみ失敗しています。フローの RunScriptProdV2 アクションの ScriptParameters バインド(@json(coalesce(triggerBody()?[''parameterJson''], ''{}'')) になっているか)を確認してください。'
        }
        else {
            Write-Host ''
            Write-Warning 'payload なしでも失敗しました。scriptId/file/drive/source の値、または .osts のフィールド構成を見直してください。'
        }
    }
    elseif ($result.Success) {
        Write-Host ''
        Write-Warning '部分疎通: HTTP 応答は成功(2xx)で、スクリプト自体は実行されましたが、送信した payload が受け渡された形跡がありません(応答に一意マーカーが含まれていません)。'
        Write-Host '  ScriptParameters には JSON オブジェクトを渡せている(415 エラーにはならない)ものの、'
        Write-Host '  スクリプト側の payload 引数に値が渡っていない可能性が高いです(JSON.parse(undefined) 相当のエラーが応答に出ていないか確認してください)。'
        Write-Host '  フローの RunScriptProdV2 アクションに payload 用の個別入力欄(スクリプトの署名を認識した専用フィールド)が'
        Write-Host '  存在しないか、存在する場合はそこに正しい式(例: 送信した parameterJson から payload を取り出す式)が'
        Write-Host '  設定されているか、フローエディタで確認してください。詳細は docs/TESTING.md を参照。'
    }
    else {
        Write-Host ''
        Write-Warning '疎通に失敗しました。上記の RawBody のエラーメッセージを手掛かりに .osts のフィールド構成 / scriptId / parameterJson を調整してください。'
    }
}
finally {
    if (-not $KeepLocalFiles) {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    else {
        Write-Host "ローカル一時ファイルを保持しました: $workDir"
    }

    # SPO 側にアップロードしたテストファイルもベストエフォートで削除する(T001 review [should] 対応)。
    # $scriptUpload / $xlsxUpload / $ctx は認証・アップロードが成功していれば設定済みのはず。
    # 早期に失敗して未定義のままの場合は削除しようがないので静かにスキップする。
    if ((Get-Variable -Name ctx -Scope Local -ErrorAction SilentlyContinue) -and
        (Get-Variable -Name scriptUpload -Scope Local -ErrorAction SilentlyContinue)) {
        Write-Host ''
        Write-Host '== SPO 上のテストファイルを後片付け(ベストエフォート) ==' -ForegroundColor Cyan
        Remove-OskSpoFileBestEffort -DriveId $ctx.DriveId -ItemId $scriptUpload.ItemId -DisplayName $scriptUpload.Path -AccessToken $ctx.AccessToken
    }
    if ((Get-Variable -Name ctx -Scope Local -ErrorAction SilentlyContinue) -and
        (Get-Variable -Name xlsxUpload -Scope Local -ErrorAction SilentlyContinue)) {
        Remove-OskSpoFileBestEffort -DriveId $ctx.DriveId -ItemId $xlsxUpload.ItemId -DisplayName $xlsxUpload.Path -AccessToken $ctx.AccessToken
    }
}
