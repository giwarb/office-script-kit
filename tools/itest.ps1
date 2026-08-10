<#
.SYNOPSIS
    クラウド統合テスト: src/meta-ops.ts を本物の .osts として SPO + Power Automate +
    Excel Online で実行し、v0.1 全命令(A〜F群)が実機で動くことを検証する。

.DESCRIPTION
    1. src/meta-ops.ts の内容をそのまま body に埋め込んだ .osts と、テスト用 .xlsx
       (Sheet1 に実結合セル B2:C3 を含む)をローカルに生成する
    2. Graph 認証(キャッシュ済みトークンを使用。対話サインインが必要になった場合は
       その旨を表示して停止する)を行い、SPO のサイト/drive を解決する
    3. 両ファイルを Documents ライブラリの office-script-kit/ フォルダへアップロードする
    4. TestFlowEndpoint(Power Automate HTTP トリガー)経由でシナリオ(命令列)を数回に
       分けて呼び出す。1回のフロー呼び出しに多数の ops をバッチし、フロー呼び出し回数を
       最小化する(レート制限: Run script 10 秒 3 回・1 日 1600 回。目安 10 回以内)
    5. 各 op の実測結果を期待値と突き合わせ、PASS/FAIL を集計表示する。終了コードで
       成否を返す(0 = 全 PASS、1 = 1件でも FAIL または疎通失敗)
    6. 終了時に SPO 上のテストファイル(.osts / .xlsx)をベストエフォートで削除する
       (Excel セッションロックで消せない場合は 4 秒待って 1 回だけリトライし、それでも
       失敗したら警告を表示して続行する)

    シナリオ構成(docs/TESTING.md に実行方法・実機検証結果を記録):
      1. Setup    — addSheet/writeRange/applyFormat/createTable/fillFormulaColumn/
                     setFormulas/appendRows/addCellComment/assert/comment
                     (書式ベース入力セル検出用の青文字・塗り、書式走査の実行時間計測用の
                     Big シート、scanFormulaErrors 検証用の #DIV/0! も同時に用意する)
      2. Timing   — getSheetSchema(Big) を detectInputCells:true(従来どおりの書式走査)と
                     既定(走査なし)の2バッチに分けて呼び、実行時間を計測・比較する
                     (T008: 書式走査はオプトイン化されたため既定パスの高速性を確認する)
      3. Observe  — getWorkbookInfo/getSheetSchema/readRange/scanFormulaErrors/
                     sampleRows/findCells/getLayoutMap/captureRangeImage
      4. Structure/Format — 結合セルへの書き込み(成功/MERGED_CELL の両方)、
                     freezePanes(rows/columns 同時指定)、conditionalFormat、applyFormat、
                     autofitColumns、setColumnWidth、renameSheet、insertRows/insertColumns/
                     deleteRows/deleteColumns、addSheet+deleteSheet(confirm)
      5. Analyze  — sortTable/filterTable/clearFilters/sortRange/addChart(bar・line)

.PARAMETER ResetToken
    Graph の対話サインインをやり直す(トークンキャッシュを破棄する)。

.PARAMETER KeepLocalFiles
    生成した一時ローカルファイル(.osts / .xlsx)を実行後も残す(既定は削除)。

.PARAMETER KeepRemoteFiles
    SPO 上にアップロードしたテストファイルを実行後も削除しない(既定はベストエフォートで削除)。
    デバッグ時に Excel Online で実際のブックを目視確認したい場合に使う。

.EXAMPLE
    .\itest.ps1
#>
[CmdletBinding()]
param(
    [switch]$ResetToken,
    [switch]$KeepLocalFiles,
    [switch]$KeepRemoteFiles
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')

# ---------------------------------------------------------------------------
# アセット生成(.osts / .xlsx)
# ---------------------------------------------------------------------------

function New-OskMetaOpsOstsContent {
    <#
    .SYNOPSIS
        src/meta-ops.ts の内容をそのまま body に埋め込んだ .osts(JSON)本文を生成する。

    .DESCRIPTION
        parameterInfo / apiInfo / version は tools/ping-cloud.ps1 の
        New-OskHelloWorldOstsContent と同じ、実運用実績のある確定形式を使う(main の
        シグネチャが main(workbook, payload: string): string である点も共通のため)。
        docs/TESTING.md「RunScriptProdV2 パラメータの受け渡し形式」参照。

        **`ConvertTo-Json` は使わない**(重要なバグ回避)。Windows PowerShell 5.1 の
        `ConvertTo-Json` は、単一の文字列プロパティが大きい(src/meta-ops.ts は約110KB)
        オブジェクトを `-Depth` を上げて変換すると、出力サイズが `-Depth` にほぼ指数的に
        比例して膨張する(実測: `-Depth 3` で約15万文字のところ `-Depth 6` で約9600万文字)
        再現性のある不具合を itest.ps1 開発時に発見した(originalParameterOrder を含む
        parameterInfo をネストさせるには `-Depth` を上げる必要があり、meta-ops.ts 全体を
        埋め込む本関数で直撃した)。回避策として `System.Web.Script.Serialization.
        JavaScriptSerializer.Serialize(string)`(単一文字列を渡す形。オブジェクトに
        ネストさせると同じ環境で "circular reference" 例外になる別の不具合があるため、
        必ずトップレベルの文字列として個別にシリアライズしてから手動で JSON を組み立てる)
        で文字列だけを個別にエスケープし、outer な .osts JSON は文字列連結で組み立てる。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$MetaOpsPath
    )

    if (-not (Test-Path -LiteralPath $MetaOpsPath -PathType Leaf)) {
        throw "src/meta-ops.ts が見つかりません: $MetaOpsPath"
    }
    # -Encoding UTF8 は必須。省略すると Windows PowerShell 5.1 は BOM なし UTF-8
    # ファイルをシステム既定の ANSI コードページ(日本語環境では CP932)として読み込み、
    # 日本語コメントを含む src/meta-ops.ts が文字化けする(itest.ps1 開発時に発見。
    # 詳細は report.md 参照)。
    $scriptBody = Get-Content -LiteralPath $MetaOpsPath -Raw -Encoding UTF8

    Add-Type -AssemblyName System.Web.Extensions
    $serializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $serializer.MaxJsonLength = [int]::MaxValue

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
    # parameterInfo/apiInfo はどちらも小さいオブジェクトなので ConvertTo-Json のバグの
    # 影響範囲外(発生条件は「大きい単一文字列 + 高い -Depth」)。ここは通常どおり使う。
    $parameterInfoJsonStr = $parameterInfoObject | ConvertTo-Json -Compress -Depth 6
    $apiInfoJsonStr = $apiInfoObject | ConvertTo-Json -Compress -Depth 3

    # 各文字列値を JavaScriptSerializer で個別にエスケープしてから、.osts の外枠 JSON を
    # 文字列連結で手動組み立てする(フィールドは固定5個のみなので手書きで十分安全)。
    $bodyEscaped = $serializer.Serialize($scriptBody)
    $descEscaped = $serializer.Serialize('')
    $parameterInfoEscaped = $serializer.Serialize($parameterInfoJsonStr)
    $apiInfoEscaped = $serializer.Serialize($apiInfoJsonStr)

    return '{"version":"0.2.0","body":' + $bodyEscaped + ',"description":' + $descEscaped +
        ',"parameterInfo":' + $parameterInfoEscaped + ',"apiInfo":' + $apiInfoEscaped + '}'
}

function New-OskItestXlsx {
    <#
    .SYNOPSIS
        Excel Online で開ける最小構成の .xlsx を生成する(Sheet1 に実結合セル B2:C3 を含む)。

    .DESCRIPTION
        C群/B群の「結合セルを含む範囲への setValues の実機挙動(MERGED_CELL 事前ブロック
        の妥当性確認)」用に、Sheet1 にあらかじめ結合セル B2:C3 を作っておく(命令セットに
        セルを結合する op が無いため、初期ブック側に用意する必要がある)。
        tools/ping-cloud.ps1 の New-OskMinimalXlsx と同じ ZipArchive 直接構築方式
        (Compress-Archive はパス区切りが `\` になり不正な .xlsx を生成するため使わない)。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DestinationPath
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

    # mergeCells は CT_Worksheet のスキーマ順序上 sheetData の直後に置く必要がある。
    $sheet1Xml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>office-script-kit itest</t></is></c>
    </row>
    <row r="2">
      <c r="B2" t="inlineStr"><is><t>merged-anchor</t></is></c>
    </row>
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="B2:C3"/>
  </mergeCells>
</worksheet>
'@

    if (Test-Path -LiteralPath $DestinationPath) {
        Remove-Item -LiteralPath $DestinationPath -Force
    }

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

function Remove-OskSpoFileBestEffort {
    <#
    .SYNOPSIS
        SPO 上のテストファイルをベストエフォートで削除する(brief.md 完了条件対応)。
        423 (Excel Online セッションロック)なら 4 秒待って 1 回だけリトライし、
        それでも失敗したら警告を表示して続行する(例外は投げない)。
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

# ---------------------------------------------------------------------------
# テストハーネス(シナリオ実行 + PASS/FAIL 集計)
# ---------------------------------------------------------------------------

$script:Pass = 0
$script:Fail = 0
$script:FailDetails = New-Object System.Collections.Generic.List[string]
$script:ScenarioTransportFailures = New-Object System.Collections.Generic.List[string]
$script:TimingNotes = New-Object System.Collections.Generic.List[string]

function New-OskEnvelope {
    param(
        [Parameter(Mandatory)]$Ops,
        [hashtable]$Options
    )
    if (-not $Options) {
        # 既定で stopOnError:false にする。itest では意図的にエラーを起こす op
        # (MERGED_CELL の再現等)を含むバッチがあり、そこで後続が skipped に
        # ならないようにするため(シナリオ内の各 op は独立して検証したい)。
        $Options = [ordered]@{ stopOnError = $false }
    }
    return [ordered]@{ version = '0.1'; options = $Options; ops = $Ops }
}

function Invoke-OskScenario {
    <#
    .SYNOPSIS
        ops をバッチにして1回のフロー呼び出しで実行し、レスポンス封筒を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)]$Ops,
        [hashtable]$Options
    )

    $envelope = New-OskEnvelope -Ops $Ops -Options $Options
    $innerJson = $envelope | ConvertTo-Json -Depth 30 -Compress
    $parameterJson = ([ordered]@{ payload = $innerJson } | ConvertTo-Json -Compress -Depth 5)

    Write-Host ''
    Write-Host "== シナリオ: $Name (ops: $($Ops.Count) 件) ==" -ForegroundColor Cyan

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $flowResult = & $script:InvokeFlowPath -Source $script:Ctx.SiteUrl -Drive $script:Ctx.DriveId -File $script:XlsxUpload.ItemId `
        -ScriptSource $script:Ctx.SiteUrl -ScriptDrive $script:Ctx.DriveId -ScriptId $script:ScriptId -ParameterJson $parameterJson
    $sw.Stop()
    Write-Host "  flow 呼び出し: StatusCode=$($flowResult.StatusCode) Success=$($flowResult.Success) 所要時間=$($sw.ElapsedMilliseconds)ms"

    if (-not $flowResult.Success) {
        Write-Warning "シナリオ '$Name' のフロー呼び出しが失敗しました。RawBody: $($flowResult.RawBody)"
        $script:ScenarioTransportFailures.Add($Name)
        return $null
    }

    $resultString = $null
    if ($null -ne $flowResult.Body -and ($flowResult.Body.PSObject.Properties.Name -contains 'result')) {
        $resultString = [string]$flowResult.Body.result
    }
    if ([string]::IsNullOrWhiteSpace($resultString)) {
        Write-Warning "シナリオ '$Name' の応答に 'result' フィールドがありません。RawBody: $($flowResult.RawBody)"
        $script:ScenarioTransportFailures.Add($Name)
        return $null
    }

    try {
        $envelopeResponse = $resultString | ConvertFrom-Json
    }
    catch {
        Write-Warning "シナリオ '$Name' の result を JSON として解釈できませんでした。内容: $resultString"
        $script:ScenarioTransportFailures.Add($Name)
        return $null
    }

    Write-Host "  summary: total=$($envelopeResponse.summary.total) succeeded=$($envelopeResponse.summary.succeeded) failed=$($envelopeResponse.summary.failed) skipped=$($envelopeResponse.summary.skipped)"

    return @{ Envelope = $envelopeResponse; ElapsedMs = $sw.ElapsedMilliseconds; RawResult = $resultString }
}

function Get-OskOpResult {
    param($ScenarioResult, [Parameter(Mandatory)][string]$Id)
    if ($null -eq $ScenarioResult) {
        return $null
    }
    return @($ScenarioResult.Envelope.results) | Where-Object { $_.id -eq $Id } | Select-Object -First 1
}

function Test-OskAssert {
    param(
        [Parameter(Mandatory)][string]$Description,
        [Parameter(Mandatory)][bool]$Condition,
        [string]$Detail = ''
    )
    if ($Condition) {
        $script:Pass++
        Write-Host "  [PASS] $Description" -ForegroundColor Green
    }
    else {
        $script:Fail++
        $msg = "[FAIL] $Description" + $(if ($Detail) { " -- $Detail" } else { '' })
        Write-Host "  $msg" -ForegroundColor Red
        $script:FailDetails.Add($msg)
    }
}

function Test-OskOpOk {
    <#
    .SYNOPSIS
        op が ok:true で成功したことを検証する共通ヘルパー。

    .DESCRIPTION
        戻り値は「ok:true だった場合のみ結果オブジェクトを返し、それ以外(見つからない/
        ok:false)は $null を返す」。ok:false の結果オブジェクトには "data" フィールドが
        無く "error" フィールドしか無いため、呼び出し側が `if ($r) { $r.data... }` の
        ように後続の data アクセスを安全にガードできるようにするため
        (単に $r をそのまま返すと、失敗時に $r.data アクセスで例外になる)。
    #>
    param($ScenarioResult, [Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][string]$Description)
    $r = Get-OskOpResult -ScenarioResult $ScenarioResult -Id $Id
    $ok = ($null -ne $r) -and ($r.ok -eq $true)
    $detail = if ($null -eq $r) { "id '$Id' が結果に見つかりません" } elseif (-not $ok) { "error=$($r.error | ConvertTo-Json -Compress)" } else { '' }
    Test-OskAssert -Description $Description -Condition $ok -Detail $detail
    if ($ok) { return $r } else { return $null }
}

function Test-OskOpError {
    <#
    .SYNOPSIS
        op が ok:false かつ指定した error.code で失敗したことを検証する共通ヘルパー。
    #>
    param($ScenarioResult, [Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][string]$ExpectedCode, [Parameter(Mandatory)][string]$Description)
    $r = Get-OskOpResult -ScenarioResult $ScenarioResult -Id $Id
    $ok = ($null -ne $r) -and ($r.ok -eq $false) -and ($r.error.code -eq $ExpectedCode)
    $detail = if ($null -eq $r) { "id '$Id' が結果に見つかりません" } else { "ok=$($r.ok) error=$($r.error | ConvertTo-Json -Compress)" }
    Test-OskAssert -Description $Description -Condition $ok -Detail $detail
    return $r
}

# ---------------------------------------------------------------------------
# 1. ローカルにテストアセットを生成
# ---------------------------------------------------------------------------

$runStamp = '{0:yyyyMMdd-HHmmss}' -f (Get-Date)
$workDir = Join-Path $env:TEMP "osk-itest-$runStamp"
New-Item -ItemType Directory -Path $workDir -Force | Out-Null

$ostsRemoteName = "itest-meta-ops-$runStamp.osts"
$xlsxRemoteName = "itest-workbook-$runStamp.xlsx"
$ostsLocalPath = Join-Path $workDir $ostsRemoteName
$xlsxLocalPath = Join-Path $workDir $xlsxRemoteName
$metaOpsPath = Join-Path $PSScriptRoot '..\src\meta-ops.ts'

Write-Host '== 1/5: ローカルにテストアセットを生成 ==' -ForegroundColor Cyan
$ostsContent = New-OskMetaOpsOstsContent -MetaOpsPath $metaOpsPath
[System.IO.File]::WriteAllText($ostsLocalPath, $ostsContent, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "  .osts: $ostsLocalPath ($((Get-Item $ostsLocalPath).Length) bytes)"

New-OskItestXlsx -DestinationPath $xlsxLocalPath
Write-Host "  .xlsx: $xlsxLocalPath"

$exitCode = 1
try {
    # ---------------------------------------------------------------------
    # 2. Graph 認証 + SPO コンテキスト解決
    # ---------------------------------------------------------------------

    Write-Host ''
    Write-Host '== 2/5: Graph 認証 + SPO コンテキスト解決 ==' -ForegroundColor Cyan
    Write-Host '  トークンキャッシュ済みのはず。対話サインインが要求された場合はここで停止してください。'
    $accessToken = Get-GraphAccessToken -ResetToken:$ResetToken
    $script:Ctx = & (Join-Path $PSScriptRoot 'Get-SpoContext.ps1') -AccessToken $accessToken
    Write-Host "  SiteUrl: $($script:Ctx.SiteUrl)"
    Write-Host "  DriveId: $($script:Ctx.DriveId) ($($script:Ctx.DriveName))"

    # ---------------------------------------------------------------------
    # 3. SPO へアップロード
    # ---------------------------------------------------------------------

    Write-Host ''
    Write-Host '== 3/5: SPO へアップロード ==' -ForegroundColor Cyan
    $scriptUpload = & (Join-Path $PSScriptRoot 'Publish-SpoFile.ps1') -LocalPath $ostsLocalPath -DriveId $script:Ctx.DriveId -AccessToken $script:Ctx.AccessToken -RemoteFileName $ostsRemoteName
    Write-Host "  .osts をアップロード: $($scriptUpload.Path) (itemId=$($scriptUpload.ItemId))"

    $script:XlsxUpload = & (Join-Path $PSScriptRoot 'Publish-SpoFile.ps1') -LocalPath $xlsxLocalPath -DriveId $script:Ctx.DriveId -AccessToken $script:Ctx.AccessToken -RemoteFileName $xlsxRemoteName
    Write-Host "  .xlsx をアップロード: $($script:XlsxUpload.Path) (itemId=$($script:XlsxUpload.ItemId))"

    $script:ScriptId = $scriptUpload.ItemId
    $script:InvokeFlowPath = Join-Path $PSScriptRoot 'Invoke-Flow.ps1'

    # ---------------------------------------------------------------------
    # 4. シナリオ実行
    # ---------------------------------------------------------------------

    Write-Host ''
    Write-Host '== 4/5: シナリオ実行 ==' -ForegroundColor Cyan

    # --- Big シート用データ(getSheetSchema の書式走査の実行時間計測・上限超過(truncated)確認用) ---
    # 109 データ行 x 3 列 = 327 セル > MAX_FORMAT_SCAN_CELLS(300)。
    $bigRows = New-Object System.Collections.Generic.List[object]
    $bigRows.Add(@('ID', 'Value', 'Category'))
    for ($i = 1; $i -le 109; $i++) {
        $category = @('A', 'B', 'C')[$i % 3]
        $bigRows.Add(@($i, (($i * 7) % 100), $category))
    }
    $bigValues = $bigRows.ToArray()

    # ===== シナリオ1: Setup =====
    $ops1 = @(
        [ordered]@{ id = 'addData'; op = 'addSheet'; name = 'Data' }
        [ordered]@{ id = 'writeData'; op = 'writeRange'; target = 'Data!A1'; values = @(
                @('Item', 'Qty', 'Price', 'Total'),
                @('Widget', 3, 10, ''),
                @('Gadget', 5, 20, ''),
                @('Gizmo', 2, 15, '')
            )
        }
        [ordered]@{ id = 'fmtBlue'; op = 'applyFormat'; target = 'Data!A2'; format = [ordered]@{ fontColor = '#0000FF' } }
        [ordered]@{ id = 'fmtFill'; op = 'applyFormat'; target = 'Data!B3'; format = [ordered]@{ fill = '#FFFF66' } }
        [ordered]@{ id = 'createTbl'; op = 'createTable'; target = 'Data!A1:D4'; name = 'SalesTable'; hasHeaders = $true }
        [ordered]@{ id = 'fillFormula'; op = 'fillFormulaColumn'; sheet = 'Data'; table = 'SalesTable'; headerName = 'Total'; formula = '=B2*C2' }
        # 1行だけの2次元配列は `@(@(...))` だと PowerShell の配列部分式が内側の
        # 配列を1階層フラット化してしまい(`@(@('x')).Count` は 1 だが要素が
        # 配列でなく文字列になる、という PowerShell 5.1 の既知の挙動)、JSON化
        # すると `[["x"]]` ではなく `["x"]`(1次元)になってしまう。itest.ps1
        # 開発時にこれで「values は空でない2次元配列で」エラーを実機で踏んで
        # 発見した。単項カンマ演算子 `,` でフラット化を防ぐ(下記3箇所)。
        [ordered]@{ id = 'writeSumLabel'; op = 'writeRange'; target = 'Data!F1'; values = @(, @('SumCheck')) }
        [ordered]@{ id = 'setFormulaSum'; op = 'setFormulas'; target = 'Data!F2'; formulas = @(, @('=SUM(D2:D4)')) }
        [ordered]@{ id = 'appendRow'; op = 'appendRows'; table = 'SalesTable'; values = @(, @('Doohickey', 4, 25, '')) }
        [ordered]@{ id = 'addComment'; op = 'addCellComment'; target = 'Data!A1'; text = 'Header row - added by itest.ps1' }
        [ordered]@{ id = 'assertTbl'; op = 'assert'; condition = [ordered]@{ type = 'tableExists'; table = 'SalesTable' } }
        [ordered]@{ id = 'addErrors'; op = 'addSheet'; name = 'Errors' }
        [ordered]@{ id = 'writeErrorsNote'; op = 'writeRange'; target = 'Errors!A1'; values = @(@('Note'), @('see below')) }
        [ordered]@{ id = 'setDivZero'; op = 'setFormulas'; target = 'Errors!A3'; formulas = @(, @('=1/0')) }
        [ordered]@{ id = 'addBig'; op = 'addSheet'; name = 'Big' }
        [ordered]@{ id = 'writeBig'; op = 'writeRange'; target = 'Big!A1'; values = $bigValues }
        [ordered]@{ id = 'c0'; op = 'comment'; text = 'setup complete' }
    )
    $s1 = Invoke-OskScenario -Name 'Setup' -Ops $ops1
    if ($s1) {
        Test-OskOpOk $s1 'addData' 'addSheet(Data) が成功'
        $writeDataR = Test-OskOpOk $s1 'writeData' 'writeRange(Data!A1) が成功'
        if ($writeDataR) {
            Test-OskAssert 'writeRange の寸法が 4x4' ($writeDataR.data.rowCount -eq 4 -and $writeDataR.data.columnCount -eq 4)
        }
        $fmtBlueR = Test-OskOpOk $s1 'fmtBlue' 'applyFormat(fontColor) が成功'
        if ($fmtBlueR) {
            Test-OskAssert 'applyFormat の applied に fontColor を含む' (@($fmtBlueR.data.applied) -contains 'fontColor')
        }
        $fmtFillR = Test-OskOpOk $s1 'fmtFill' 'applyFormat(fill) が成功'
        if ($fmtFillR) {
            Test-OskAssert 'applyFormat の applied に fill を含む' (@($fmtFillR.data.applied) -contains 'fill')
        }
        $createTblR = Test-OskOpOk $s1 'createTbl' 'createTable が成功'
        if ($createTblR) {
            Test-OskAssert 'createTable の name が SalesTable' ($createTblR.data.name -eq 'SalesTable')
        }
        $fillR = Test-OskOpOk $s1 'fillFormula' 'fillFormulaColumn が成功(実機の計算値エコーバック検証の本丸)'
        if ($fillR) {
            $preview = @($fillR.data.preview)
            Test-OskAssert 'fillFormulaColumn の preview が3件' ($preview.Count -eq 3) "preview=$($preview | ConvertTo-Json -Compress)"
            if ($preview.Count -eq 3) {
                Test-OskAssert 'preview[0](D2) の実測計算値が 30 (=B2*C2=3*10)' ($preview[0].value -eq 30) "actual=$($preview[0].value)"
                Test-OskAssert 'preview[1](D3) の実測計算値が 100 (=B3*C3=5*20)' ($preview[1].value -eq 100) "actual=$($preview[1].value)"
                Test-OskAssert 'preview[2](D4) の実測計算値が 30 (=B4*C4=2*15)' ($preview[2].value -eq 30) "actual=$($preview[2].value)"
            }
        }
        Test-OskOpOk $s1 'writeSumLabel' 'writeRange(SumCheck ラベル) が成功'
        $sumR = Test-OskOpOk $s1 'setFormulaSum' 'setFormulas(SUM) が成功(実機の計算値エコーバック検証)'
        if ($sumR) {
            $sumPreview = @($sumR.data.preview)
            Test-OskAssert 'setFormulas の preview[0] の実測計算値が 160 (=SUM(D2:D4)=30+100+30)' (($sumPreview.Count -ge 1) -and ($sumPreview[0].value -eq 160)) "preview=$($sumPreview | ConvertTo-Json -Compress)"
        }
        $appendR = Test-OskOpOk $s1 'appendRow' 'appendRows(table) が成功'
        if ($appendR) {
            Test-OskAssert 'appendRows の addedRowCount が 1' ($appendR.data.addedRowCount -eq 1)
        }
        Test-OskOpOk $s1 'addComment' 'addCellComment が成功'
        $assertR = Test-OskOpOk $s1 'assertTbl' 'assert(tableExists) が成功'
        if ($assertR) {
            Test-OskAssert 'assert の passed が true' ($assertR.data.passed -eq $true)
        }
        Test-OskOpOk $s1 'addErrors' 'addSheet(Errors) が成功'
        Test-OskOpOk $s1 'writeErrorsNote' 'writeRange(Errors!A1) が成功'
        $divZeroR = Test-OskOpOk $s1 'setDivZero' 'setFormulas(=1/0) が成功(op自体は成功、セル値がエラーになる)'
        if ($divZeroR) {
            $divPreview = @($divZeroR.data.preview)
            Test-OskAssert 'setFormulas の preview に実機の #DIV/0! が反映されている' (($divPreview.Count -ge 1) -and ($divPreview[0].value -eq '#DIV/0!')) "preview=$($divPreview | ConvertTo-Json -Compress)"
        }
        Test-OskOpOk $s1 'addBig' 'addSheet(Big) が成功'
        $writeBigR = Test-OskOpOk $s1 'writeBig' 'writeRange(Big) が成功'
        if ($writeBigR) {
            Test-OskAssert 'writeRange(Big) の rowCount が 110' ($writeBigR.data.rowCount -eq 110)
        }
        Test-OskOpOk $s1 'c0' 'comment が成功'
    }

    Start-Sleep -Seconds 5

    # ===== シナリオ2: Timing(getSheetSchema の書式走査の実行時間計測) =====
    # T008: 書式走査(inputCells)はオプトイン化した(既定 detectInputCells: false)。
    # 従来どおりの計測(detectInputCells: true)に加えて、既定(走査なし)が
    # 高速に返ることも別バッチで確認する。
    $ops2 = @(
        [ordered]@{ id = 'schemaBig'; op = 'getSheetSchema'; sheet = 'Big'; detectInputCells = $true }
    )
    $s2 = Invoke-OskScenario -Name 'Timing (getSheetSchema Big, detectInputCells:true)' -Ops $ops2
    if ($s2) {
        $schemaBigR = Test-OskOpOk $s2 'schemaBig' 'getSheetSchema(Big, detectInputCells:true) が成功'
        if ($schemaBigR) {
            Test-OskAssert 'inputCells.truncated が true(327セル > 上限300)' ($schemaBigR.data.inputCells.truncated -eq $true)
            Test-OskAssert 'inputCells.scannedCells が 300' ($schemaBigR.data.inputCells.scannedCells -eq 300) "actual=$($schemaBigR.data.inputCells.scannedCells)"
            Test-OskAssert 'inputCells.totalDataCells が 327' ($schemaBigR.data.inputCells.totalDataCells -eq 327) "actual=$($schemaBigR.data.inputCells.totalDataCells)"
            Test-OskAssert 'rowCount が 109' ($schemaBigR.data.rowCount -eq 109)
        }
        $script:TimingNotes.Add("getSheetSchema(detectInputCells:true, 300セル書式走査込み、327セル中300で打ち切り): フロー呼び出し全体(ネットワーク往復込み) $($s2.ElapsedMs) ms")
        Write-Host "  [TIMING] getSheetSchema(Big, detectInputCells:true, 300セル走査): $($s2.ElapsedMs) ms(フロー往復込み)" -ForegroundColor Yellow
    }

    Start-Sleep -Seconds 5

    # ===== シナリオ2b: Timing(getSheetSchema 既定 = 書式走査なしの高速パス確認) =====
    $ops2b = @(
        [ordered]@{ id = 'schemaBigDefault'; op = 'getSheetSchema'; sheet = 'Big' }
    )
    $s2b = Invoke-OskScenario -Name 'Timing (getSheetSchema Big, default no scan)' -Ops $ops2b
    if ($s2b) {
        $schemaBigDefaultR = Test-OskOpOk $s2b 'schemaBigDefault' 'getSheetSchema(Big, 既定) が成功'
        if ($schemaBigDefaultR) {
            $hasInputCells = @($schemaBigDefaultR.data.PSObject.Properties.Name) -contains 'inputCells'
            Test-OskAssert '既定(detectInputCells 省略)では inputCells フィールドを含まない' (-not $hasInputCells) "data=$($schemaBigDefaultR.data | ConvertTo-Json -Compress)"
            Test-OskAssert '既定でも rowCount は 109(ヘッダ・型推定は書式走査なしでも従来どおり)' ($schemaBigDefaultR.data.rowCount -eq 109)
        }
        $script:TimingNotes.Add("getSheetSchema(既定、書式走査なし): フロー呼び出し全体(ネットワーク往復込み) $($s2b.ElapsedMs) ms")
        Write-Host "  [TIMING] getSheetSchema(Big, 既定・走査なし): $($s2b.ElapsedMs) ms(フロー往復込み)" -ForegroundColor Yellow
        if ($s2) {
            Test-OskAssert '既定(書式走査なし)は detectInputCells:true より明確に高速(70%未満の所要時間)' ($s2b.ElapsedMs -lt ($s2.ElapsedMs * 0.7)) "detect=$($s2.ElapsedMs)ms default=$($s2b.ElapsedMs)ms"
        }
    }

    Start-Sleep -Seconds 5

    # ===== シナリオ3: Observe(観察系一式) =====
    $ops3 = @(
        [ordered]@{ id = 'wbInfo'; op = 'getWorkbookInfo' }
        [ordered]@{ id = 'schemaData'; op = 'getSheetSchema'; sheet = 'Data'; detectInputCells = $true }
        [ordered]@{ id = 'readData'; op = 'readRange'; target = 'Data!A1:F4'; mode = 'both' }
        [ordered]@{ id = 'scanErr'; op = 'scanFormulaErrors' }
        [ordered]@{ id = 'sample'; op = 'sampleRows'; table = 'SalesTable'; count = 3; position = 'head' }
        [ordered]@{ id = 'find'; op = 'findCells'; sheet = 'Data'; query = 'Widget' }
        [ordered]@{ id = 'layout'; op = 'getLayoutMap'; sheet = 'Data' }
        [ordered]@{ id = 'capture'; op = 'captureRangeImage'; target = 'Data!A1:D4'; maxSize = 1000000 }
    )
    $s3 = Invoke-OskScenario -Name 'Observe' -Ops $ops3
    if ($s3) {
        $wbInfoR = Test-OskOpOk $s3 'wbInfo' 'getWorkbookInfo が成功'
        if ($wbInfoR) {
            Test-OskAssert 'sheets が4枚(Sheet1/Data/Errors/Big)' (@($wbInfoR.data.sheets).Count -eq 4) "sheets=$(@($wbInfoR.data.sheets | ForEach-Object { $_.name }) -join ',')"
            $tableNames = @($wbInfoR.data.tables | ForEach-Object { $_.name })
            Test-OskAssert 'tables に SalesTable を含む' ($tableNames -contains 'SalesTable')
        }
        $schemaDataR = Test-OskOpOk $s3 'schemaData' 'getSheetSchema(Data) が成功'
        if ($schemaDataR) {
            $candidates = @($schemaDataR.data.inputCells.candidates)
            $blueCand = $candidates | Where-Object { $_.address -eq 'Data!A2' }
            $fillCand = $candidates | Where-Object { $_.address -eq 'Data!B3' }
            Test-OskAssert '書式ベース入力セル検出: Data!A2 が blueFont で検出される' (($null -ne $blueCand) -and (@($blueCand.reasons) -contains 'blueFont')) "candidates=$($candidates | ConvertTo-Json -Compress)"
            Test-OskAssert '書式ベース入力セル検出: Data!B3 が fill で検出される' (($null -ne $fillCand) -and (@($fillCand.reasons) -contains 'fill')) "candidates=$($candidates | ConvertTo-Json -Compress)"
            Test-OskAssert 'Data シートの走査は truncated:false' ($schemaDataR.data.inputCells.truncated -eq $false)
        }
        $readDataR = Test-OskOpOk $s3 'readData' 'readRange(Data!A1:F4, both) が成功'
        if ($readDataR) {
            $values = $readDataR.data.values
            Test-OskAssert 'readRange 実測: Widget の Total(D2, values[1][3])が実際の計算値 30' ($values[1][3] -eq 30) "actual=$($values[1][3])"
            Test-OskAssert 'readRange 実測: SumCheck(F2, values[1][5])が実際の計算値 160' ($values[1][5] -eq 160) "actual=$($values[1][5])"
            Test-OskAssert 'readRange の formulas も返る(mode=both)' ($null -ne $readDataR.data.formulas)
        }
        $scanErrR = Test-OskOpOk $s3 'scanErr' 'scanFormulaErrors(全シート) が成功'
        if ($scanErrR) {
            $errs = @($scanErrR.data.errors)
            $divErr = $errs | Where-Object { $_.address -eq 'Errors!A3' }
            Test-OskAssert '実機のエラー値(#DIV/0!)を正しく検出する' (($null -ne $divErr) -and ($divErr.errorType -eq '#DIV/0!')) "errors=$($errs | ConvertTo-Json -Compress)"
        }
        $sampleR = Test-OskOpOk $s3 'sample' 'sampleRows(table) が成功'
        if ($sampleR) {
            $rows = @($sampleR.data.rows)
            Test-OskAssert 'sampleRows が先頭3件を返す' ($rows.Count -eq 3)
            if ($rows.Count -ge 1) {
                Test-OskAssert 'sampleRows 先頭行が Widget' ($rows[0].values[0] -eq 'Widget')
            }
        }
        $findR = Test-OskOpOk $s3 'find' 'findCells(Widget) が成功'
        if ($findR) {
            $hits = @($findR.data.hits)
            Test-OskAssert 'findCells が Data!A2 をヒットする' ($hits.Count -ge 1 -and ($hits | Where-Object { $_.address -eq 'Data!A2' }))
        }
        Test-OskOpOk $s3 'layout' 'getLayoutMap(Data) が成功'
        $captureR = Test-OskOpOk $s3 'capture' 'captureRangeImage が成功'
        if ($captureR) {
            $imgBase64 = [string]$captureR.data.image
            if ($imgBase64 -like 'data:*;base64,*') {
                $imgBase64 = $imgBase64.Substring($imgBase64.IndexOf(',') + 1)
            }
            $isPng = $false
            $imgBytes = $null
            try {
                $imgBytes = [Convert]::FromBase64String($imgBase64)
                $isPng = ($imgBytes.Length -ge 8) -and ($imgBytes[0] -eq 137) -and ($imgBytes[1] -eq 80) -and ($imgBytes[2] -eq 78) -and ($imgBytes[3] -eq 71)
            }
            catch {
                $isPng = $false
            }
            Test-OskAssert 'captureRangeImage が有効な PNG(マジックナンバー一致)' $isPng "base64Length=$($imgBase64.Length) firstBytes=$(if ($imgBytes) { ($imgBytes[0..7] -join ',') } else { 'N/A' })"
        }
    }

    Start-Sleep -Seconds 5

    # ===== シナリオ4: Structure/Format(結合セル・freezePanes・条件付き書式・整形・構造系) =====
    $ops4 = @(
        [ordered]@{ id = 'mergeFull'; op = 'writeRange'; target = 'Sheet1!B2:C3'; values = @(@('merged', 'cell'), @('ok', 'full')) }
        [ordered]@{ id = 'mergePartial'; op = 'writeRange'; target = 'Sheet1!B1:C2'; values = @(@('a', 'b'), @('c', 'd')) }
        [ordered]@{ id = 'freeze'; op = 'freezePanes'; sheet = 'Data'; rows = 1; columns = 1 }
        [ordered]@{ id = 'condfmt'; op = 'conditionalFormat'; target = 'Data!C2:C5'; preset = 'cellValue'; rule = [ordered]@{ operator = 'greaterThan'; formula1 = '12'; fill = '#FFC7CE' } }
        [ordered]@{ id = 'fmt1'; op = 'applyFormat'; target = 'Data!A1:D1'; format = [ordered]@{ bold = $true; borders = 'all' } }
        [ordered]@{ id = 'autofit'; op = 'autofitColumns'; sheet = 'Data' }
        [ordered]@{ id = 'colwidth'; op = 'setColumnWidth'; sheet = 'Data'; columns = 'F'; width = 80 }
        [ordered]@{ id = 'rename1'; op = 'renameSheet'; sheet = 'Errors'; newName = 'ErrorsRenamed' }
        [ordered]@{ id = 'insRows'; op = 'insertRows'; sheet = 'Data'; at = 6; count = 1 }
        [ordered]@{ id = 'insCols'; op = 'insertColumns'; sheet = 'Data'; at = 8; count = 1 }
        [ordered]@{ id = 'delRows'; op = 'deleteRows'; sheet = 'Data'; at = 6; count = 1; confirm = $true }
        [ordered]@{ id = 'delCols'; op = 'deleteColumns'; sheet = 'Data'; at = 8; count = 1; confirm = $true }
        [ordered]@{ id = 'addScratch'; op = 'addSheet'; name = 'ScratchDel' }
        [ordered]@{ id = 'delScratch'; op = 'deleteSheet'; sheet = 'ScratchDel'; confirm = $true }
        [ordered]@{ id = 'c1'; op = 'comment'; text = 'structure/format batch done' }
    )
    $s4 = Invoke-OskScenario -Name 'Structure/Format' -Ops $ops4
    if ($s4) {
        Test-OskOpOk $s4 'mergeFull' '結合セル領域全体を含む範囲への writeRange は成功する'
        $mergePartialR = Test-OskOpError $s4 'mergePartial' 'MERGED_CELL' '結合セルの一部だけ含む範囲への writeRange は MERGED_CELL で失敗する'
        if ($mergePartialR) {
            Test-OskAssert 'MERGED_CELL のヒントにアンカーアドレス(B2)を含む' ($mergePartialR.error.hint -match 'B2') "hint=$($mergePartialR.error.hint)"
        }
        $freezeR = Test-OskOpOk $s4 'freeze' 'freezePanes(rows+columns 同時指定) が成功'
        if ($freezeR) {
            Test-OskAssert 'freezePanes の応答に rows=1, columns=1 が反映' ($freezeR.data.rows -eq 1 -and $freezeR.data.columns -eq 1)
        }
        $condfmtR = Test-OskOpOk $s4 'condfmt' 'conditionalFormat(cellValue) が成功'
        if ($condfmtR) {
            Test-OskAssert 'conditionalFormat の preset が cellValue' ($condfmtR.data.preset -eq 'cellValue')
        }
        $fmt1R = Test-OskOpOk $s4 'fmt1' 'applyFormat(bold+borders) が成功'
        if ($fmt1R) {
            Test-OskAssert 'applyFormat の applied に bold と borders を含む' ((@($fmt1R.data.applied) -contains 'bold') -and (@($fmt1R.data.applied) -contains 'borders'))
        }
        Test-OskOpOk $s4 'autofit' 'autofitColumns が成功'
        $colwidthR = Test-OskOpOk $s4 'colwidth' 'setColumnWidth が成功'
        if ($colwidthR) {
            Test-OskAssert 'setColumnWidth の width が 80' ($colwidthR.data.width -eq 80)
        }
        $renameR = Test-OskOpOk $s4 'rename1' 'renameSheet が成功'
        if ($renameR) {
            Test-OskAssert 'renameSheet の newName が ErrorsRenamed' ($renameR.data.newName -eq 'ErrorsRenamed')
        }
        Test-OskOpOk $s4 'insRows' 'insertRows が成功'
        Test-OskOpOk $s4 'insCols' 'insertColumns が成功'
        Test-OskOpOk $s4 'delRows' 'deleteRows(confirm:true) が成功'
        Test-OskOpOk $s4 'delCols' 'deleteColumns(confirm:true) が成功'
        Test-OskOpOk $s4 'addScratch' 'addSheet(ScratchDel) が成功'
        Test-OskOpOk $s4 'delScratch' 'deleteSheet(confirm:true) が成功'
        Test-OskOpOk $s4 'c1' 'comment が成功'
    }

    Start-Sleep -Seconds 5

    # ===== シナリオ5: Analyze(集計・応用系。テーブル並べ替えが絡むため最後に実行) =====
    $ops5 = @(
        [ordered]@{ id = 'sortT'; op = 'sortTable'; table = 'SalesTable'; keys = @(@{ column = 'Qty'; ascending = $false }) }
        [ordered]@{ id = 'readAfterSort'; op = 'readRange'; target = 'Data!A1:D5'; mode = 'values' }
        [ordered]@{ id = 'filterT'; op = 'filterTable'; table = 'SalesTable'; column = 'Item'; criteria = [ordered]@{ operator = 'contains'; value = 'i' } }
        [ordered]@{ id = 'clearF'; op = 'clearFilters'; table = 'SalesTable' }
        [ordered]@{ id = 'sortR'; op = 'sortRange'; target = 'ErrorsRenamed!A1:A3'; keys = @(@{ column = 1; ascending = $true }) }
        [ordered]@{ id = 'chartBar'; op = 'addChart'; sheet = 'Data'; sourceRange = 'A1:B5'; chartType = 'bar'; title = 'Qty by Item' }
        [ordered]@{ id = 'chartLine'; op = 'addChart'; sheet = 'Data'; sourceRange = 'B1:C5'; chartType = 'line'; title = 'Qty and Price' }
        [ordered]@{ id = 'c2'; op = 'comment'; text = 'analyze batch done' }
    )
    $s5 = Invoke-OskScenario -Name 'Analyze' -Ops $ops5
    if ($s5) {
        Test-OskOpOk $s5 'sortT' 'sortTable が成功'
        $readAfterSortR = Test-OskOpOk $s5 'readAfterSort' 'readRange(ソート後) が成功'
        if ($readAfterSortR) {
            $values = $readAfterSortR.data.values
            Test-OskAssert 'sortTable(Qty降順)後、先頭行が最大Qtyの Gadget' ($values[1][0] -eq 'Gadget' -and $values[1][1] -eq 5) "row1=$($values[1] -join ',')"
            Test-OskAssert 'sortTable(Qty降順)後、最終行が最小Qtyの Gizmo' ($values[4][0] -eq 'Gizmo' -and $values[4][1] -eq 2) "row4=$($values[4] -join ',')"
        }
        $filterTR = Test-OskOpOk $s5 'filterT' 'filterTable(custom contains) が成功'
        if ($filterTR) {
            Test-OskAssert 'filterTable の mode が custom' ($filterTR.data.mode -eq 'custom')
        }
        Test-OskOpOk $s5 'clearF' 'clearFilters が成功'
        Test-OskOpOk $s5 'sortR' 'sortRange が成功'
        $chartBarR = Test-OskOpOk $s5 'chartBar' "addChart(bar -> columnClustered) が成功(実機でエラーにならず生成できることを確認。見た目の目視確認は対象外)"
        if ($chartBarR) {
            Test-OskAssert 'addChart(bar) の chartType が bar' ($chartBarR.data.chartType -eq 'bar')
            Test-OskAssert 'addChart(bar) の name が発行される' (-not [string]::IsNullOrWhiteSpace([string]$chartBarR.data.name))
        }
        $chartLineR = Test-OskOpOk $s5 'chartLine' 'addChart(line) が成功'
        if ($chartLineR) {
            Test-OskAssert 'addChart(line) の chartType が line' ($chartLineR.data.chartType -eq 'line')
        }
        Test-OskOpOk $s5 'c2' 'comment が成功'
    }

    # ---------------------------------------------------------------------
    # 5. 結果集計
    # ---------------------------------------------------------------------

    Write-Host ''
    Write-Host '== 5/5: 結果集計 ==' -ForegroundColor Cyan
    Write-Host "  PASS: $script:Pass  FAIL: $script:Fail"
    if ($script:TimingNotes.Count -gt 0) {
        Write-Host '  実行時間計測:'
        foreach ($note in $script:TimingNotes) {
            Write-Host "    - $note"
        }
    }
    if ($script:ScenarioTransportFailures.Count -gt 0) {
        Write-Host "  疎通失敗シナリオ: $($script:ScenarioTransportFailures -join ', ')" -ForegroundColor Red
    }
    if ($script:FailDetails.Count -gt 0) {
        Write-Host '  FAIL 詳細:' -ForegroundColor Red
        foreach ($f in $script:FailDetails) {
            Write-Host "    $f" -ForegroundColor Red
        }
    }

    if ($script:Fail -eq 0 -and $script:ScenarioTransportFailures.Count -eq 0) {
        Write-Host ''
        Write-Host 'itest 完走: 全シナリオ PASS。' -ForegroundColor Green
        $exitCode = 0
    }
    else {
        Write-Host ''
        Write-Host 'itest 完走: FAIL あり。上記詳細を確認してください。' -ForegroundColor Red
        $exitCode = 1
    }
}
catch {
    Write-Host ''
    Write-Error "itest が例外で中断しました: $($_.Exception.Message)"
    $exitCode = 1
}
finally {
    if (-not $KeepLocalFiles) {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    else {
        Write-Host "ローカル一時ファイルを保持しました: $workDir"
    }

    if (-not $KeepRemoteFiles) {
        if ((Get-Variable -Name Ctx -Scope Script -ErrorAction SilentlyContinue) -and
            (Get-Variable -Name scriptUpload -Scope Local -ErrorAction SilentlyContinue)) {
            Write-Host ''
            Write-Host '== SPO 上のテストファイルを後片付け(ベストエフォート) ==' -ForegroundColor Cyan
            Remove-OskSpoFileBestEffort -DriveId $script:Ctx.DriveId -ItemId $scriptUpload.ItemId -DisplayName $scriptUpload.Path -AccessToken $script:Ctx.AccessToken
        }
        if ((Get-Variable -Name Ctx -Scope Script -ErrorAction SilentlyContinue) -and
            (Get-Variable -Name XlsxUpload -Scope Script -ErrorAction SilentlyContinue)) {
            Remove-OskSpoFileBestEffort -DriveId $script:Ctx.DriveId -ItemId $script:XlsxUpload.ItemId -DisplayName $script:XlsxUpload.Path -AccessToken $script:Ctx.AccessToken
        }
    }
    else {
        Write-Host 'SPO 上のテストファイルを保持しました(-KeepRemoteFiles)。'
    }
}

exit $exitCode
