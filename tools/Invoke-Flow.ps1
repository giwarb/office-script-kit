<#
.SYNOPSIS
    Power Automate の HTTP トリガー(TestFlowEndpoint)に JSON を POST する。

.DESCRIPTION
    トリガーは受け取ったボディの各キーをそのまま Excel Online (Business) の RunScriptProdV2
    アクションに渡し、スクリプトの戻り値を「応答」アクションでそのまま返す構成(変更不可)。
    本ツールはボディ組み立てと HTTP 呼び出し、応答のステータスコード/本文の可視化のみを行う。

    フロー側の実行履歴は見えない前提のため、失敗時も例外を投げずステータスコードと応答本文を
    そのまま返す(診断は呼び出し側/ping-cloud.ps1 が行う)。

    Run script アクションのレート制限(10 秒に 3 回まで)を踏まえ、429 応答時のみ軽くリトライする。

.PARAMETER Source
    RunScriptProdV2 の source(SharePoint サイト URL)。

.PARAMETER Drive
    RunScriptProdV2 の drive(ドキュメントライブラリの drive ID)。

.PARAMETER File
    RunScriptProdV2 の file(ワークブックの drive item ID、または Drive 起点の相対パス)。

.PARAMETER ScriptSource
    RunScriptProdV2 の scriptSource(通常 Source と同じ SharePoint サイト URL)。

.PARAMETER ScriptDrive
    RunScriptProdV2 の scriptDrive(通常 Drive と同じ drive ID)。

.PARAMETER ScriptId
    RunScriptProdV2 の scriptId。.osts の drive item ID をそのまま渡す(2026-08-10 確定。
    `ms-officescript://sharepoint_itemlink/<drive item ID>` 形式は "Script identifier format was
    invalid." で拒否されることを T001 で確認済み)。

.PARAMETER ParameterJson
    RunScriptProdV2 の parameterJson(ScriptParameters に渡す JSON 文字列)。フロー側は
    `@json(coalesce(triggerBody()?['parameterJson'], '{}'))` で JSON パースするため、
    **必ず有効な JSON 文字列**でなければならない(空文字列は `json('')` が失敗するため不可)。
    空/未指定の場合は自動的に `'{}'` に正規化される。

.PARAMETER MaxAttempts
    429 応答時の最大試行回数(既定 3)。

.EXAMPLE
    .\Invoke-Flow.ps1 -Source $ctx.SiteUrl -Drive $ctx.DriveId -File $wb.ItemId `
        -ScriptSource $ctx.SiteUrl -ScriptDrive $ctx.DriveId `
        -ScriptId $script.ItemId `
        -ParameterJson '{"payload":"{\"greeting\":\"hello\"}"}'
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Drive,
    [Parameter(Mandatory)][string]$File,
    [Parameter(Mandatory)][string]$ScriptSource,
    [Parameter(Mandatory)][string]$ScriptDrive,
    [Parameter(Mandatory)][string]$ScriptId,
    [Parameter(Mandatory)][AllowEmptyString()][string]$ParameterJson,
    [int]$MaxAttempts = 3
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')

$settings = Get-OskSettings

# フロー側の RunScriptProdV2 は ScriptParameters を
# @json(coalesce(triggerBody()?['parameterJson'], '{}')) で組み立てる(2026-08-10 確定)。
# coalesce は null にのみフォールバックし、空文字列 '' はそのまま json('') に渡って失敗するため、
# ここで必ず有効な JSON 文字列に正規化する(空/空白なら '{}')。
$effectiveParameterJson = if ([string]::IsNullOrWhiteSpace($ParameterJson)) { '{}' } else { $ParameterJson }
try {
    $null = $effectiveParameterJson | ConvertFrom-Json
}
catch {
    throw "ParameterJson が有効な JSON 文字列ではありません(フロー側の json() 変換が失敗します): $effectiveParameterJson"
}

$bodyObject = [ordered]@{
    source        = $Source
    drive         = $Drive
    file          = $File
    scriptSource  = $ScriptSource
    scriptDrive   = $ScriptDrive
    scriptId      = $ScriptId
    parameterJson = $effectiveParameterJson
}
$bodyJson = $bodyObject | ConvertTo-Json -Compress
$bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($bodyJson)

Write-Verbose "POST body: $bodyJson"

$attempt = 0
$statusCode = $null
$rawContent = $null

while ($true) {
    $attempt++
    $retryAfterHeader = $null
    try {
        $response = Invoke-WebRequest -Method Post -Uri $settings.TestFlowEndpoint `
            -Headers @{ Accept = 'application/json' } -ContentType 'application/json' `
            -Body $bodyBytes -UseBasicParsing
        $statusCode = [int]$response.StatusCode
        $rawContent = [string]$response.Content
    }
    catch {
        if ($_.Exception.Response) {
            $statusCode = [int]$_.Exception.Response.StatusCode
            $rawContent = Get-OskOAuthErrorMessage -ErrorRecord $_
            try {
                $retryAfterHeader = $_.Exception.Response.Headers['Retry-After']
            }
            catch {
                # Retry-After が無い/取得できない場合は既定値を使う。
            }
        }
        else {
            throw "フロー呼び出しに失敗しました(HTTP レベルの例外): $($_.Exception.Message)"
        }
    }

    if ($statusCode -ne 429 -or $attempt -ge $MaxAttempts) {
        break
    }

    $waitSeconds = 4
    if (-not [string]::IsNullOrWhiteSpace($retryAfterHeader)) {
        [int]::TryParse($retryAfterHeader, [ref]$waitSeconds) | Out-Null
    }
    Write-Warning "レート制限(429)。$waitSeconds 秒待機してリトライします($attempt/$MaxAttempts)。"
    Start-Sleep -Seconds $waitSeconds
}

$parsedBody = $null
try {
    if (-not [string]::IsNullOrWhiteSpace($rawContent)) {
        $parsedBody = $rawContent | ConvertFrom-Json
    }
}
catch {
    # 応答が JSON でない場合はそのまま RawBody のみ返す。
}

[PSCustomObject]@{
    StatusCode = $statusCode
    Success    = ($statusCode -ge 200 -and $statusCode -lt 300)
    RawBody    = $rawContent
    Body       = $parsedBody
    Attempts   = $attempt
}
