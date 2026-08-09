<#
.SYNOPSIS
    SPO のサイト ID と「ドキュメント」ライブラリの drive ID を解決する。

.DESCRIPTION
    settings の SiteHost + TestSitePath で指定されたサイトを Graph で解決し、既定のドキュメント
    ライブラリ(Documents / ドキュメント)の drive ID を取得して返す。RunScriptProdV2 に渡す
    source / drive パラメータの値を得るために使う。

.PARAMETER AccessToken
    既に取得済みの Graph アクセストークンを渡す場合に指定する(省略時は内部で取得する。
    複数スクリプトから連続で呼び出す場合はトークンを使い回すことでサインイン/リフレッシュの
    回数を減らせる)。

.EXAMPLE
    .\Get-SpoContext.ps1

.EXAMPLE
    $ctx = .\Get-SpoContext.ps1
    $ctx.SiteId, $ctx.DriveId, $ctx.SiteUrl
#>
[CmdletBinding()]
param(
    [string]$AccessToken
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')

$settings = Get-OskSettings
if ([string]::IsNullOrWhiteSpace($AccessToken)) {
    $AccessToken = Get-GraphAccessToken
}

$headers = @{
    Authorization = "Bearer $AccessToken"
    Accept        = 'application/json'
}

$siteUri = "https://graph.microsoft.com/v1.0/sites/$($settings.SiteHost):$($settings.TestSitePath)?`$select=id,displayName,webUrl"
try {
    $site = Invoke-RestMethod -Method Get -Uri $siteUri -Headers $headers
}
catch {
    $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
    throw "サイトの解決に失敗しました($($settings.SiteHost)$($settings.TestSitePath)): $detail"
}

$drivesUri = "https://graph.microsoft.com/v1.0/sites/$($site.id)/drives?`$select=id,name,webUrl,driveType"
try {
    $drives = Invoke-RestMethod -Method Get -Uri $drivesUri -Headers $headers
}
catch {
    $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
    throw "ドキュメントライブラリ一覧の取得に失敗しました: $detail"
}

# 既定の「ドキュメント」ライブラリは名前が "Documents"(既定言語=英語)または "ドキュメント"
# (既定言語=日本語)になる。テナントの表示言語に依存するため両対応する。
$documentsDrive = $drives.value | Where-Object { $_.name -eq 'Documents' -or $_.name -eq 'ドキュメント' } | Select-Object -First 1
if ($null -eq $documentsDrive) {
    $names = ($drives.value | ForEach-Object { $_.name }) -join ', '
    throw "既定のドキュメントライブラリが見つかりません。サイト: $($settings.SiteHost)$($settings.TestSitePath) 検出された drive: $names"
}

[PSCustomObject]@{
    SiteId      = [string]$site.id
    SiteUrl     = [string]$site.webUrl
    DriveId     = [string]$documentsDrive.id
    DriveName   = [string]$documentsDrive.name
    AccessToken = $AccessToken
}
