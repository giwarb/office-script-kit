<#
.SYNOPSIS
    ローカルファイルを SPO の Documents ライブラリへアップロードする。

.DESCRIPTION
    指定した drive の指定パス(既定 "office-script-kit" フォルダ配下)へローカルファイルを
    PUT アップロードし、アップロードされた drive item の ID 等を返す。中間フォルダが無ければ
    作成する(既存の場合はそのまま使う)。

    4MB を超えるファイルは Graph の単純アップロード API では扱えない(アップロードセッションが
    必要)。本ツールは疎通確認用の小さいテストファイル(.osts / 最小 .xlsx)を想定しており、
    単純アップロードのみ実装する。

.PARAMETER LocalPath
    アップロードするローカルファイルのパス。

.PARAMETER DriveId
    アップロード先の drive ID(Get-SpoContext.ps1 の DriveId)。

.PARAMETER RemoteFolder
    Documents ライブラリ内のアップロード先フォルダ(既定 "office-script-kit")。空文字を指定
    するとライブラリ直下にアップロードする。

.PARAMETER RemoteFileName
    アップロード後のファイル名(省略時は LocalPath のファイル名をそのまま使う)。

.PARAMETER AccessToken
    Graph アクセストークン。省略時は内部で取得する。

.EXAMPLE
    .\Publish-SpoFile.ps1 -LocalPath .\hello.osts -DriveId $ctx.DriveId -AccessToken $ctx.AccessToken
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$LocalPath,
    [Parameter(Mandatory)][string]$DriveId,
    [string]$RemoteFolder = 'office-script-kit',
    [string]$RemoteFileName,
    [string]$AccessToken
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')

if (-not (Test-Path -LiteralPath $LocalPath -PathType Leaf)) {
    throw "アップロード対象のファイルが見つかりません: $LocalPath"
}

if ([string]::IsNullOrWhiteSpace($AccessToken)) {
    $AccessToken = Get-GraphAccessToken
}

$headers = @{
    Authorization = "Bearer $AccessToken"
    Accept        = 'application/json'
}

if ([string]::IsNullOrWhiteSpace($RemoteFileName)) {
    $RemoteFileName = Split-Path -Leaf $LocalPath
}

function Confirm-OskFolderExists {
    param(
        [Parameter(Mandatory)][string]$DriveId,
        [Parameter(Mandatory)][string]$FolderPath,
        [Parameter(Mandatory)][hashtable]$Headers
    )

    $segments = $FolderPath.Trim('/').Split('/') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    $currentPath = ''

    foreach ($segment in $segments) {
        $currentPath = if ([string]::IsNullOrWhiteSpace($currentPath)) { $segment } else { "$currentPath/$segment" }
        $encodedPath = [Uri]::EscapeDataString($currentPath) -replace '%2F', '/'
        $checkUri = "https://graph.microsoft.com/v1.0/drives/$DriveId/root:/$encodedPath"

        try {
            Invoke-RestMethod -Method Get -Uri $checkUri -Headers $Headers | Out-Null
            continue
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            if ($statusCode -ne 404) {
                $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
                throw "フォルダの確認に失敗しました ($currentPath): $detail"
            }
        }

        # 404: このセグメントを作成する。親パスは既に確認/作成済み。
        $parentPath = if ($currentPath -eq $segment) { '' } else { $currentPath.Substring(0, $currentPath.Length - $segment.Length - 1) }
        $createUri = if ([string]::IsNullOrWhiteSpace($parentPath)) {
            "https://graph.microsoft.com/v1.0/drives/$DriveId/root/children"
        }
        else {
            $encodedParent = [Uri]::EscapeDataString($parentPath) -replace '%2F', '/'
            "https://graph.microsoft.com/v1.0/drives/$DriveId/root:/${encodedParent}:/children"
        }

        $body = @{
            name                                = $segment
            folder                              = @{}
            '@microsoft.graph.conflictBehavior' = 'fail'
        } | ConvertTo-Json

        try {
            Invoke-RestMethod -Method Post -Uri $createUri -Headers $Headers -ContentType 'application/json' -Body $body | Out-Null
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            # 409(nameAlreadyExists)は競合作成のみで無視できる。それ以外は失敗として扱う。
            if ($statusCode -ne 409) {
                $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
                throw "フォルダの作成に失敗しました ($currentPath): $detail"
            }
        }
    }
}

if (-not [string]::IsNullOrWhiteSpace($RemoteFolder)) {
    Confirm-OskFolderExists -DriveId $DriveId -FolderPath $RemoteFolder -Headers $headers
}

$remotePath = if ([string]::IsNullOrWhiteSpace($RemoteFolder)) { $RemoteFileName } else { "$RemoteFolder/$RemoteFileName" }
$encodedRemotePath = [Uri]::EscapeDataString($remotePath) -replace '%2F', '/'
$uploadUri = "https://graph.microsoft.com/v1.0/drives/$DriveId/root:/${encodedRemotePath}:/content"

$fileBytes = [System.IO.File]::ReadAllBytes($LocalPath)
if ($fileBytes.Length -gt 4MB) {
    throw "ファイルサイズが単純アップロードの上限(4MB)を超えています: $LocalPath ($($fileBytes.Length) bytes)。アップロードセッションは未実装です。"
}

try {
    $uploaded = Invoke-RestMethod -Method Put -Uri $uploadUri -Headers $headers -ContentType 'application/octet-stream' -Body $fileBytes
}
catch {
    $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
    throw "アップロードに失敗しました ($remotePath): $detail"
}

[PSCustomObject]@{
    ItemId   = [string]$uploaded.id
    Name     = [string]$uploaded.name
    Path     = $remotePath
    WebUrl   = [string]$uploaded.webUrl
    DriveId  = $DriveId
}
