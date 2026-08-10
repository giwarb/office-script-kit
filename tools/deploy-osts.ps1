<#
.SYNOPSIS
    src/meta-ops.ts を本番用 meta-ops.osts にパッケージし、SPO の固定パスへ配置する。

.DESCRIPTION
    Microsoft Copilot Studio のエージェントが標準コネクタ Excel Online (Business) の
    「スクリプトの実行(ビジネス)」(RunScriptProdV2)を直接呼ぶ構成では、ツール設定時に
    scriptSource / scriptDrive / scriptId を固定値として設定する(作成者が一度だけ行う作業)。
    このスクリプトはその固定値を用意するための配置ツール。

    1. src/meta-ops.ts の内容をそのまま body に埋め込んだ .osts を生成する
       (生成ロジックは tools\itest.ps1 の New-OskMetaOpsOstsContent と同じ内容を
       tools\lib\OstsBuilder.ps1 に切り出したものを再利用する。itest.ps1 自体は
       T008 が並行編集中のため変更しない)
    2. Graph 認証(トークンキャッシュ済みが前提。無ければ対話サインイン)を行い、
       SPO のサイト/drive を解決する
    3. .osts を SPO の固定パス(既定 "office-script-kit/meta-ops.osts")へアップロードする
       (同名パスへの再アップロードは PUT による上書きになる。実測では drive item ID は
       再アップロードでも変わらなかった。詳細は tasks/T009-skill-md/report.md 参照)
    4. Copilot Studio のツール設定にそのまま貼れる値(scriptSource / scriptDrive /
       scriptId、および参考として workbook 側の source / drive の候補値)を表示する

.PARAMETER RemoteFolder
    SPO Documents ライブラリ内のアップロード先フォルダ(既定 "office-script-kit")。

.PARAMETER RemoteFileName
    アップロード後のファイル名(既定 "meta-ops.osts")。

.PARAMETER MetaOpsPath
    パッケージ対象の TypeScript ソース(既定 <リポジトリルート>\src\meta-ops.ts)。

.PARAMETER ResetToken
    Graph の対話サインインをやり直す(トークンキャッシュを破棄する)。

.PARAMETER KeepLocalFile
    生成した一時ローカル .osts ファイルを実行後も残す(既定は削除)。

.EXAMPLE
    .\deploy-osts.ps1

.EXAMPLE
    .\deploy-osts.ps1 -RemoteFolder office-script-kit -RemoteFileName meta-ops.osts
#>
[CmdletBinding()]
param(
    [string]$RemoteFolder = 'office-script-kit',
    [string]$RemoteFileName = 'meta-ops.osts',
    [string]$MetaOpsPath,
    [switch]$ResetToken,
    [switch]$KeepLocalFile
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')
. (Join-Path $PSScriptRoot 'lib\OstsBuilder.ps1')

if ([string]::IsNullOrWhiteSpace($MetaOpsPath)) {
    $MetaOpsPath = Join-Path $PSScriptRoot '..\src\meta-ops.ts'
}
$MetaOpsPath = (Resolve-Path -LiteralPath $MetaOpsPath).Path

$workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("osk-deploy-osts-" + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $workDir -Force | Out-Null
$ostsLocalPath = Join-Path $workDir $RemoteFileName

$exitCode = 1
try {
    Write-Host '== 1/3: meta-ops.osts をローカルに生成 ==' -ForegroundColor Cyan
    $ostsContent = New-OskMetaOpsOstsContent -MetaOpsPath $MetaOpsPath
    [System.IO.File]::WriteAllText($ostsLocalPath, $ostsContent, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "  ソース: $MetaOpsPath"
    Write-Host "  生成先: $ostsLocalPath ($((Get-Item $ostsLocalPath).Length) bytes)"

    Write-Host ''
    Write-Host '== 2/3: Graph 認証 + SPO コンテキスト解決 ==' -ForegroundColor Cyan
    Write-Host '  トークンキャッシュ済みのはず。対話サインインが要求された場合はそのままサインインしてください。'
    $accessToken = Get-GraphAccessToken -ResetToken:$ResetToken
    $ctx = & (Join-Path $PSScriptRoot 'Get-SpoContext.ps1') -AccessToken $accessToken
    Write-Host "  SiteUrl: $($ctx.SiteUrl)"
    Write-Host "  DriveId: $($ctx.DriveId) ($($ctx.DriveName))"

    Write-Host ''
    Write-Host '== 3/3: SPO へアップロード ==' -ForegroundColor Cyan
    $upload = & (Join-Path $PSScriptRoot 'Publish-SpoFile.ps1') -LocalPath $ostsLocalPath -DriveId $ctx.DriveId -AccessToken $ctx.AccessToken -RemoteFolder $RemoteFolder -RemoteFileName $RemoteFileName
    Write-Host "  アップロード完了: $($upload.Path) (itemId=$($upload.ItemId))"

    Write-Host ''
    Write-Host '== 配置結果(Copilot Studio のツール設定にそのまま使う固定値) ==' -ForegroundColor Green
    Write-Host "  scriptSource : $($ctx.SiteUrl)"
    Write-Host "  scriptDrive  : $($ctx.DriveId)"
    Write-Host "  scriptId     : $($upload.ItemId)"
    Write-Host ''
    Write-Host '  (参考) 対象ブックが同じサイト/ライブラリにある場合、workbook 側の source / drive も同じ値が使えます:'
    Write-Host "  source (既定)  : $($ctx.SiteUrl)"
    Write-Host "  drive (既定)   : $($ctx.DriveId)"
    Write-Host ''
    Write-Host "  webUrl: $($upload.WebUrl)"

    $exitCode = 0
}
finally {
    if (-not $KeepLocalFile) {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    else {
        Write-Host ''
        Write-Host "  ローカル一時ファイルを保持しました: $workDir"
    }
}

exit $exitCode
