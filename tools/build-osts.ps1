<#
.SYNOPSIS
    src/meta-ops.ts から osts/meta-ops.osts をローカルに生成する(SPO へのアップロードは
    行わない)。

.DESCRIPTION
    Microsoft Copilot Studio のエージェントが標準コネクタ Excel Online (Business) の
    「スクリプトの実行(ビジネス)」(RunScriptProdV2)を直接呼ぶ本番構成、あるいは開発時の
    Power Automate フロー経由の構成、いずれでも実行するのは本リポジトリ同梱の
    osts/meta-ops.osts である。このスクリプトはその .osts をリポジトリ内に生成・更新する
    (コミット対象)。

    生成ロジックは tools\itest.ps1 の New-OskMetaOpsOstsContent と同じ内容を
    tools\lib\OstsBuilder.ps1 に切り出したものを再利用する(itest.ps1 自体は変更しない)。

    src/meta-ops.ts を変更したら、コミット前に必ずこのスクリプトを再実行して
    osts/meta-ops.osts を最新化すること。tests\osts-sync.test.ts が両者の不一致を
    npm test で検出する。

.PARAMETER MetaOpsPath
    パッケージ対象の TypeScript ソース(既定 <リポジトリルート>\src\meta-ops.ts)。

.PARAMETER OutputPath
    生成先の .osts パス(既定 <リポジトリルート>\osts\meta-ops.osts)。

.EXAMPLE
    .\build-osts.ps1
#>
[CmdletBinding()]
param(
    [string]$MetaOpsPath,
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\OstsBuilder.ps1')

if ([string]::IsNullOrWhiteSpace($MetaOpsPath)) {
    $MetaOpsPath = Join-Path $PSScriptRoot '..\src\meta-ops.ts'
}
$MetaOpsPath = (Resolve-Path -LiteralPath $MetaOpsPath).Path

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $PSScriptRoot '..\osts\meta-ops.osts'
}
$ostsDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $ostsDir)) {
    New-Item -ItemType Directory -Path $ostsDir -Force | Out-Null
}

Write-Host '== meta-ops.osts を生成 ==' -ForegroundColor Cyan
$ostsContent = New-OskMetaOpsOstsContent -MetaOpsPath $MetaOpsPath
[System.IO.File]::WriteAllText($OutputPath, $ostsContent, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "  ソース: $MetaOpsPath"
Write-Host "  生成先: $OutputPath ($((Get-Item -LiteralPath $OutputPath).Length) bytes)"

return [PSCustomObject]@{
    MetaOpsPath = $MetaOpsPath
    OutputPath  = $OutputPath
}
