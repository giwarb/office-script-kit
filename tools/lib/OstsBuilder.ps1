<#
.SYNOPSIS
    dot-source 用ライブラリ。src/meta-ops.ts を実運用実績のある .osts(JSON)本文へ
    パッケージする New-OskMetaOpsOstsContent を提供する。

.DESCRIPTION
    tools\itest.ps1 の同名ローカル関数(New-OskMetaOpsOstsContent)と同じロジックを
    tools\deploy-osts.ps1 から再利用するために切り出したもの。T008(getSheetSchema
    オプトイン化等)と並行作業中の itest.ps1 は変更しない方針のため、itest.ps1 側の
    関数はそのまま残し、本ファイルは内容を複製した独立の実装を持つ(itest.ps1 を
    dot-source して関数を間借りすると、itest.ps1 の変更が deploy-osts.ps1 に無関係な
    副作用を及ぼしかねないため、意図的に非共有にしている)。

    parameterInfo / apiInfo / version の値は docs/TESTING.md「RunScriptProdV2 パラメータの
    受け渡し形式」で実機確定済みの形式(scriptId 引数を持つ main(workbook, payload: string)
    向け)と完全に同じにする。

    ConvertTo-Json は使わない(itest.ps1 の New-OskMetaOpsOstsContent と同じ理由:
    Windows PowerShell 5.1 の ConvertTo-Json は、単一の文字列プロパティが大きい
    (src/meta-ops.ts は約110KB)オブジェクトを -Depth を上げて変換すると出力サイズが
    -Depth にほぼ指数的に比例して膨張するバグがある)。System.Web.Script.Serialization.
    JavaScriptSerializer.Serialize(string) で文字列だけを個別にエスケープし、外枠の
    .osts JSON は文字列連結で組み立てる。
#>

function New-OskMetaOpsOstsContent {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$MetaOpsPath
    )

    if (-not (Test-Path -LiteralPath $MetaOpsPath -PathType Leaf)) {
        throw "src/meta-ops.ts が見つかりません: $MetaOpsPath"
    }
    # -Encoding UTF8 は必須。省略すると Windows PowerShell 5.1 は BOM なし UTF-8
    # ファイルをシステム既定の ANSI コードページ(日本語環境では CP932)として読み込み、
    # 日本語コメントを含む src/meta-ops.ts が文字化けする(tools\itest.ps1 開発時に発見。
    # docs/TESTING.md 参照)。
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
