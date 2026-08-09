<#
.SYNOPSIS
    Microsoft Graph 認証ライブラリ(dot-source 用)。

.DESCRIPTION
    PKCE + 埋め込み WebBrowser サインイン + DPAPI トークンキャッシュ + リフレッシュにより
    Graph アクセストークンを取得する。設定はリポジトリルートの office-script-kit.settings.json
    から読み込み、トークンキャッシュは同ルートの graph-token-cache.json に保存する(いずれも
    gitignore 済で、テナント固有値・トークンはコミット対象に含まれない)。

    呼び出し側スクリプトは先頭で下記のようにこのファイルを dot-source する:
        . (Join-Path $PSScriptRoot 'lib\GraphAuth.ps1')

    公開関数:
        Get-OskRepoRoot        - リポジトリルートの絶対パスを返す
        Get-OskSettings        - office-script-kit.settings.json を読み込み検証して返す
        Get-GraphAccessToken   - Graph アクセストークン(文字列)を返す。-ResetToken でキャッシュ破棄
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# このライブラリ自身のスコープ変数(呼び出し元スクリプトの $PSScriptRoot を汚さない)。
$script:OskGraphAuthLibRoot = $PSScriptRoot
$script:OskScopes = 'https://graph.microsoft.com/.default offline_access'

function Get-OskRepoRoot {
    <#
    .SYNOPSIS
        リポジトリルート(tools\lib の2階層上)の絶対パスを返す。
    #>
    [CmdletBinding()]
    param()

    return (Resolve-Path (Join-Path $script:OskGraphAuthLibRoot '..\..')).Path
}

function Get-OskSettings {
    <#
    .SYNOPSIS
        office-script-kit.settings.json を読み込み、必須キーを検証して返す。

    .DESCRIPTION
        実ファイルはリポジトリルート直下の office-script-kit.settings.json(gitignore 済)。
        書式は office-script-kit.settings.sample.json を参照。
    #>
    [CmdletBinding()]
    param()

    $repoRoot = Get-OskRepoRoot
    $settingsPath = Join-Path $repoRoot 'office-script-kit.settings.json'

    if (-not (Test-Path -LiteralPath $settingsPath -PathType Leaf)) {
        throw "設定ファイルが見つかりません: $settingsPath`n" +
              "office-script-kit.settings.sample.json をコピーして office-script-kit.settings.json を作成し、値を設定してください。"
    }

    try {
        $settings = Get-Content -LiteralPath $settingsPath -Raw | ConvertFrom-Json
    }
    catch {
        throw "設定ファイルの JSON を読み込めません: $settingsPath 詳細: $($_.Exception.Message)"
    }

    $requiredKeys = @('ClientId', 'TenantId', 'SiteHost', 'RedirectUri', 'TestSitePath', 'TestDocumentsLibraryUrl', 'TestFlowEndpoint')
    $missingKeys = @($requiredKeys | Where-Object {
            -not ($settings.PSObject.Properties.Name -contains $_) -or [string]::IsNullOrWhiteSpace([string]$settings.$_)
        })

    if ($missingKeys.Count -gt 0) {
        throw "設定ファイルに必須キーが不足しています($($missingKeys -join ', ')): $settingsPath"
    }

    return $settings
}

function ConvertTo-OskBase64Url {
    param([Parameter(Mandatory)][byte[]]$Bytes)

    return [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

function New-OskRandomBase64Url {
    param([int]$ByteCount = 32)

    $bytes = New-Object byte[] $ByteCount
    $random = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $random.GetBytes($bytes)
    }
    finally {
        $random.Dispose()
    }

    return ConvertTo-OskBase64Url -Bytes $bytes
}

function ConvertFrom-OskQueryString {
    param([Parameter(Mandatory)][string]$UriText)

    try {
        $uri = [Uri]$UriText
    }
    catch {
        throw 'URL を解析できません。ブラウザのアドレスバーの URL 全体を渡してください。'
    }

    $encodedParameters = if (-not [string]::IsNullOrWhiteSpace($uri.Query)) {
        $uri.Query.TrimStart('?')
    }
    else {
        $uri.Fragment.TrimStart('#')
    }

    $result = @{}
    foreach ($pair in $encodedParameters.Split('&', [StringSplitOptions]::RemoveEmptyEntries)) {
        $parts = $pair.Split('=', 2)
        $key = [Uri]::UnescapeDataString($parts[0].Replace('+', ' '))
        $value = if ($parts.Count -eq 2) {
            [Uri]::UnescapeDataString($parts[1].Replace('+', ' '))
        }
        else {
            ''
        }
        $result[$key] = $value
    }

    return $result
}

function Get-OskOAuthErrorMessage {
    param([Parameter(Mandatory)]$ErrorRecord)

    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        return $ErrorRecord.ErrorDetails.Message
    }

    try {
        $response = $ErrorRecord.Exception.Response
        if ($null -ne $response -and $response.GetResponseStream) {
            $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
            try {
                return $reader.ReadToEnd()
            }
            finally {
                $reader.Dispose()
            }
        }
    }
    catch {
        # 元の例外メッセージにフォールバックする。
    }

    return $ErrorRecord.Exception.Message
}

function Save-OskTokenCache {
    param(
        [Parameter(Mandatory)]$TokenResponse,
        [Parameter(Mandatory)][string]$TokenCachePath
    )

    $expiresAtUtc = [DateTimeOffset]::UtcNow.AddSeconds([int]$TokenResponse.expires_in).ToString('o')
    $tokenData = [ordered]@{
        access_token   = [string]$TokenResponse.access_token
        refresh_token  = [string]$TokenResponse.refresh_token
        token_type     = [string]$TokenResponse.token_type
        scope          = [string]$TokenResponse.scope
        expires_at_utc = $expiresAtUtc
    }

    $plainJson = $tokenData | ConvertTo-Json -Compress
    $secureJson = ConvertTo-SecureString -String $plainJson -AsPlainText -Force
    $protectedPayload = ConvertFrom-SecureString -SecureString $secureJson

    $cacheDocument = [ordered]@{
        version    = 1
        protection = 'Windows DPAPI / current user'
        payload    = $protectedPayload
    }
    $cacheDocument | ConvertTo-Json | Set-Content -LiteralPath $TokenCachePath -Encoding UTF8
}

function Read-OskTokenCache {
    param([Parameter(Mandatory)][string]$TokenCachePath)

    if (-not (Test-Path -LiteralPath $TokenCachePath -PathType Leaf)) {
        return $null
    }

    try {
        $cacheDocument = Get-Content -LiteralPath $TokenCachePath -Raw | ConvertFrom-Json
        if ($cacheDocument.version -ne 1 -or [string]::IsNullOrWhiteSpace([string]$cacheDocument.payload)) {
            throw 'トークンキャッシュの形式が不正です。'
        }

        $secureJson = ConvertTo-SecureString -String ([string]$cacheDocument.payload)
        $credential = New-Object System.Management.Automation.PSCredential('token-cache', $secureJson)
        $plainJson = $credential.GetNetworkCredential().Password
        return $plainJson | ConvertFrom-Json
    }
    catch {
        throw "トークンキャッシュを読み込めません。同じ Windows ユーザで実行するか、-ResetToken を指定して再作成してください。詳細: $($_.Exception.Message)"
    }
}

function Show-OskEmbeddedAuthorizationWindow {
    param(
        [Parameter(Mandatory)][string]$AuthorizationUri,
        [Parameter(Mandatory)][string]$CallbackUri,
        [int]$TimeoutSeconds = 300
    )

    # WebBrowser は ActiveX コントロールのため STA スレッドが必要。専用ランスペースを使うことで
    # Windows PowerShell / pwsh のどちらからでも動作する。
    $runspace = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $runspace.ApartmentState = [System.Threading.ApartmentState]::STA
    $runspace.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $powerShell = [PowerShell]::Create()

    try {
        $runspace.Open()
        $powerShell.Runspace = $runspace

        $windowScript = {
            param($SignInUri, $RedirectUri, $TimeoutMilliseconds)

            Add-Type -AssemblyName System.Windows.Forms
            Add-Type -AssemblyName System.Drawing
            [System.Windows.Forms.Application]::EnableVisualStyles()

            $script:CapturedRedirectUri = $null
            $script:AuthorizationWindowError = $null

            function Test-IsOAuthCallback {
                param([Uri]$CandidateUri)

                if ($null -eq $CandidateUri) {
                    return $false
                }

                $candidate = $CandidateUri.AbsoluteUri
                return $candidate.Equals($RedirectUri, [StringComparison]::OrdinalIgnoreCase) -or
                $candidate.StartsWith("$RedirectUri`?", [StringComparison]::OrdinalIgnoreCase) -or
                $candidate.StartsWith("$RedirectUri#", [StringComparison]::OrdinalIgnoreCase)
            }

            function Complete-OAuthCallback {
                param([Uri]$CandidateUri)

                if (-not (Test-IsOAuthCallback -CandidateUri $CandidateUri)) {
                    return $false
                }

                $script:CapturedRedirectUri = $CandidateUri.AbsoluteUri
                $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
                $form.Close()
                return $true
            }

            $form = New-Object System.Windows.Forms.Form
            $form.Text = 'Microsoft sign-in'
            $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
            $form.Size = New-Object System.Drawing.Size(1000, 760)
            $form.MinimumSize = New-Object System.Drawing.Size(700, 520)

            $browser = New-Object System.Windows.Forms.WebBrowser
            $browser.Dock = [System.Windows.Forms.DockStyle]::Fill
            $browser.ScriptErrorsSuppressed = $true
            $browser.IsWebBrowserContextMenuEnabled = $true
            $browser.WebBrowserShortcutsEnabled = $true
            $browser.AllowNavigation = $true
            $form.Controls.Add($browser)

            # 通常の Navigating は nativeclient ページが読み込まれる前に 302 コールバックを検知できる。
            # 他のイベントはブラウザエンジンのタイミング差を吸収するため。
            $browser.add_Navigating({
                    param($sender, $eventArgs)

                    if (Test-IsOAuthCallback -CandidateUri $eventArgs.Url) {
                        $eventArgs.Cancel = $true
                        [void](Complete-OAuthCallback -CandidateUri $eventArgs.Url)
                    }
                })
            $browser.add_Navigated({
                    param($sender, $eventArgs)

                    [void](Complete-OAuthCallback -CandidateUri $eventArgs.Url)
                })
            $browser.add_DocumentCompleted({
                    param($sender, $eventArgs)

                    [void](Complete-OAuthCallback -CandidateUri $eventArgs.Url)
                })

            $timer = New-Object System.Windows.Forms.Timer
            $timer.Interval = $TimeoutMilliseconds
            $timer.add_Tick({
                    $timer.Stop()
                    $script:AuthorizationWindowError = 'OAuth コールバック待機中にタイムアウトしました。'
                    $form.Close()
                })

            $form.add_Shown({
                    $timer.Start()
                    $browser.Navigate($SignInUri)
                })
            $form.add_FormClosed({
                    $timer.Stop()
                    $browser.Stop()
                })

            try {
                [void]$form.ShowDialog()
            }
            finally {
                $timer.Dispose()
                $browser.Dispose()
                $form.Dispose()
            }

            if (-not [string]::IsNullOrWhiteSpace($script:AuthorizationWindowError)) {
                throw $script:AuthorizationWindowError
            }

            return $script:CapturedRedirectUri
        }

        [void]$powerShell.AddScript($windowScript.ToString()).AddArgument($AuthorizationUri).AddArgument($CallbackUri).AddArgument($TimeoutSeconds * 1000)
        $output = @($powerShell.Invoke())
        if ($powerShell.HadErrors) {
            $details = ($powerShell.Streams.Error | ForEach-Object { $_.ToString() }) -join [Environment]::NewLine
            throw "サインインウィンドウでエラーが発生しました: $details"
        }

        $capturedUri = $output | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Last 1
        if ([string]::IsNullOrWhiteSpace([string]$capturedUri)) {
            throw 'サインイン完了前にウィンドウが閉じられました。'
        }

        return [string]$capturedUri
    }
    finally {
        $powerShell.Dispose()
        $runspace.Dispose()
    }
}

function Request-OskTokenInteractively {
    param(
        [Parameter(Mandatory)]$Settings,
        [Parameter(Mandatory)][string]$AuthorizeEndpoint,
        [Parameter(Mandatory)][string]$TokenEndpoint
    )

    $codeVerifier = New-OskRandomBase64Url -ByteCount 32
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $challengeBytes = $sha256.ComputeHash([Text.Encoding]::ASCII.GetBytes($codeVerifier))
    }
    finally {
        $sha256.Dispose()
    }

    $codeChallenge = ConvertTo-OskBase64Url -Bytes $challengeBytes
    $state = New-OskRandomBase64Url -ByteCount 24
    $redirectUri = [string]$Settings.RedirectUri
    $authorizationParameters = [ordered]@{
        client_id             = [string]$Settings.ClientId
        response_type         = 'code'
        redirect_uri          = $redirectUri
        response_mode         = 'query'
        scope                 = $script:OskScopes
        state                 = $state
        code_challenge         = $codeChallenge
        code_challenge_method = 'S256'
    }
    $authorizationQuery = ($authorizationParameters.GetEnumerator() | ForEach-Object {
            '{0}={1}' -f [Uri]::EscapeDataString([string]$_.Key), [Uri]::EscapeDataString([string]$_.Value)
        }) -join '&'
    $authorizationUri = "$AuthorizeEndpoint`?$authorizationQuery"

    Write-Host 'サインイン用の埋め込みウィンドウを開きます。' -ForegroundColor Cyan
    $redirectedUri = Show-OskEmbeddedAuthorizationWindow -AuthorizationUri $authorizationUri -CallbackUri $redirectUri
    $query = ConvertFrom-OskQueryString -UriText $redirectedUri

    if ($query.ContainsKey('error')) {
        $description = if ($query.ContainsKey('error_description')) { $query['error_description'] } else { $query['error'] }
        throw "認可に失敗しました: $description"
    }
    if (-not $query.ContainsKey('code')) {
        throw '認可コードが URL に含まれていません。もう一度実行してください。'
    }
    if (-not $query.ContainsKey('state') -or $query['state'] -ne $state) {
        throw 'OAuth の state が一致しませんでした。安全のため処理を中断しました。'
    }

    try {
        return Invoke-RestMethod -Method Post -Uri $TokenEndpoint -ContentType 'application/x-www-form-urlencoded' -Body @{
            client_id     = [string]$Settings.ClientId
            grant_type    = 'authorization_code'
            code          = $query['code']
            redirect_uri  = $redirectUri
            scope         = $script:OskScopes
            code_verifier = $codeVerifier
        }
    }
    catch {
        $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
        throw "認可コードのトークン交換に失敗しました: $detail"
    }
}

function Request-OskTokenByRefreshToken {
    param(
        [Parameter(Mandatory)]$Settings,
        [Parameter(Mandatory)][string]$TokenEndpoint,
        [Parameter(Mandatory)][string]$RefreshToken
    )

    try {
        return Invoke-RestMethod -Method Post -Uri $TokenEndpoint -ContentType 'application/x-www-form-urlencoded' -Body @{
            client_id     = [string]$Settings.ClientId
            grant_type    = 'refresh_token'
            refresh_token = $RefreshToken
            scope         = $script:OskScopes
        }
    }
    catch {
        $detail = Get-OskOAuthErrorMessage -ErrorRecord $_
        throw "リフレッシュトークンでの更新に失敗しました。期限切れまたは失効している場合は -ResetToken を指定して再サインインしてください。詳細: $detail"
    }
}

function Get-GraphAccessToken {
    <#
    .SYNOPSIS
        Graph アクセストークン(文字列)を返す。

    .PARAMETER ResetToken
        保存済みのトークンキャッシュを破棄し、対話サインインからやり直す。

    .DESCRIPTION
        キャッシュが無ければ PKCE + 埋め込み WebBrowser で対話サインインし、DPAPI で保護して
        リポジトリルートの graph-token-cache.json に保存する。キャッシュがあればリフレッシュ
        トークンで更新する。初回サインイン時はウィンドウが表示され、人間の操作待ちになる
        (既定タイムアウト 300 秒)。
    #>
    [CmdletBinding()]
    param(
        [switch]$ResetToken
    )

    $settings = Get-OskSettings
    $repoRoot = Get-OskRepoRoot
    $tokenCachePath = Join-Path $repoRoot 'graph-token-cache.json'
    $authorizeEndpoint = "https://login.microsoftonline.com/$($settings.TenantId)/oauth2/v2.0/authorize"
    $tokenEndpoint = "https://login.microsoftonline.com/$($settings.TenantId)/oauth2/v2.0/token"

    if ($ResetToken -and (Test-Path -LiteralPath $tokenCachePath)) {
        Remove-Item -LiteralPath $tokenCachePath -Force
        Write-Host 'トークンキャッシュを削除しました。' -ForegroundColor Yellow
    }

    $token = Read-OskTokenCache -TokenCachePath $tokenCachePath
    if ($null -eq $token) {
        $token = Request-OskTokenInteractively -Settings $settings -AuthorizeEndpoint $authorizeEndpoint -TokenEndpoint $tokenEndpoint
        Save-OskTokenCache -TokenResponse $token -TokenCachePath $tokenCachePath
        $token = Read-OskTokenCache -TokenCachePath $tokenCachePath
    }
    else {
        $oldRefreshToken = [string]$token.refresh_token
        $refreshedToken = Request-OskTokenByRefreshToken -Settings $settings -TokenEndpoint $tokenEndpoint -RefreshToken $oldRefreshToken

        # レスポンスにリフレッシュトークンが含まれない(ローテーションされない)場合は古い値を保持する。
        if (-not ($refreshedToken.PSObject.Properties.Name -contains 'refresh_token') -or
            [string]::IsNullOrWhiteSpace([string]$refreshedToken.refresh_token)) {
            $refreshedToken | Add-Member -NotePropertyName refresh_token -NotePropertyValue $oldRefreshToken
        }

        Save-OskTokenCache -TokenResponse $refreshedToken -TokenCachePath $tokenCachePath
        $token = Read-OskTokenCache -TokenCachePath $tokenCachePath
        Write-Verbose 'リフレッシュトークンでアクセストークンを更新しました。'
    }

    return [string]$token.access_token
}
