# Get-WamToken.ps1 — WAM token acquisition (adapted for Teams Bridge)
#
# Dot-source this file to get Get-WamToken.
# Usage:
#   . .\Get-WamToken.ps1
#   $token = Get-WamToken -TokenName "myapi" -ClientId "..." -Scope ".../.default"
#
# LOGIN_HINT resolution (priority order):
#   1. .env file in script dir (LOGIN_HINT=user@microsoft.com)
#   2. Auto-detect from Windows logged-in user (whoami + userdomain)
#   3. No hint (WAM will use OS account)

function Get-WamToken {
    param(
        [string]$TokenName = "default",
        [Parameter(Mandatory)][string]$ClientId,
        [Parameter(Mandatory)][string]$Scope
    )
    $toolScript = Join-Path $PSScriptRoot "WamTokenTool.cs"

    # Cache: ~/.wam-token/tokens/{token-name}.json
    $cacheDir = Join-Path $env:USERPROFILE ".wam-token\tokens"
    $cacheFile = Join-Path $cacheDir "$TokenName.json"

    # Resolve LOGIN_HINT — .env file first, then auto-detect from Windows identity
    $loginHint = $null

    # 1. Check .env in script directory
    $envFile = Join-Path $PSScriptRoot ".env"
    if (Test-Path $envFile) {
        Get-Content $envFile | ForEach-Object {
            if ($_ -match '^\s*LOGIN_HINT\s*=\s*(.+)') { $loginHint = $Matches[1].Trim() }
        }
    }

    # 2. Auto-detect from Windows identity (works on AAD-joined corp machines)
    if (-not $loginHint) {
        try {
            # Try reading UPN from whoami (most reliable on AAD-joined machines)
            $upnInfo = whoami /upn 2>$null
            if ($upnInfo -and $upnInfo -match '@') {
                $loginHint = $upnInfo.Trim()
            }
        } catch { }
    }
    if (-not $loginHint) {
        try {
            # Fallback: construct from username + domain
            $domain = $env:USERDNSDOMAIN
            if ($domain) {
                $loginHint = "$($env:USERNAME)@$domain"
            }
        } catch { }
    }

    # Check cache — return if valid with >120s remaining
    if (Test-Path $cacheFile) {
        $cached = Get-Content $cacheFile -Raw | ConvertFrom-Json
        $now = [int][DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        if (($cached.expires_at - $now) -gt 120) {
            return $cached.token
        }
    }

    # Acquire new token via WAM
    # Copy script to TEMP to avoid repo's global.json / Central Package Management conflicts
    $rawTokenFile = Join-Path $env:TEMP "wam-token-$TokenName.txt"
    if (Test-Path $rawTokenFile) { Remove-Item $rawTokenFile }
    $tempScript = Join-Path $env:TEMP "WamTokenTool.cs"
    Copy-Item $toolScript $tempScript -Force
    $dotnetArgs = @("run", "--file", $tempScript, "--", "-OutputFile=$rawTokenFile", "-ClientId=$ClientId", "-Scope=$Scope")
    if ($loginHint) { $dotnetArgs += "-LoginHint=$loginHint" }
    Start-Process dotnet -ArgumentList $dotnetArgs -WorkingDirectory $env:TEMP
    $timeout = 30; $elapsed = 0
    while ($elapsed -lt $timeout -and !(Test-Path $rawTokenFile)) {
        Start-Sleep -Seconds 1; $elapsed++
    }
    if (!(Test-Path $rawTokenFile)) { throw "WamTokenTool did not produce token file within ${timeout}s" }
    $token = (Get-Content $rawTokenFile -Raw).Trim()
    Remove-Item $rawTokenFile -ErrorAction SilentlyContinue

    # Decode JWT expiry and write structured cache
    $payload = $token.Split('.')[1].Replace('-','+').Replace('_','/')
    $pad = 4 - ($payload.Length % 4)
    if ($pad -ne 4) { $payload += '=' * $pad }
    $json = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload))
    $exp = ($json | ConvertFrom-Json).exp

    if (-not (Test-Path $cacheDir)) { New-Item -ItemType Directory -Path $cacheDir -Force | Out-Null }
    $tmp = Join-Path $cacheDir "$TokenName.tmp"
    @{ token = $token; expires_at = $exp } | ConvertTo-Json | Set-Content $tmp
    Move-Item $tmp $cacheFile -Force
    return $token
}
