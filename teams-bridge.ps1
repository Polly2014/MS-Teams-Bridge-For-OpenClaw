<#
.SYNOPSIS
    Teams ↔ OpenClaw Bridge
    Polls Teams self-chat (48:notes) for messages, forwards to OpenClaw via API,
    and sends the response back to Teams.

.DESCRIPTION
    Uses WAM (Web Account Manager) + Teams Desktop ClientId for zero-Azure-subscription
    Teams access. No Bot registration required. Works on any AAD-joined Windows machine.

    On first run, generates a bridge-config.json with sensible defaults.
    Edit that file to customize behavior — no command-line args needed.

.NOTES
    Prerequisites:
    - Windows 10/11, logged in with corporate Entra ID account
    - .NET 10+ (dotnet --version)
    - OpenClaw installed and gateway running

.EXAMPLE
    pwsh teams-bridge.ps1
    pwsh teams-bridge.ps1 -Debug
#>

param(
    [string]$ConfigFile = "",    # Path to config file; default: bridge-config.json in script dir
    [switch]$Debug
)

$ErrorActionPreference = "Stop"
$scriptDir = $PSScriptRoot

# ── Configuration ────────────────────────────────────────────────────────────

$defaultConfig = [ordered]@{
    # Trigger prefix — messages in self-chat must start with this to be forwarded.
    # Set to "" (empty) to forward ALL messages (no prefix required).
    # Examples: "!", "/ai ", "@bot ", "hey claw "
    prefix          = "!"

    # Seconds between each poll of Teams self-chat.
    pollInterval    = 3

    # Number of recent messages to fetch per poll cycle.
    fetchCount      = 10

    # OpenClaw gateway URL (usually localhost).
    openClawUrl     = "http://127.0.0.1:18789"

    # OpenClaw gateway token. Leave empty to auto-detect from ~/.openclaw/openclaw.json.
    openClawToken   = ""

    # Emoji prepended to bot replies in Teams.
    botEmoji        = "`u{1F99E}"   # 🦞

    # Teams chat ID to poll. "48:notes" is the self-chat (Me).
    teamsChatId     = "48:notes"
}

if (-not $ConfigFile) { $ConfigFile = Join-Path $scriptDir "bridge-config.json" }

function Load-Config {
    if (Test-Path $ConfigFile) {
        try {
            $saved = Get-Content $ConfigFile -Raw | ConvertFrom-Json
            # Merge saved values over defaults (so new fields get defaults automatically)
            $merged = [ordered]@{}
            foreach ($key in $defaultConfig.Keys) {
                $val = $defaultConfig[$key]
                if ($null -ne $saved.$key) { $val = $saved.$key }
                $merged[$key] = $val
            }
            return $merged
        } catch {
            Write-Host "  ⚠️  Config file corrupted, regenerating..." -ForegroundColor Yellow
        }
    }

    # First run — generate config file with defaults
    $json = $defaultConfig | ConvertTo-Json -Depth 3
    Set-Content $ConfigFile -Value $json -Encoding utf8
    Write-Host "  📝 Created $ConfigFile with defaults" -ForegroundColor Cyan
    Write-Host "     Edit it to customize (prefix, interval, emoji, etc.)" -ForegroundColor DarkGray
    return $defaultConfig
}

$config = Load-Config

# Apply config
$Prefix       = $config.prefix
$PollInterval = $config.pollInterval
$FetchCount   = $config.fetchCount
$OpenClawUrl  = $config.openClawUrl
$OpenClawToken = $config.openClawToken
$BotEmoji     = $config.botEmoji
$TeamsChatId  = $config.teamsChatId

# ── Load dependencies ────────────────────────────────────────────────────────

. (Join-Path $scriptDir "Get-WamToken.ps1")
. (Join-Path $scriptDir "Teams-Client.ps1")

# ── Logging ──────────────────────────────────────────────────────────────────

$logDir  = Join-Path $scriptDir "logs"
if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$logFile = Join-Path $logDir "bridge-$(Get-Date -Format 'yyyy-MM-dd').log"

function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Level] $Message"
    switch ($Level) {
        "ERROR" { Write-Host $line -ForegroundColor Red }
        "WARN"  { Write-Host $line -ForegroundColor Yellow }
        "DEBUG" { if ($Debug) { Write-Host $line -ForegroundColor DarkGray } }
        default { Write-Host $line }
    }
    Add-Content -Path $logFile -Value $line -ErrorAction SilentlyContinue
}

# ── State persistence ────────────────────────────────────────────────────────

$stateFile = Join-Path $scriptDir "bridge-state.json"

function Load-State {
    if (Test-Path $stateFile) {
        try { return Get-Content $stateFile -Raw | ConvertFrom-Json }
        catch { Write-Log "Corrupted state file, starting fresh" "WARN" }
    }
    return [PSCustomObject]@{ last_message_id = $null; user_name = $null; user_email = $null }
}

function Save-State {
    param($State)
    $State | ConvertTo-Json | Set-Content $stateFile -Encoding utf8
}

# ── User identity auto-detection ─────────────────────────────────────────────

function Get-CurrentUserInfo {
    $info = @{ name = $env:USERNAME; email = $null }

    try {
        $upn = (whoami /upn 2>$null)
        if ($upn -and $upn -match '@') { $info.email = $upn.Trim() }
    } catch { }
    if (-not $info.email -and $env:USERDNSDOMAIN) {
        $info.email = "$($env:USERNAME)@$($env:USERDNSDOMAIN)"
    }

    # Enrich from Graph /me
    try {
        $graphToken = Get-TeamsGraphToken
        $me = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/me?`$select=displayName,mail,userPrincipalName" `
            -Headers @{ "Authorization" = "Bearer $graphToken" } -TimeoutSec 10
        if ($me.displayName) { $info.name = $me.displayName }
        if ($me.mail) { $info.email = $me.mail }
        elseif ($me.userPrincipalName) { $info.email = $me.userPrincipalName }
    } catch {
        Write-Log "Graph /me lookup failed (non-fatal): $($_.Exception.Message)" "DEBUG"
    }

    return $info
}

# ── OpenClaw gateway token resolution ────────────────────────────────────────

function Resolve-OpenClawToken {
    if ($script:OpenClawToken) { return $script:OpenClawToken }

    if ($env:OPENCLAW_GATEWAY_TOKEN) {
        Write-Log "Gateway token: from env" "DEBUG"
        return $env:OPENCLAW_GATEWAY_TOKEN
    }

    $configPaths = @(
        (Join-Path $env:USERPROFILE ".openclaw\openclaw.json"),
        (Join-Path $env:USERPROFILE ".openclaw\openclaw.json5"),
        (Join-Path $env:USERPROFILE ".openclaw\openclaw.jsonc")
    )
    foreach ($cfgPath in $configPaths) {
        if (Test-Path $cfgPath) {
            try {
                $raw = Get-Content $cfgPath -Raw
                # Strip block comments but leave // inside strings (e.g. https://) alone.
                # Only strip // line-comments when they appear outside of quoted strings.
                $raw = $raw -replace '/\*[\s\S]*?\*/', ''
                $raw = $raw -replace '(?m)^(\s*)//.*$', ''
                $cfg = $raw | ConvertFrom-Json
                $token = $cfg.gateway.auth.token
                if ($token -and $token -ne "__OPENCLAW_REDACTED__") {
                    Write-Log "Gateway token: from $cfgPath" "DEBUG"
                    return $token
                }
            } catch {
                Write-Log "Failed to parse $cfgPath" "DEBUG"
            }
        }
    }

    return $null
}

# ── OpenClaw Chat Completions API ────────────────────────────────────────────

function Invoke-OpenClaw {
    param([string]$Message)

    $body = @{
        model = "openclaw:main"
        messages = @(
            @{ role = "user"; content = $Message }
        )
    } | ConvertTo-Json -Depth 5

    $headers = @{
        "Content-Type"  = "application/json"
        "Authorization" = "Bearer $script:ResolvedToken"
    }

    try {
        $resp = Invoke-RestMethod -Uri "$OpenClawUrl/v1/chat/completions" `
            -Method POST -Headers $headers -Body $body -TimeoutSec 180
        if ($resp.choices -and $resp.choices.Count -gt 0) {
            return $resp.choices[0].message.content
        }
        return $null
    } catch {
        Write-Log "OpenClaw API error: $($_.Exception.Message)" "ERROR"
        return $null
    }
}

# ── Markdown → HTML (Teams-compatible) ───────────────────────────────────────

function Convert-MarkdownToHtml {
    param([string]$Text)
    if (-not $Text) { return "" }

    $Text = $Text -replace '```(\w*)\r?\n([\s\S]*?)```', '<pre>$2</pre>'
    $Text = $Text -replace '\*\*(.+?)\*\*', '<b>$1</b>'
    $Text = $Text -replace '(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)', '<i>$1</i>'
    $Text = $Text -replace '`([^`]+)`', '<code>$1</code>'
    $Text = $Text -replace '(?m)^#{1,3}\s+(.+)$', '<b>$1</b>'
    $Text = $Text -replace '(?m)^[-*]\s+', '• '
    $Text = $Text -replace '(?<!</pre>)\r?\n', '<br>'

    return $Text
}

# ── Main Loop ────────────────────────────────────────────────────────────────

function Start-Bridge {
    param([string]$UserName, [string]$UserEmail)

    $prefixDisplay = if ($Prefix) { "'$Prefix'" } else { "(any message)" }

    Write-Host ""
    Write-Host "  $BotEmoji Teams ↔ OpenClaw Bridge" -ForegroundColor Cyan
    Write-Host "  ─────────────────────────────────" -ForegroundColor DarkGray
    Write-Host "  User           : $UserName ($UserEmail)" -ForegroundColor DarkGray
    Write-Host "  Poll interval  : ${PollInterval}s" -ForegroundColor DarkGray
    Write-Host "  Trigger        : $prefixDisplay" -ForegroundColor DarkGray
    Write-Host "  Chat           : $TeamsChatId" -ForegroundColor DarkGray
    Write-Host "  OpenClaw       : $OpenClawUrl" -ForegroundColor DarkGray
    Write-Host "  Config         : $ConfigFile" -ForegroundColor DarkGray
    Write-Host "  Log            : $logFile" -ForegroundColor DarkGray
    Write-Host "  Ctrl+C to stop" -ForegroundColor DarkGray
    Write-Host ""

    $state = Load-State

    $state | Add-Member -NotePropertyName "user_name"  -NotePropertyValue $UserName  -Force
    $state | Add-Member -NotePropertyName "user_email" -NotePropertyValue $UserEmail -Force

    if (-not $state.last_message_id) {
        $state.last_message_id = [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds().ToString()
        Write-Log "First run — watermark set to now, skipping old messages"
    }
    Save-State $state

    $triggerHint = if ($Prefix) { "send '${Prefix}<message>' in Teams self-chat" } else { "send any message in Teams self-chat" }
    Write-Log "Bridge online — $triggerHint"

    while ($true) {
        try {
            $messages = Get-TeamsMessages -ChatId $TeamsChatId -Count $FetchCount

            $newMsgs = @()
            foreach ($msg in $messages) {
                if (-not $msg.id -or -not $msg.text) { continue }
                if ([string]::Compare($msg.id, $state.last_message_id, [StringComparison]::Ordinal) -le 0) { continue }
                # If prefix is set, require it; if empty, forward everything
                if ($Prefix -and -not $msg.text.TrimStart().StartsWith($Prefix)) { continue }
                $newMsgs += $msg
            }

            if ($newMsgs.Count -gt 0) {
                $maxId = $state.last_message_id
                foreach ($msg in ($newMsgs | Sort-Object { $_.id })) {
                    if ([string]::Compare($msg.id, $maxId, [StringComparison]::Ordinal) -gt 0) {
                        $maxId = $msg.id
                    }

                    # Strip prefix (if set)
                    $prompt = $msg.text.TrimStart()
                    if ($Prefix -and $prompt.StartsWith($Prefix)) {
                        $prompt = $prompt.Substring($Prefix.Length).Trim()
                    }
                    if (-not $prompt) { continue }

                    # Skip our own bot replies (avoid infinite loop)
                    if ($msg.text.StartsWith($BotEmoji)) { continue }

                    Write-Log "📥 $prompt"

                    try {
                        Send-TeamsMessage -ChatId $TeamsChatId -Content "$BotEmoji <i>Thinking...</i>" | Out-Null
                    } catch {
                        Write-Log "Thinking indicator failed: $($_.Exception.Message)" "WARN"
                    }

                    $response = Invoke-OpenClaw -Message $prompt

                    if ($response) {
                        $trimmed = $response.Trim()
                        if ($trimmed -eq "NO_REPLY" -or $trimmed -eq "HEARTBEAT_OK") {
                            Write-Log "📤 (agent returned $trimmed, skipping)"
                            continue
                        }

                        Write-Log "📤 Response: $($response.Length) chars"
                        $html = "$BotEmoji " + (Convert-MarkdownToHtml $response)
                        try {
                            Send-TeamsMessage -ChatId $TeamsChatId -Content $html | Out-Null
                            Write-Log "✅ Sent"
                        } catch {
                            Write-Log "Send failed: $($_.Exception.Message)" "ERROR"
                        }
                    } else {
                        Write-Log "❌ No response" "WARN"
                        try {
                            Send-TeamsMessage -ChatId $TeamsChatId -Content "$BotEmoji ❌ No response from agent" | Out-Null
                        } catch { }
                    }
                }

                $state.last_message_id = $maxId
                Save-State $state
            }
        } catch {
            if ($_.Exception.Message -match "OperationCanceled|cancelled") { break }
            Write-Log "Poll error: $($_.Exception.Message)" "ERROR"
        }

        Start-Sleep -Seconds $PollInterval
    }

    Write-Log "Bridge stopped"
}

# ── Startup ──────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "  Initializing Teams Bridge..." -ForegroundColor Cyan
Write-Host ""

# Step 1: Resolve OpenClaw token
$script:ResolvedToken = Resolve-OpenClawToken
if (-not $script:ResolvedToken) {
    Write-Host "  ❌ Cannot find OpenClaw gateway token." -ForegroundColor Red
    Write-Host ""
    Write-Host "  Checked:" -ForegroundColor DarkGray
    Write-Host "    1. bridge-config.json → openClawToken" -ForegroundColor DarkGray
    Write-Host '    2. $env:OPENCLAW_GATEWAY_TOKEN' -ForegroundColor DarkGray
    Write-Host "    3. ~/.openclaw/openclaw.json → gateway.auth.token" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  Fix: install OpenClaw and run 'openclaw' first." -ForegroundColor Yellow
    exit 1
}
Write-Host "  ✓ OpenClaw gateway token loaded" -ForegroundColor Green

# Step 2: Warm up Teams tokens
Write-Host "  ⏳ Acquiring Teams tokens (WAM may prompt on first run)..." -ForegroundColor DarkGray
try {
    $null = Get-TeamsCsaToken
    $null = Get-TeamsGraphToken
    Write-Host "  ✓ Teams tokens acquired" -ForegroundColor Green
} catch {
    Write-Host "  ❌ Teams token acquisition failed: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "  Make sure:" -ForegroundColor Yellow
    Write-Host "    - You are logged into Windows with your corporate account" -ForegroundColor DarkGray
    Write-Host "    - .NET 10+ is installed (dotnet --version)" -ForegroundColor DarkGray
    exit 1
}

# Step 3: Auto-detect current user
Write-Host "  ⏳ Detecting user identity..." -ForegroundColor DarkGray
$userInfo = Get-CurrentUserInfo
Write-Host "  ✓ Logged in as: $($userInfo.name) ($($userInfo.email))" -ForegroundColor Green

# Step 4: Verify OpenClaw gateway
Write-Host "  ⏳ Checking OpenClaw gateway..." -ForegroundColor DarkGray
try {
    $null = Invoke-RestMethod -Uri "$OpenClawUrl/health" -TimeoutSec 5
    Write-Host "  ✓ OpenClaw gateway reachable at $OpenClawUrl" -ForegroundColor Green
} catch {
    Write-Host "  ❌ Cannot reach OpenClaw gateway at $OpenClawUrl" -ForegroundColor Red
    Write-Host "  Make sure the gateway is running: openclaw gateway start" -ForegroundColor Yellow
    exit 1
}

# Step 5: Verify /v1/chat/completions endpoint is enabled
Write-Host "  ⏳ Checking chat completions API..." -ForegroundColor DarkGray
try {
    $testBody = '{"model":"openclaw:main","messages":[{"role":"user","content":"ping"}]}'
    $testResp = Invoke-WebRequest -Uri "$OpenClawUrl/v1/chat/completions" `
        -Method POST -Headers @{ "Content-Type" = "application/json"; "Authorization" = "Bearer $script:ResolvedToken" } `
        -Body $testBody -TimeoutSec 30 -ErrorAction Stop
    Write-Host "  ✓ Chat completions API enabled" -ForegroundColor Green
} catch {
    $statusCode = 0
    try { $statusCode = [int]$_.Exception.Response.StatusCode } catch {}
    if ($statusCode -eq 404) {
        Write-Host "  ⚠️  Chat completions API is not enabled. Enabling it now..." -ForegroundColor Yellow
        try {
            openclaw config set "gateway.http.endpoints.chatCompletions.enabled" "true" 2>&1 | Out-Null
            Write-Host "  ⏳ Restarting gateway to apply..." -ForegroundColor DarkGray
            openclaw gateway restart 2>&1 | Out-Null
            Start-Sleep -Seconds 3
            Write-Host "  ✓ Chat completions API enabled and gateway restarted" -ForegroundColor Green
        } catch {
            Write-Host "  ❌ Failed to auto-enable. Run manually:" -ForegroundColor Red
            Write-Host '    openclaw config set "gateway.http.endpoints.chatCompletions.enabled" "true"' -ForegroundColor Cyan
            Write-Host "    openclaw gateway restart" -ForegroundColor Cyan
            exit 1
        }
    } else {
        Write-Host "  ✓ Chat completions API endpoint found" -ForegroundColor Green
    }
}

# Go!
Start-Bridge -UserName $userInfo.name -UserEmail $userInfo.email
