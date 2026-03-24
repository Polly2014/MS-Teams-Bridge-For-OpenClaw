# Teams-Client.ps1 — Dot-source this for all Teams interaction functions
# Depends on: Get-WamToken.ps1 (wam-token skill)

# ── Config ───────────────────────────────────────────────────────────────────

$script:TeamsCsaBase    = "https://teams.microsoft.com/api/csa/api/v1"
$script:TeamsSelfChatId = "48:notes"
$script:TeamsContactDir = Join-Path $env:USERPROFILE ".teams-client"
if (-not (Test-Path $script:TeamsContactDir)) { New-Item -ItemType Directory -Path $script:TeamsContactDir -Force | Out-Null }
$script:TeamsContactMapFile = Join-Path $script:TeamsContactDir "contacts.json"

# ── Token Wrappers ───────────────────────────────────────────────────────────

function Get-TeamsCsaToken {
    Get-WamToken -TokenName "teams-csa" `
        -ClientId "1fec8e78-bce4-4aaf-ab1b-5451cc387264" `
        -Scope "https://chatsvcagg.teams.microsoft.com/.default"
}

function Get-TeamsGraphToken {
    Get-WamToken -TokenName "teams-graph" `
        -ClientId "1fec8e78-bce4-4aaf-ab1b-5451cc387264" `
        -Scope "https://graph.microsoft.com/.default"
}

# ── Internal Helpers ─────────────────────────────────────────────────────────

function _FormatTime {
    param($t)
    if (-not $t) { return "" }
    if ($t -is [datetime]) { return $t.ToString("yyyy-MM-dd HH:mm:ss") }
    if ($t -is [string])   { return $t.Substring(0, [Math]::Min(19, $t.Length)).Replace('T', ' ') }
    return "$t"
}

function _StripHtml {
    param([string]$Html)
    if (-not $Html) { return "" }
    return [System.Web.HttpUtility]::HtmlDecode(($Html -replace '<[^>]+>','')).Trim()
}

# ── Contact Map ──────────────────────────────────────────────────────────────
# Persistent mapping at ~/.teams-client/contacts.json
# displayName → { chatId, objectId, email, upn }

function Get-TeamsContactMap {
    if (Test-Path $script:TeamsContactMapFile) {
        $map = @{}
        $json = Get-Content $script:TeamsContactMapFile -Raw | ConvertFrom-Json
        $json.PSObject.Properties | ForEach-Object { $map[$_.Name] = $_.Value }
        return $map
    }
    return @{}
}

function Save-TeamsContactMap {
    param([hashtable]$Map)
    $Map | ConvertTo-Json -Depth 3 | Out-File $script:TeamsContactMapFile -Encoding utf8
}

function Add-TeamsContact {
    param(
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][string]$ChatId,
        [string]$ObjectId,
        [string]$Email,
        [string]$Upn
    )
    $map = Get-TeamsContactMap
    $map[$DisplayName] = @{ chatId = $ChatId; objectId = $ObjectId; email = $Email; upn = $Upn }
    Save-TeamsContactMap $map
    Write-Host "Added contact: $DisplayName → $ChatId"
}

# ── Contact Resolution ───────────────────────────────────────────────────────

function Find-TeamsChatId {
    <#
    .SYNOPSIS
    Resolve a name, alias, or email to a chat ID.
    Accepts: display name ("Jane Doe"), alias ("janedoe"), or email ("janedoe@microsoft.com").
    Flow: self-check → contact map → Graph /users → Graph People search.
    #>
    param([Parameter(Mandatory)][string]$Name)

    # 1. Self-chat detection — alias or email matches current user
    $nameLower = $Name.ToLower()
    $userAlias = $env:USERNAME.ToLower()
    if ($nameLower -eq $userAlias -or $nameLower -eq "$userAlias@microsoft.com") {
        return $script:TeamsSelfChatId
    }

    # 2. Check local contact map — match by display name, alias, or email
    $map = Get-TeamsContactMap
    foreach ($key in $map.Keys) {
        $c = $map[$key]
        if ($key -ieq $Name -or $c.email -ieq $nameLower -or $c.upn -ieq $nameLower -or
            ($c.email -and ($c.email -split '@')[0] -ieq $nameLower) -or
            ($c.upn -and ($c.upn -split '@')[0] -ieq $nameLower)) {
            return $c.chatId
        }
    }
    # Partial display name match
    $partialMatch = $map.Keys | Where-Object { $_ -like "*$Name*" } | Select-Object -First 1
    if ($partialMatch) { return $map[$partialMatch].chatId }

    # 3. Graph user lookup → construct 1:1 chat ID
    $graphToken = Get-TeamsGraphToken
    $graphHeaders = @{ "Authorization" = "Bearer $graphToken" }
    $user = $null

    # 3a. Try direct /users lookup (UPN or alias@domain)
    $upnQuery = if ($nameLower -match '@') { $nameLower } else { "$nameLower@microsoft.com" }
    try {
        $user = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$upnQuery`?`$select=id,displayName,userPrincipalName,mail" -Headers $graphHeaders -ErrorAction Stop
    } catch {
        if ($_.Exception.Response.StatusCode -ne 404) { Write-Warning "Graph /users lookup failed: $($_.Exception.Message)" }
    }

    # 3b. Fall back to People search (display name / fuzzy match)
    if (-not $user) {
        try {
            $encoded = [uri]::EscapeDataString($Name)
            $people = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/me/people?`$search=%22$encoded%22&`$select=displayName,userPrincipalName&`$top=1" -Headers $graphHeaders -ErrorAction Stop
            if ($people.value.Count -gt 0 -and $people.value[0].userPrincipalName) {
                $upn = $people.value[0].userPrincipalName
                $user = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$upn`?`$select=id,displayName,userPrincipalName,mail" -Headers $graphHeaders -ErrorAction Stop
            }
        } catch {
            if ($_.Exception.Response.StatusCode -ne 404) { Write-Warning "Graph People search failed: $($_.Exception.Message)" }
        }
    }

    if ($user) {
        # Get own objectId — reuse $map from step 2
        $myAlias = $env:USERNAME
        $myId = $null
        if ($map.ContainsKey($myAlias)) { $myId = $map[$myAlias].objectId }
        if (-not $myId) {
            $me = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/me?`$select=id,displayName,userPrincipalName,mail" -Headers $graphHeaders
            $myId = $me.id
            $map[$myAlias] = @{ chatId = $script:TeamsSelfChatId; objectId = $me.id; email = $me.mail; upn = $me.userPrincipalName }
        }
        # Construct 1:1 chat ID — GUIDs sorted lexicographically
        $ids = @($myId, $user.id) | Sort-Object
        $chatId = "19:$($ids[0])_$($ids[1])@unq.gbl.spaces"
        $map[$user.displayName] = @{ chatId = $chatId; objectId = $user.id; email = $user.mail; upn = $user.userPrincipalName }
        Save-TeamsContactMap $map
        Write-Host "Added contact: $($user.displayName) → $chatId"
        return $chatId
    }

    Write-Warning "No user found for '$Name'"
    return $null
}

# ── Slim Parsers ─────────────────────────────────────────────────────────────
# Strip CSA response bloat, keep only what matters for LLM context

function ConvertTo-SlimChat {
    <#
    .SYNOPSIS  Extract essential fields from a CSA chat object.
    #>
    param([Parameter(ValueFromPipeline)]$Chat)
    process {
        $lastMsgText = $null
        $lastTime = $null
        if ($Chat.lastMessage) {
            $lastMsgText = (_StripHtml $Chat.lastMessage.content)
            if ($lastMsgText.Length -gt 80) { $lastMsgText = $lastMsgText.Substring(0, 80) + "..." }
            $lastTime = _FormatTime $Chat.lastMessage.composeTime
        }
        @{
            id        = $Chat.id
            title     = $Chat.title
            type      = if ($Chat.members.Count -eq 2) { "1:1" } else { "group($($Chat.members.Count))" }
            members   = ($Chat.members | ForEach-Object { $_.displayName }) -join ", "
            lastMsg   = $lastMsgText
            lastTime  = $lastTime
        }
    }
}

function ConvertTo-SlimMessage {
    <#
    .SYNOPSIS  Extract essential fields from a CSA message object.
    Strips HTML tags from content, drops unnecessary metadata.
    #>
    param([Parameter(ValueFromPipeline)]$Msg)
    process {
        if ($Msg.messageType -eq "ThreadActivity/MemberJoined" -or
            $Msg.messageType -eq "ThreadActivity/MemberLeft" -or
            $Msg.messageType -eq "ThreadActivity/TopicUpdate" -or
            $Msg.type -eq "ThreadActivity") {
            return  # Skip system messages
        }
        $plain = _StripHtml $Msg.content
        if (-not $plain) { return }  # Skip empty
        @{
            id     = $Msg.id
            from   = $Msg.imDisplayName
            time   = _FormatTime $Msg.composeTime
            text   = $plain
        }
    }
}

# ── High-Level Operations ────────────────────────────────────────────────────

function Get-TeamsMessages {
    <#
    .SYNOPSIS  Get recent messages from a chat. Returns slim objects.
    .PARAMETER ChatId   Thread ID, or a display name to auto-resolve.
    .PARAMETER Count    Number of messages (default 10).
    #>
    param(
        [Parameter(Mandatory)][string]$ChatId,
        [int]$Count = 10
    )
    if ($ChatId -notmatch '^(8|19|28|48):') {
        $ChatId = Find-TeamsChatId -Name $ChatId
        if (-not $ChatId) { return @() }
    }
    $token = Get-TeamsCsaToken
    $h = @{ "Authorization" = "Bearer $token"; "Accept" = "application/json" }
    $resp = Invoke-WebRequest -Uri "$($script:TeamsCsaBase)/chats/$ChatId/messages?pageSize=$Count" `
        -Headers $h -UseBasicParsing
    $data = $resp.Content | ConvertFrom-Json
    $messages = if ($data.messages) { $data.messages } else { $data }
    $slim = $messages | ConvertTo-SlimMessage | Where-Object { $_ }
    $slim = @($slim | Sort-Object { $_.time })
    if ($slim.Count -gt $Count) { $slim = $slim[-$Count..-1] }
    $slim
}

function Send-TeamsMessage {
    <#
    .SYNOPSIS  Send a message to a chat via Graph API.
    .PARAMETER ChatId   Thread ID, or a display name to auto-resolve.
    .PARAMETER Content  Message text (plain text or HTML).
    #>
    param(
        [Parameter(Mandatory)][string]$ChatId,
        [Parameter(Mandatory)][string]$Content
    )
    if ($ChatId -notmatch '^(8|19|28|48):') {
        $ChatId = Find-TeamsChatId -Name $ChatId
        if (-not $ChatId) { throw "Cannot resolve chat for '$ChatId'" }
    }
    $token = Get-TeamsGraphToken
    $h = @{ "Authorization" = "Bearer $token"; "Content-Type" = "application/json" }
    $body = @{ body = @{ contentType = "html"; content = $Content } } | ConvertTo-Json
    $result = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/chats/$ChatId/messages" `
        -Method POST -Headers $h -Body $body
    @{ id = $result.id; chatId = $ChatId; status = "sent" }
}

function Get-TeamsRecentChats {
    <#
    .SYNOPSIS  List recent chats with slim output, sorted by last message time (newest first).
    .PARAMETER Count  Number of chats to return (default 10).
    .NOTES  CSA ignores pageSize for chat list (returns all 2000+).
            This function fetches all, sorts by lastMessage time, takes top $Count.
            Results are cached to contact map for future lookups.
    #>
    param([int]$Count = 10)
    $token = Get-TeamsCsaToken
    $resp = Invoke-WebRequest -Uri "$($script:TeamsCsaBase)/teams/users/me/chats?pageSize=50" `
        -Headers @{ "Authorization" = "Bearer $token" } -UseBasicParsing
    $chats = $resp.Content | ConvertFrom-Json

    # Sort by last message time descending, take top N
    $sorted = $chats | Sort-Object {
        if ($_.lastMessage -and $_.lastMessage.composeTime) { $_.lastMessage.composeTime } else { "1970-01-01" }
    } -Descending | Select-Object -First $Count

    # Cache 1:1 contacts we discover
    $map = Get-TeamsContactMap

    $selfUpn = "$($env:USERNAME.ToLower())@microsoft.com"
    $results = @()
    foreach ($c in $sorted) {
        $results += ($c | ConvertTo-SlimChat)

        # Auto-cache 1:1 contacts (with UPN), skip self
        if ($c.members.Count -eq 2) {
            foreach ($m in $c.members) {
                if ($m.userPrincipalName -and $m.userPrincipalName.ToLower() -eq $selfUpn) { continue }
                if (-not $map.ContainsKey($m.displayName)) {
                    $map[$m.displayName] = @{ chatId = $c.id; objectId = $m.objectId; email = $m.email; upn = $m.userPrincipalName }
                }
            }
        }
    }

    if ($map.Count -gt 0) {
        Save-TeamsContactMap $map
    }

    $results
}
