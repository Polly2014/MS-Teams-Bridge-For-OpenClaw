# 🦞 Teams Bridge for OpenClaw

Talk to your [OpenClaw](https://github.com/openclaw/openclaw) agent directly from Microsoft Teams — **no Azure subscription or Bot registration required**.

## How it works

```
Teams self-chat (Me)
    ↑↓  CSA API (read) / Graph API (write)
    ↑↓  WAM token (Teams Desktop ClientId)
PowerShell Bridge (this script)
    ↑↓  /v1/chat/completions API
OpenClaw Gateway (local)
    ↑↓
Your AI Agent
```

The bridge uses [WAM (Web Account Manager)](https://learn.microsoft.com/en-us/entra/msal/dotnet/acquiring-tokens/desktop-mobile/wam) with the Teams Desktop app's ClientId to access Teams APIs as **your own user** — the same way the Teams desktop client does. No service accounts, no app registrations, no admin consent.

## Prerequisites

| Requirement | Check |
|-------------|-------|
| **Windows 10/11** | AAD/Entra ID joined (corporate machine) |
| **.NET 10+** | `dotnet --version` |
| **OpenClaw** | `openclaw status` (gateway running) |

> **Note:** The script will automatically enable the `/v1/chat/completions` API endpoint and restart the gateway if needed on first run.

## Quick Start

```powershell
git clone https://github.com/<org>/MS-Teams-Bridge-For-OpenClaw
cd MS-Teams-Bridge-For-OpenClaw
pwsh teams-bridge.ps1
```

That's it. The script:
1. ✅ Reads the OpenClaw gateway token from `~/.openclaw/openclaw.json` automatically
2. ✅ Acquires Teams tokens via WAM (may pop up a login window on first run)
3. ✅ Detects your identity from Graph API (`/me`)
4. ✅ Starts polling your Teams self-chat

Then in Teams, open your self-chat (**Me** / **自聊**) and type:

```
!hello
!what's the weather today?
!帮我写个 Python 脚本
```

## Configuration

On first run, the script generates a `bridge-config.json` with sensible defaults:

```json
{
  "prefix": "!",
  "pollInterval": 3,
  "fetchCount": 10,
  "openClawUrl": "http://127.0.0.1:18789",
  "openClawToken": "",
  "botEmoji": "🦞",
  "teamsChatId": "48:notes"
}
```

Edit this file to customize. Changes take effect on next restart.

| Field | Default | Description |
|-------|---------|-------------|
| `prefix` | `!` | Message prefix to trigger the bridge. Set `""` to forward all messages. |
| `pollInterval` | `3` | Seconds between polls |
| `fetchCount` | `10` | Messages to fetch per poll |
| `openClawUrl` | `http://127.0.0.1:18789` | OpenClaw gateway URL |
| `openClawToken` | `""` | Gateway token (empty = auto-detect from `~/.openclaw/openclaw.json`) |
| `botEmoji` | `🦞` | Emoji prepended to bot replies |
| `teamsChatId` | `48:notes` | Teams chat to poll (`48:notes` = self-chat) |

### Examples

```json
// Forward all messages (no prefix)
{ "prefix": "" }

// Use a different trigger
{ "prefix": "/ai " }

// Slower polling, custom emoji
{ "pollInterval": 5, "botEmoji": "🤖" }
```

## Files

| File | Description |
|------|-------------|
| `teams-bridge.ps1` | Main bridge script |
| `bridge-config.json` | User config (auto-generated on first run, git-ignored) |
| `Get-WamToken.ps1` | WAM token acquisition helper |
| `WamTokenTool.cs` | .NET WAM authentication tool |
| `Teams-Client.ps1` | Teams CSA/Graph API client |
| `logs/` | Daily log files (auto-created) |
| `bridge-state.json` | Poll watermark (auto-created) |

## How Authentication Works

```
Windows Login (Entra ID)
    → WAM (Web Account Manager)
        → MSAL with Teams Desktop ClientId (1fec8e78-...)
            → CSA token (read chats/messages)
            → Graph token (send messages, user info)
```

Two token scopes are used:

| Token | Scope | Purpose |
|-------|-------|---------|
| **CSA** | `chatsvcagg.teams.microsoft.com/.default` | Read messages from self-chat |
| **Graph** | `graph.microsoft.com/.default` | Send messages, get user profile |

Tokens are cached at `~/.wam-token/tokens/` and auto-refreshed when expired.

## Limitations

- **Self-chat only** — messages are polled from `48:notes` (your own "Me" chat)
- **Polling delay** — ~3 second latency (not push-based)
- **Windows only** — WAM requires Windows with Entra ID join
- **Single user** — each person runs their own bridge instance
- **Token lifetime** — WAM tokens expire in ~1 hour, auto-refreshed silently

## Acknowledgements

WAM token acquisition and Teams client code adapted from [SWAT](https://github.com/m365core-msai/swat) (Specialized Workforce for Automated Tasking).

## License

MIT
