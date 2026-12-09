# Microsoft Teams MCP Server (`teams-live`)

Part of **`microsoft-office-mcp`** by **Fattah Pradipta Kumara** · MIT License.

Zero-admin-consent Teams integration for locked-down corporate tenants: no Azure app registration, no Graph OAuth. It combines Windows desktop window inspection, Teams deep-links, Workflow webhooks, and a read-only local cache reader.

## Tools (7)

| Tool | Description |
| :--- | :--- |
| `teams_check_environment` | Detect Teams v2 cache paths and whether `TEAMS_WEBHOOK_URL` is configured |
| `teams_get_meeting_status` | Detect whether you are **currently in a Teams meeting** (inspects live Teams windows; returns `meeting_title`) |
| `teams_post_webhook` | Post an **Adaptive Card** (title, message, facts) to a channel via Workflow / Incoming Webhook (async `httpx.AsyncClient`) |
| `teams_open_chat` | Open a 1:1 / group chat in Teams Desktop with a pre-filled message (`msteams:/l/chat/...`) — you press **Enter** to send |
| `teams_open_meeting` | Open a pre-filled meeting invite (`msteams:/l/meeting/new`) |
| `teams_read_local_cache` | Read-only search of readable **UTF-8 and UTF-16LE** chat / file / meeting snippets from the local Teams v2 IndexedDB LevelDB cache (with Chromium telemetry filtering and local ISO timestamp conversion) |
| `teams_list_recent_chats` | Extract recent **conversation titles**, **participant names/emails**, and **Loop/file names** from the local Teams v2 cache (deduplicated, read-only) |

## Notes
- **Meeting detection:** only windows owned by `ms-teams.exe`, `teams.exe`, or `msteams.exe` are considered; main-app views (Calendar, Chat, Activity, …) are excluded, so any other Teams window title is treated as a meeting/call window. Combine with `outlook_list_calendar` (`happening_now`) for full context.
- **Send safety:** `teams_open_chat` never auto-sends — Teams deep-links only pre-fill the compose box.
- **Webhook:** set `TEAMS_WEBHOOK_URL` (Teams → channel → *Workflows* → *Post to a channel when a webhook request is received*).
- **HTTP bridge port:** `http://127.0.0.1:8769/mcp` (`teams-mcp-live --transport http --port 8769`).
