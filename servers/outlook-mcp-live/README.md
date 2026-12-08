# Outlook Live MCP Server (`outlook-live`)

Part of **`microsoft-office-mcp`** by **Fattah Pradipta Kumara** · MIT License.

Native Windows COM automation of **Classic Outlook Desktop** (`Outlook.Application`) — no Azure app registration, no OAuth, no admin consent. Uses the mailbox profile already signed in on your PC.

> **Requires Classic Outlook (`OUTLOOK.EXE`).** The *New Outlook for Windows* (`olk.exe`, WebView2-based) does **not** expose a COM API. In New Outlook, toggle **"New Outlook"** off (top-right) to switch back to Classic.

## Tools (8)

| Tool | Description |
| :--- | :--- |
| `outlook_list_accounts` | List signed-in accounts / profiles |
| `outlook_list_emails` | List recent emails from `inbox`, `sent`, `drafts`, `deleted`, `outbox`, or a sub-folder (with unread filter & preview) |
| `outlook_search_emails` | Search by subject / sender / body |
| `outlook_read_email` | Read full body, recipients, attachment names by `entry_id` |
| `outlook_create_draft` | Create a draft (plain or HTML, attachments) — opens the compose window, **never auto-sends** |
| `outlook_reply_draft` | Create reply / reply-all draft — **never auto-sends** |
| `outlook_list_calendar` | List calendar events in a window (`days_back`/`days_ahead`), incl. recurring items, with `happening_now` flag |
| `outlook_create_meeting_draft` | Create a meeting invite draft (Teams-ready) |

## Notes
- **Locale-proof calendar filtering:** Outlook's `Restrict()` parses dates with the OS locale (e.g. `dd/MM/yyyy` on Indonesian Windows). The server tries multiple date formats and validates every result in Python, with a sorted early-exit scan as a last resort.
- **Safety by design:** nothing is sent automatically; drafts are opened for your review.
- **HTTP bridge port:** `http://127.0.0.1:8768/mcp` (`outlook-mcp-live --transport http --port 8768`).
