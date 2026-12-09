# Changelog

All notable changes to this project are documented here.
Format based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/); versions follow [Semantic Versioning](https://semver.org/).

## [1.1.0] - 2026-12-09

### Added
- **Lean `-Profile full|live` mode across installer & scripts**:
  - Added `-Profile` (`full` default: **279 total tools**; `live` setting `MCP_LIVE_ONLY=1` on `word-live` and `pptx-live`: **168 total tools**) to `install.ps1`, `scripts/switch-transport.ps1`, `scripts/lib/Clients.ps1`, `scripts/print-config.ps1`, and `scripts/start-http-bridge.ps1` (including `-e MCP_LIVE_ONLY=1` for Claude Code CLI).
  - Updated `scripts/verify_all.py` to test both `full` (**279 tools**: Excel 64, Word 120, PowerPoint 76, Outlook 12, Teams 7) and `live` (**168 tools**: Excel 64, Word 45, PowerPoint 40, Outlook 12, Teams 7) modes (with `--profile both|full|live`) and print per-server and total tool counts.
- **`pptx-live`** (**76** tools in `full`, **40** tools in `live`):
  - Added `ppt_live_list_layouts` (inspects `SlideMaster.CustomLayouts` and multiple `Designs`).
  - Extended `ppt_live_batch_build` with `add_chart`, `format_shape`, and `arrange` operations sharing `apply_shape_effects` and `apply_shape_arrange` helpers.
  - Added `MCP_LIVE_ONLY` support in `ppt_mcp_server.py` to expose only the 39 live COM tools plus `get_server_info` (`40` tools) in `live` mode.
- **`outlook-live`** (**12** tools, up from 8):
  - Added `outlook_list_folders`, `outlook_save_attachments` (with filename/path-traversal sanitization), `outlook_mark_read`, and `outlook_move_email` (mail-folder guarded).
  - Added `mailto:` compose fallback in `outlook_create_draft` when Classic Outlook COM is unavailable (never auto-sends).
- **`teams-live`** (**7** tools, up from 6):
  - Added `teams_list_recent_chats` to extract deduplicated conversation titles, participant names/emails, and Loop/file names from the local Teams v2 cache.

### Changed & Fixed
- **`pptx-live`**:
  - Moved all 39 live COM handlers (including `ppt_screen_capture`) onto a dedicated single-thread STA COM executor (`run_com` / `@offload_com` in `core/ppt_com.py`) with re-entrancy guard, Running Object Table (ROT) fallback for SharePoint/OneDrive/Office 365 monikers, NFC/full-path matching in `find_presentation()`, and clearer modal/busy/disconnected error mapping via `describe_error()`.
  - Added 3-attempt transient clipboard/paste retry in `ppt_live_copy_shapes` and batch `copy_shapes`.
- **`word-live`** (**120** tools in `full`, **45** tools in `live`):
  - Added `suppress_screen_updating` context manager in `word_document_server/core/word_com.py` inside `undo_record()` to eliminate UI flicker and speed up multi-step live COM mutations.
  - Added `MCP_LIVE_ONLY` lean registration in `word_document_server/main.py` (`45` live tools vs `120` full tools).
- **`outlook-live`**:
  - Added dedicated single-thread STA COM executor (`_run_com`) across all 12 async tools for `stdio` and Streamable HTTP thread safety, and switched `outlook_list_emails` / `outlook_search_emails` to fast MAPI `GetTable` queries with graceful `folder.Items` fallback.
- **`teams-live`**:
  - Converted all 7 tools to `async` execution (`httpx.AsyncClient` for webhooks, `asyncio.to_thread` for local cache scans) and upgraded `teams_read_local_cache` with UTF-16LE + Snappy LevelDB decoding, Chromium/V8 noise filtering, and local ISO timestamp conversion.

## [1.0.0] - 2026-12-08

First public release of **microsoft-office-mcp** by Fattah Pradipta Kumara.

### Added
- **`excel-live`** (64 tools): live Excel automation via the `@sbroenne/mcp-server-excel` native binary, installed locally for fast start-up.
- **`word-live`** (120 tools): live Word automation (native Track Changes, single-step undo, threaded comments) based on `word-mcp-live`.
- **`pptx-live`** (75 tools): live PowerPoint automation based on `pptx-mcp-live`, extended with a native builder (`ppt_live_add_shape`, `add_textbox`, `add_table`, `add_chart`, `add_line`, `batch_build`, `get_shape_details`, `duplicate_slide`, `copy_shapes`, `delete_shapes`, `format_text`, `move_resize_shape`) so slides contain editable Office objects instead of pictures.
- **`outlook-live`** (8 tools): Classic Outlook COM server for accounts, mail listing/search/read, drafts and replies (never auto-sent), calendar listing with `happening_now`, and meeting drafts.
- **`teams-live`** (6 tools): zero-admin-consent Teams server with meeting-status detection, Adaptive Card webhook posting, chat/meeting deep-links, and a read-only local cache search.
- **Universal installer** (`install.ps1`, `uninstall.ps1`, `scripts/print-config.ps1`) supporting 17 AI agents with auto-detection and safe config merging (`*.bak-msoffice-mcp` backups).
- **Streamable HTTP bridge** scripts (ports 8765-8769, `127.0.0.1` only) as a fallback when an agent's MCP host cannot see the interactive desktop.
- **`scripts/verify_all.py`**: JSON-RPC `initialize` + `tools/list` check across all five servers.
- Bilingual documentation ([English](./README.md) / [Bahasa Indonesia](./README.id.md)).

### Fixed (during pre-release testing)
- Outlook calendar filtering no longer depends on the OS date format (e.g. `dd/MM/yyyy` on Indonesian Windows).
- Teams meeting detection only inspects `ms-teams.exe` windows and ignores the main app views.
- `pptx-mcp-live` is pinned to `mcp<2` to avoid the `mcp.server.fastmcp` import error introduced by MCP SDK 2.x.
- PowerPoint speaker notes now locate the notes placeholder by type instead of a fixed index.

### Known limitations
- Windows only; requires desktop Office. Outlook tools require **Classic Outlook** (New Outlook has no COM API).
- Teams chat deep-links pre-fill a message but never send it; the local cache reader is best-effort and read-only.
