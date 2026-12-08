# Changelog

All notable changes to this project are documented here.
Format based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/); versions follow [Semantic Versioning](https://semver.org/).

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
