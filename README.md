# Microsoft Office MCP (`microsoft-office-mcp`)

> **Created & Maintained by Fattah Pradipta Kumara**

Unified, production-grade **Model Context Protocol (MCP)** platform for controlling **live, open Microsoft Office Desktop & Microsoft 365 workflows** on Windows via native **COM Automation** — **100% compatible with SharePoint / OneDrive Live Co-Authoring (AutoSave)** and **100% native editable Office objects** (never flattened static images).

---

## Suite Modules & Roadmap

| Module | Application | Status | Tools | Core Capabilities |
| :--- | :--- | :---: | :---: | :--- |
| **`excel-live`** | Microsoft Excel | **Active** | **64 tools** *(437 ops)* | Live SharePoint workbooks, formulas & diagnostics, **PivotTables & Slicers**, **Power Query**, **Data Model / DAX**, Charts, Conditional Formatting, VBA, Python in Excel (`=PY()`), sheet screenshots. |
| **`word-live`** | Microsoft Word | **Active** | **120 tools** | Live in-place editing, **Native Word Tracked Changes** (mapped to author name & initials), **Single `Ctrl+Z` (`UndoRecord`)**, Threaded Comments, complex tables, equations, layout diagnostics. |
| **`pptx-live`** | Microsoft PowerPoint | **Active** *(Enhanced)* | **75 tools** *(37 Live COM)* | **100% Native Editable Shapes, TextBoxes, Rich Multi-Run Text, Tables, Lines/Arrows, & Charts**, `CustomLayout` / Slide Master inheritance, visual shape DNA inspector (`ppt_live_get_shape_details`), atomic batch slide builder (`ppt_live_batch_build`), live slide image export. |
| **`outlook-live`** | Microsoft Outlook | *Planned (Phase 2)* | *Roadmap* | Live Outlook Desktop COM & Graph bridge: inbox triage, smart email drafting, attachment handling, calendar scheduling, meeting invites, & thread summarization. |
| **`teams-live`** | Microsoft Teams | *Planned (Phase 3)* | *Roadmap* | Microsoft Teams collaboration bridge: channel & chat messaging, Adaptive Cards, meeting transcripts/action-items sync with Word/PowerPoint/Excel. |
| **Current Total** | **Excel + Word + PPT** | **Production Ready** | **259 tools** | **`<100ms` local native binaries (zero `npx`/`uvx` cold-start lag)** |

---

## 1-Click Installation (Windows 10 / 11)

### Prerequisites
- **Windows 10 or 11** with **Microsoft Office Desktop** (Excel, Word, PowerPoint 2016 / 2019 / 2021 / Microsoft 365).
- Internet connection during installation (`install.ps1` automatically handles `Node.js`, `uv`, and isolated `Python 3.12` virtual environments).

### Quick Install via PowerShell

```powershell
git clone https://github.com/<YOUR_GITHUB_USERNAME>/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

#### Custom Author & Multi-Client Registration
```powershell
# Set custom author name/initials for Word Tracked Changes & register across Antigravity + Claude Desktop + Cursor:
.\install.ps1 -Author "Fattah Pradipta Kumara" -Initials "FPK" -Client all
```
- `-Client`: `antigravity` *(default: `~/.gemini/config/mcp_config.json`)*, `claude` *(`%APPDATA%\Claude\claude_desktop_config.json`)*, `cursor` *(`~/.cursor/mcp.json`)*, or `all`.
- **Safe Merge (BOM-less UTF-8):** `install.ps1` merges `excel-live`, `word-live`, and `pptx-live` into your existing `mcpServers` config without deleting any other MCP servers, compatible with both Windows PowerShell 5.1 and PowerShell 7+.

After installation finishes (`ALL 3 LIVE OFFICE MCP SERVERS PASSED — 259 TOTAL TOOLS READY`), reload MCP servers in Antigravity via **Additional Options (`...`) > MCP Servers** (or restart your AI client).

---

## Paste-into-Antigravity Setup Prompt (For New Devices)

Setting up another Windows laptop directly through Antigravity chat? Open [ANTIGRAVITY_PROMPT.md](./ANTIGRAVITY_PROMPT.md) and paste the prompt directly into Antigravity.

---

## Exclusive PowerPoint Native Builder Engine (`servers/pptx-mcp-live/tools/live_builder_tools.py`)

Standard PowerPoint MCP servers only create shapes/tables on closed files via `python-pptx`, forcing live sessions to fall back to non-editable pictures. `microsoft-office-mcp` extends `pptx-mcp-live` with **12 native Windows COM builder tools**:

1. `ppt_live_get_shape_details` — Extracts exact `#RRGGBB` fills, borders, corner radius adjustments, font families/sizes/colors, margins, and alignments from any existing slide so new slides match corporate templates 1:1.
2. `ppt_live_duplicate_slide` & `ppt_live_add_slide(copy_layout_from_slide=...)` — Clones slides or inherits exact `CustomLayout` / `SlideMaster` vectors.
3. `ppt_live_delete_shapes` — Bulk-deletes shapes by name/index or clears a duplicated slide while preserving master header/footer shapes (`keep_names`).
4. `ppt_live_copy_shapes` — Copies native vector logos, headers, or grouped shapes across slides preserving exact coordinates.
5. `ppt_live_add_shape` — 34 AutoShape presets (`rounded_rectangle`, `pill`, `oval`, `chevron`, `diamond`, arrows, callouts) with size-normalized `corner_radius_pt`, gradients, shadows, and multi-run rich text (`runs`).
6. `ppt_live_add_textbox` — Native textboxes with multi-run rich styling (`bold`, `color`, `size`, `font` per word/phrase), paragraph spacing, and locked dimensions (`AutoSize=0`).
7. `ppt_live_add_line` — Native vector lines and connectors with configurable arrowheads, dash styles, and weights.
8. `ppt_live_add_table` — Native PowerPoint tables populated and styled in one call, including per-cell badge overrides (`cell_styles`).
9. `ppt_live_add_chart` — Native editable PowerPoint charts backed by embedded Excel `ChartData`.
10. `ppt_live_format_text` — Formats entire shapes, specific paragraphs, or targeted substrings in place.
11. `ppt_live_move_resize_shape` — Adjusts `left`, `top`, `width`, `height`, `rotation`, `corner_radius_pt`, or `new_name`.
12. `ppt_live_batch_build` — Executes dozens of native shape/textbox/line/table operations in **a single `<1s` atomic COM call**.

---

## Anti-Sandbox Desktop HTTP Bridge (Optional Fallback)

By default, `install.ps1` configures fast local `stdio` binaries. If an AI client runs its MCP host inside a desktop-isolated sandbox that cannot see your interactive Windows COM Running Object Table (ROT), switch to **Streamable HTTP (`/mcp`)** running directly in your interactive Windows session:

```powershell
cd C:\GitHub\microsoft-office-mcp
.\scripts\switch-transport.ps1 -Mode http
.\scripts\start-http-bridge.ps1
```

Local endpoints (`127.0.0.1` only):
- `excel-live`: `http://127.0.0.1:8765/mcp`
- `word-live`: `http://127.0.0.1:8766/mcp`
- `pptx-live`: `http://127.0.0.1:8767/mcp` *(ports `8768` & `8769` reserved for upcoming `outlook-live` & `teams-live`)*

To stop the background HTTP bridge or switch back to `stdio`:
```powershell
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio
```

---

## Monorepo Architecture

```text
microsoft-office-mcp/
├── install.ps1                  # 1-Click Automated Installer & Verifier
├── uninstall.ps1                # Safe config uninstaller
├── ANTIGRAVITY_PROMPT.md        # Copy-paste setup prompt for new devices
├── scripts/
│   ├── verify_all.py            # End-to-end 259-tool JSON-RPC handshake test
│   ├── test_mcp.py              # Single-server JSON-RPC 2.0 tester
│   ├── switch-transport.ps1     # Toggle stdio <-> Streamable HTTP (/mcp)
│   ├── start-http-bridge.ps1    # Launch background HTTP servers
│   ├── stop-http-bridge.ps1     # Stop background HTTP servers
│   └── excel_http_proxy.py      # FastMCP Streamable-HTTP proxy for mcp-excel.exe
└── servers/
    ├── excel-mcp/               # Local runner for @sbroenne/mcp-server-excel (64 tools)
    ├── word-mcp-live/           # Word Live COM MCP Server (120 tools)
    ├── pptx-mcp-live/           # Enhanced PowerPoint Live COM MCP Server (75 tools)
    ├── outlook-mcp-live/        # [Planned] Outlook Live COM & Graph MCP Server
    └── teams-mcp-live/          # [Planned] Microsoft Teams Collaboration MCP Server
```

---

## Author & Acknowledgments

**Author:** Fattah Pradipta Kumara  
**License:** [MIT](./LICENSE)

Upstream open-source components integrated and extended under MIT License:
- [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel) by Stefan Broenner
- [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live) & [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live) by Yüce Karapazar & GongRzhe
