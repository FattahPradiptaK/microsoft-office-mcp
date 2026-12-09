<div align="center">

<p>
  <a href="./README.md"><img src="https://img.shields.io/badge/🇬🇧_English-Active-0B5EA8?style=for-the-badge" alt="English"></a>
  <a href="./README.id.md"><img src="https://img.shields.io/badge/🇮🇩_Bahasa_Indonesia-Baca_di_Sini-1E8E5A?style=for-the-badge" alt="Bahasa Indonesia"></a>
</p>

<h1>🚀 Microsoft Office MCP</h1>

<p>
  <strong>Live Microsoft Office automation for every AI coding agent</strong><br>
  Excel · Word · PowerPoint · Outlook · Teams — driven through native Windows COM, in the windows you already have open.
</p>

<p>
  <img src="https://img.shields.io/badge/MCP_Tools-279_Full_(168_Live)-1E8E5A?style=flat-square" alt="279 Full / 168 Live Tools">
  <img src="https://img.shields.io/badge/Excel-64_Tools-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/Word-120_Full_(45_Live)-2B579A?style=flat-square&logo=microsoftword&logoColor=white" alt="Word">
  <img src="https://img.shields.io/badge/PowerPoint-76_Full_(40_Live)-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Outlook-12_Tools-0078D4?style=flat-square&logo=microsoftoutlook&logoColor=white" alt="Outlook">
  <img src="https://img.shields.io/badge/Teams-7_Tools-6264A7?style=flat-square&logo=microsoftteams&logoColor=white" alt="Teams">
</p>
<p>
  <a href="https://github.com/FattahPradiptaK/microsoft-office-mcp/releases"><img src="https://img.shields.io/github/v/release/FattahPradiptaK/microsoft-office-mcp?style=flat-square&color=0B5EA8" alt="Release"></a>
  <img src="https://img.shields.io/badge/AI_Agents-17_Supported-7C3AED?style=flat-square" alt="17 agents">
  <img src="https://img.shields.io/badge/Platform-Windows_10_%2F_11-0078D6?style=flat-square&logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/License-MIT-F59E0B?style=flat-square" alt="MIT">
  <img src="https://img.shields.io/badge/Author-Fattah_Pradipta_Kumara-0D2B4E?style=flat-square" alt="Author">
</p>

<p>
  <a href="#install"><strong>⚡ Install</strong></a> ·
  <a href="#agents"><strong>🤖 Per-agent guide</strong></a> ·
  <a href="#try-it"><strong>💬 Try it</strong></a> ·
  <a href="#troubleshooting"><strong>🩺 Troubleshooting</strong></a> ·
  <a href="./CHANGELOG.md"><strong>📝 Changelog</strong></a>
</p>

</div>

---

<a id="why"></a>
## ✨ Why this project?

Many Office MCP servers edit **closed files on disk** — which collides with SharePoint sync and file locks — or paste **flat screenshots** into slides. `microsoft-office-mcp` attaches to your **running Office desktop apps** through Windows COM:

- 🤝 **SharePoint / OneDrive co-authoring friendly** — edits happen inside the open window with AutoSave on, so collaborators see changes live and nothing is file-locked.
- 🎨 **Native, editable PowerPoint objects** — shapes, text boxes, rich multi-run text, arrows, tables and charts are real Office objects, never pictures.
- ↩️ **Native undo & review trail** — Word edits use `UndoRecord` (one `Ctrl+Z`) and real **Track Changes** under your name.
- 📬 **Outlook & Teams without admin consent** — Classic Outlook via COM; Teams via window inspection, deep-links, webhooks and a read-only local cache. No Azure app registration, no OAuth.
- ⚡ **Fast start** — pre-installed local binaries and isolated Python 3.12 virtual environments (no `npx`/`uvx` download on every launch).
- 🌐 **One installer, 17 agents** — auto-detects and safely merges into each agent's config.

> **Honest scope notes**
> - Windows only (COM). Desktop Office is required; Office on the web / mobile is not supported.
> - Outlook tools need **Classic Outlook** (`OUTLOOK.EXE`). *New Outlook* (`olk.exe`) has no COM API — switch back via the "New Outlook" toggle.
> - Teams cannot send messages without admin-approved APIs: `teams_open_chat` pre-fills a chat and **you press Enter**; automatic posting uses a Workflow webhook.
> - The Teams cache reader is best-effort and read-only; it extracts readable fragments, not a structured chat API.

---

<a id="modules"></a>
## 🧩 Modules

| Module | App | Full | Live (`-Profile live`) | Highlights |
| :--- | :--- | :---: | :---: | :--- |
| `excel-live` | Excel | **64** | **64** | Open SharePoint workbooks, formulas & diagnostics, PivotTables, Power Query, Data Model/DAX, charts, conditional formatting, VBA, sheet screenshots |
| `word-live` | Word | **120** | **45** | In-place editing with `ScreenUpdating` suppression & `UndoRecord`, native Track Changes, threaded comments, tables, equations, layout diagnostics (45 live COM tools + 75 `python-docx`) |
| `pptx-live` | PowerPoint | **76** | **40** | 39 live COM tools (dedicated STA COM executor, ROT/SharePoint fallback) + `get_server_info`: native builder (`add_shape`, `add_textbox`, `add_table`, `add_chart`, `add_line`, `batch_build`, `list_layouts`, `get_shape_details`, slide duplication/layout inheritance) |
| `outlook-live` | Outlook (Classic) | **12** | **12** | STA COM + fast MAPI `GetTable` listing/search, `list_folders`, `save_attachments`, `mark_read`, `move_email`, draft & reply with `mailto:` fallback (never auto-send), calendar (`happening_now`), meeting drafts |
| `teams-live` | Teams | **7** | **7** | Async execution, **meeting-status detection**, Adaptive Card webhook, chat/meeting deep-links, local Teams v2 cache search (UTF-8 + UTF-16LE + Snappy LevelDB) & `teams_list_recent_chats` |
| **Total** | | **279** | **168** | `-Profile full` (default) registers all tools; `-Profile live` (`MCP_LIVE_ONLY=1`) keeps only live COM tools for Word & PowerPoint |

Per-module docs: [`servers/outlook-mcp-live`](./servers/outlook-mcp-live/README.md) · [`servers/teams-mcp-live`](./servers/teams-mcp-live/README.md)

---

<a id="try-it"></a>
## 💬 Try it — example prompts

After installing, ask your agent things like:

| App | Example prompt |
| :--- | :--- |
| 📗 Excel | *"Read the active sheet and explain how the total in C42 is calculated."* · *"Find the #REF! errors in the open workbook and trace their source."* |
| 📘 Word | *"With Track Changes on, tighten the executive summary of the open document."* · *"List all comments and suggest replies."* |
| 📙 PowerPoint | *"Inspect the style of slide 3, then add a summary slide after it using native shapes in the same style."* |
| 📬 Outlook | *"Summarise my unread emails from today and draft (don't send) a reply to the first one."* · *"What's on my calendar this week?"* |
| 💬 Teams | *"Am I in a meeting right now? Which one?"* · *"Open a Teams chat with `name@company.com` pre-filled with this summary."* |
| 🔗 Cross-app | *"Take the totals from the open Excel sheet, build a native chart in the open deck, and draft an Outlook email about it."* |

> Tip: ask the agent to call `ppt_live_get_shape_details` before building slides so new content matches your template.

---

<a id="architecture"></a>
## 🏗️ Architecture

```mermaid
flowchart LR
  subgraph Agents["🤖 17 AI coding agents"]
    A1["Antigravity · Claude Code · Codex"]
    A2["Cursor · Windsurf · VS Code · Kiro"]
    A3["jcode · omp · pi · opencode · Gemini CLI"]
  end
  subgraph Transport["🔌 Transport"]
    T1["stdio (default)"]
    T2["Streamable HTTP /mcp (fallback)"]
  end
  subgraph Servers["⚙️ microsoft-office-mcp"]
    S1["excel-live"]
    S2["word-live"]
    S3["pptx-live"]
    S4["outlook-live"]
    S5["teams-live"]
  end
  subgraph Desktop["🖥️ Your open Windows apps"]
    D1["Excel · Word · PowerPoint · Classic Outlook · Teams"]
    D2["☁️ SharePoint / OneDrive / Microsoft 365"]
  end
  Agents --> Transport --> Servers --> D1 --> D2
```

---

<a id="install"></a>
## ⚡ Install (Windows 10 / 11)

> **Prerequisites:** Windows 10/11 and desktop Office (2016+ / Microsoft 365). `install.ps1` installs `Node.js` and `uv` if missing and needs internet access.

```powershell
git clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

The installer builds the runtimes, registers all five servers in every detected agent (safe merge, `.bak-msoffice-mcp` backups), then runs a JSON-RPC handshake against each server and reports the total tool count (expected: **279** in `full` profile, **168** in `live` profile).

### Options

```powershell
.\install.ps1                                                   # auto-detect installed agents (default: full profile, 279 tools)
.\install.ps1 -Profile live                                     # lean live-COM-only profile for Word & PowerPoint (168 tools)
.\install.ps1 -Author "Your Name" -Initials "YN"                # name used for Word Track Changes
.\install.ps1 -Client "antigravity,claude-code,codex"           # specific agents (comma-separated)
.\install.ps1 -Client all                                       # all 17 supported agents
.\scripts\switch-transport.ps1 -Mode stdio -Profile live        # switch already-configured agents between full & live profiles
.\scripts\print-config.ps1 -Client cursor                       # print a ready-to-paste config (supports -Profile live)
.\uninstall.ps1 -Client all                                     # remove entries (other MCP servers untouched)
```

> **Choosing a profile (`-Profile full|live`)**
> - **`full` (default, 279 tools):** registers all live COM tools plus offline `python-docx` (75) and `python-pptx` (36) tools.
> - **`live` (168 tools):** sets `MCP_LIVE_ONLY=1` for `word-live` (45 tools) and `pptx-live` (40 tools), reducing tool-schema overhead and preventing agents from accidentally choosing closed-file tools on open SharePoint/OneDrive documents.

Supported client keys: `antigravity`, `claude-code`, `claude-desktop`, `codex`, `cursor`, `windsurf`, `vscode`, `copilot-cli`, `gemini-cli`, `qwen-code`, `kiro`, `cline`, `roo-code`, `opencode`, `jcode`, `omp`, `pi`.

> Want only some apps? Delete the unwanted `*-live` entries from your agent's MCP config (the installer registers all five).

### Update

```powershell
cd C:\GitHub\microsoft-office-mcp
git pull
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

---

<a id="agents"></a>
## 🤖 Step-by-step per agent

Click an agent to expand. After installing, **reload the agent's MCP list or restart it**.

<details>
<summary><strong>Google Antigravity</strong> — <code>~/.gemini/config/mcp_config.json</code></summary>

1. `.\install.ps1 -Client antigravity`
2. **Additional Options (`...`) → MCP Servers → Refresh** (or restart).
3. Supports `stdio` and Streamable HTTP.

</details>

<details>
<summary><strong>Claude Code (CLI)</strong> — via <code>claude mcp add --scope user</code></summary>

1. `.\install.ps1 -Client claude-code` (runs `claude mcp add` for each server).
2. Verify: `claude mcp list`
3. Start a new `claude` session.

</details>

<details>
<summary><strong>Claude Desktop</strong> — <code>%APPDATA%\Claude\claude_desktop_config.json</code></summary>

1. `.\install.ps1 -Client claude-desktop`
2. Fully quit Claude Desktop (system tray) and reopen it.
3. Check the tools/connectors icon. `stdio` only.

</details>

<details>
<summary><strong>OpenAI Codex (CLI &amp; IDE)</strong> — <code>~/.codex/config.toml</code></summary>

1. `.\install.ps1 -Client codex` (adds `[mcp_servers.*]` blocks with generous start-up/tool timeouts).
2. Verify: `codex mcp list`
3. Restart the Codex session / IDE extension.

</details>

<details>
<summary><strong>Cursor</strong> — <code>~/.cursor/mcp.json</code></summary>

1. `.\install.ps1 -Client cursor`
2. **Cursor Settings → Features → MCP** → refresh.

</details>

<details>
<summary><strong>Windsurf</strong> — <code>~/.codeium/windsurf/mcp_config.json</code></summary>

1. `.\install.ps1 -Client windsurf`
2. Cascade panel → MCP icon → refresh. (HTTP mode uses `serverUrl`.)

</details>

<details>
<summary><strong>VS Code + Copilot / Copilot CLI</strong> — <code>%APPDATA%\Code\User\mcp.json</code> · <code>~/.copilot/mcp-config.json</code></summary>

- VS Code: `.\install.ps1 -Client vscode`, then **Developer: Reload Window**.
- Copilot CLI: `.\install.ps1 -Client copilot-cli`.

</details>

<details>
<summary><strong>Gemini CLI &amp; Qwen Code</strong> — <code>~/.gemini/settings.json</code> · <code>~/.qwen/settings.json</code></summary>

1. `.\install.ps1 -Client gemini-cli` or `-Client qwen-code`
2. Restart the CLI and run `/mcp`.

</details>

<details>
<summary><strong>Kiro, Cline, Roo Code</strong></summary>

- Kiro: `.\install.ps1 -Client kiro` (`~/.kiro/settings/mcp.json`)
- Cline: `.\install.ps1 -Client cline` (VS Code `globalStorage`)
- Roo Code: `.\install.ps1 -Client roo-code` (VS Code `globalStorage`)

</details>

<details>
<summary><strong>opencode</strong> — <code>~/.config/opencode/opencode.json</code></summary>

1. `.\install.ps1 -Client opencode` (writes `mcp` entries with `type: local`).
2. Restart `opencode`.

</details>

<details>
<summary><strong>jcode</strong> — <code>~/.jcode/mcp.json</code></summary>

1. `.\install.ps1 -Client jcode` (detects `servers` vs `mcpServers`, preserves existing entries).
2. Restart `jcode`. stdio only.

</details>

<details>
<summary><strong>Oh My Pi (<code>omp</code>) &amp; Pi (<code>pi</code>)</strong> — <code>~/.omp/agent/mcp.json</code> · <code>~/.pi/agent/mcp.json</code></summary>

- omp: `.\install.ps1 -Client omp`
- pi: `.\install.ps1 -Client pi` — requires `pi install npm:pi-mcp-adapter`; run `/mcp` to verify.

</details>

---

<a id="http-bridge"></a>
## 🛡️ HTTP bridge (fallback)

If an agent runs its MCP host in a session that cannot see your open Office windows, run the servers in your interactive session and connect over Streamable HTTP:

```powershell
.\scripts\switch-transport.ps1 -Mode http -Client auto   # add -Profile live for lean live-only mode
.\scripts\start-http-bridge.ps1                          # 8765 excel · 8766 word · 8767 pptx · 8768 outlook · 8769 teams (supports -Profile live)
# ... later
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio -Client auto
```

All ports bind to `127.0.0.1` only. (Claude Desktop and jcode support `stdio` only and are skipped in HTTP mode.)

---

<a id="troubleshooting"></a>
## 🩺 Troubleshooting

| Symptom | Likely cause | Fix |
| :--- | :--- | :--- |
| Agent doesn't list the servers | Config not reloaded | Refresh/restart the agent; run `.\scripts\print-config.ps1 -Client <name>` to compare with the real file |
| Can't see open documents / "operation unavailable" | MCP host runs in an isolated desktop session, or Office and the agent run at different privilege levels (one elevated, one not) | Use the [HTTP bridge](#http-bridge); run both Office and the agent non-elevated |
| Outlook tools fail or return nothing | You're on **New Outlook** (`olk.exe`) | Switch to Classic Outlook (toggle off "New Outlook") |
| Calendar looks empty | Window too narrow or wrong calendar | Increase `days_back` / `days_ahead`; check the default calendar of the signed-in profile |
| Office call hangs | A modal dialog is open or Excel is in cell-edit mode | Close the dialog / press Esc, then retry |
| `install.ps1` blocked | PowerShell execution policy | Run it as shown (`-ExecutionPolicy Bypass`); corporate AppLocker/AV may need IT approval for the local `.exe` files |
| Config merge error mentioning JSON | The agent's config contains comments (JSONC) | Use `print-config.ps1` and paste the entries manually |
| `pptx-live` crashes on start (`mcp.server.fastmcp`) | MCP SDK 2.x installed | Re-run `install.ps1` (it pins `mcp<2`) |
| Teams message not sent | By design | `teams_open_chat` only pre-fills; press **Enter** in Teams (or use a webhook) |
| `teams_read_local_cache` returns little | Cache is best-effort; classic Teams not supported | Teams v2 only; try a more specific `query` |

Still stuck? Run `.\servers\word-mcp-live\.venv\Scripts\python.exe .\scripts\verify_all.py` and open an issue with its output.

---

<a id="faq"></a>
## ❓ FAQ

- **Does it work on macOS / Linux?** No — it relies on Windows COM.
- **Is it safe with SharePoint co-authoring?** Edits go through the open Office window with AutoSave, so they sync like manual edits. Review AI changes as you would a colleague's, and keep version history on.
- **Does this project send my data anywhere?** The servers run locally and upload nothing. Note that the AI agent you use sends the content it reads to its own model provider, under that provider's policy.
- **Do I need Azure / admin approval?** No for the shipped tools. A Graph-based mode (for New Outlook / full Teams chat) would require tenant consent and is on the roadmap.
- **Can it send my emails automatically?** No. Drafts open for your review.

---

<a id="security"></a>
## 🔐 Security & privacy

- Servers run **locally** and talk only to your open desktop apps.
- Outlook drafts/replies are **never sent automatically**; Teams chat deep-links never auto-send.
- Giving an agent COM control of Office is powerful: review changes, keep AutoSave/version history on, and be careful with untrusted prompts and documents.
- Installer config merges create `*.bak-msoffice-mcp` backups next to each edited file.

---

<a id="verify"></a>
## 🧪 Verify

```powershell
.\servers\word-mcp-live\.venv\Scripts\python.exe .\scripts\verify_all.py
```

Runs `initialize → tools/list` against all five servers in both **`full`** (**279 tools**) and **`live`** (**168 tools**) profiles and prints per-server and total tool counts (use `--profile full` or `--profile live` to test a single profile).

---

<a id="roadmap"></a>
## 🗺️ Roadmap

- [x] Excel, Word, PowerPoint live servers with the native PowerPoint builder
- [x] Outlook (Classic) COM server and Teams zero-consent server
- [x] 17-agent auto-installer, bilingual docs
- [ ] Optional Microsoft Graph mode for New Outlook / full Teams chat (requires tenant consent)
- [ ] Cross-app workflows (e.g. Excel range → PowerPoint chart → Outlook draft)

---

<a id="contributing"></a>
## 🤝 Contributing

Issues and pull requests are welcome. Before opening a PR, run `scripts/verify_all.py` and make sure no personal paths or private document names are included. See the [Changelog](./CHANGELOG.md) for release history.

---

## 👤 Author & license

**Fattah Pradipta Kumara** · [MIT](./LICENSE)

Built on and extending [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel), [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live) and [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live) (MIT).
