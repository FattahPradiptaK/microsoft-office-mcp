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
  <img src="https://img.shields.io/badge/MCP_Tools-273_Ready-1E8E5A?style=flat-square" alt="273 Tools">
  <img src="https://img.shields.io/badge/Excel-64_Tools-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/Word-120_Tools-2B579A?style=flat-square&logo=microsoftword&logoColor=white" alt="Word">
  <img src="https://img.shields.io/badge/PowerPoint-75_Tools-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Outlook-8_Tools-0078D4?style=flat-square&logo=microsoftoutlook&logoColor=white" alt="Outlook">
  <img src="https://img.shields.io/badge/Teams-6_Tools-6264A7?style=flat-square&logo=microsoftteams&logoColor=white" alt="Teams">
</p>
<p>
  <img src="https://img.shields.io/badge/AI_Agents-17_Supported-7C3AED?style=flat-square" alt="17 agents">
  <img src="https://img.shields.io/badge/Platform-Windows_10_%2F_11-0078D6?style=flat-square&logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/License-MIT-F59E0B?style=flat-square" alt="MIT">
  <img src="https://img.shields.io/badge/Author-Fattah_Pradipta_Kumara-0D2B4E?style=flat-square" alt="Author">
</p>

</div>

---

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

## 🧩 Modules

| Module | App | Tools | Highlights |
| :--- | :--- | :---: | :--- |
| `excel-live` | Excel | **64** | Open SharePoint workbooks, formulas & diagnostics, PivotTables, Power Query, Data Model/DAX, charts, conditional formatting, VBA, sheet screenshots |
| `word-live` | Word | **120** | In-place editing, native Track Changes, single-step undo, threaded comments, tables, equations, layout diagnostics |
| `pptx-live` | PowerPoint | **75** | 37 live COM tools incl. a native builder (`add_shape`, `add_textbox`, `add_table`, `add_chart`, `add_line`, `batch_build`, `get_shape_details`, slide duplication/layout inheritance) |
| `outlook-live` | Outlook (Classic) | **8** | Accounts, inbox/folders, search, read, draft & reply (never auto-send), calendar with `happening_now`, meeting drafts |
| `teams-live` | Teams | **6** | **Meeting-status detection**, Adaptive Card webhook, chat/meeting deep-links, local-cache search |

Per-module docs: [`servers/outlook-mcp-live`](./servers/outlook-mcp-live/README.md) · [`servers/teams-mcp-live`](./servers/teams-mcp-live/README.md)

---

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

## ⚡ Install (Windows 10 / 11)

> **Prerequisites:** Windows 10/11 and desktop Office (2016+ / Microsoft 365). `install.ps1` installs `Node.js` and `uv` if missing and needs internet access.

```powershell
git clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

The installer builds the runtimes, registers all five servers in every detected agent (safe merge, `.bak-msoffice-mcp` backups), then runs a JSON-RPC handshake against each server and reports the total tool count.

### Options

```powershell
.\install.ps1                                             # auto-detect installed agents (default)
.\install.ps1 -Author "Your Name" -Initials "YN"          # name used for Word Track Changes
.\install.ps1 -Client "antigravity,claude-code,codex"     # specific agents (comma-separated)
.\install.ps1 -Client all                                 # all 17 supported agents
.\scripts\print-config.ps1 -Client cursor                 # print a ready-to-paste config
.\uninstall.ps1 -Client all                               # remove entries (other MCP servers untouched)
```

Supported client keys: `antigravity`, `claude-code`, `claude-desktop`, `codex`, `cursor`, `windsurf`, `vscode`, `copilot-cli`, `gemini-cli`, `qwen-code`, `kiro`, `cline`, `roo-code`, `opencode`, `jcode`, `omp`, `pi`.

---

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

## 🛡️ HTTP bridge (fallback)

If an agent runs its MCP host in a session that cannot see your open Office windows, run the servers in your interactive session and connect over Streamable HTTP:

```powershell
.\scripts\switch-transport.ps1 -Mode http -Client auto
.\scripts\start-http-bridge.ps1        # 8765 excel · 8766 word · 8767 pptx · 8768 outlook · 8769 teams
# ... later
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio -Client auto
```

All ports bind to `127.0.0.1` only.

---

## 🔐 Security & privacy

- Servers run **locally** and talk only to your open desktop apps; nothing is uploaded by this project.
- Outlook drafts and replies are **never sent automatically**; Teams chat deep-links never auto-send.
- Giving an agent COM control of Office is powerful: review changes, keep AutoSave/version history on, and be careful with untrusted prompts and documents.
- Installer config merges create `*.bak-msoffice-mcp` backups next to each edited file.

---

## 🧪 Verify

```powershell
.\servers\word-mcp-live\.venv\Scripts\python.exe .\scripts\verify_all.py
```

Runs `initialize → tools/list` against all five servers and prints the total tool count.

---

## 🗺️ Roadmap

- [x] Excel, Word, PowerPoint live servers with the native PowerPoint builder
- [x] Outlook (Classic) COM server and Teams zero-consent server
- [x] 17-agent auto-installer, bilingual docs
- [ ] Optional Microsoft Graph mode for New Outlook / full Teams chat (requires tenant consent)
- [ ] Cross-app workflows (e.g. Excel range → PowerPoint chart → Outlook draft)

---

## 👤 Author & license

**Fattah Pradipta Kumara** · [MIT](./LICENSE)

Built on and extending [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel), [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live) and [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live) (MIT).
