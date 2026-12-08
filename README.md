<div align="center">

<!-- Language Switcher -->
<p>
  <a href="./README.md"><img src="https://img.shields.io/badge/🇬🇧_English-Active-0B5EA8?style=for-the-badge" alt="English"></a>
  <a href="./README.id.md"><img src="https://img.shields.io/badge/🇮🇩_Bahasa_Indonesia-Baca_di_Sini-1E8E5A?style=for-the-badge" alt="Bahasa Indonesia"></a>
</p>

<h1>🚀 Microsoft Office MCP (<code>microsoft-office-mcp</code>)</h1>

<p>
  <strong>The Universal Live COM Automation Suite for AI Coding Agents</strong><br>
  Control <strong>live, open Microsoft Excel, Word, &amp; PowerPoint</strong> windows in real time — <strong>100% SharePoint / OneDrive Co-Authoring safe</strong> &amp; <strong>100% native editable Office objects</strong>.
</p>

<!-- Colorful Badges -->
<p>
  <img src="https://img.shields.io/badge/MCP_Tools-259_Ready-1E8E5A?style=flat-square&logo=modelcontextprotocol&logoColor=white" alt="259 Tools">
  <img src="https://img.shields.io/badge/Excel_Live-64_Tools_(437_Ops)-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/Word_Live-120_Tools-2B579A?style=flat-square&logo=microsoftword&logoColor=white" alt="Word">
  <img src="https://img.shields.io/badge/PowerPoint_Live-75_Tools_(37_COM)-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Outlook_%26_Teams-Roadmap-6264A7?style=flat-square&logo=microsoftteams&logoColor=white" alt="Roadmap">
</p>
<p>
  <img src="https://img.shields.io/badge/AI_Clients-17_Supported-7C3AED?style=flat-square" alt="17 Clients">
  <img src="https://img.shields.io/badge/Platform-Windows_10_%2F_11-0078D6?style=flat-square&logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/License-MIT-F59E0B?style=flat-square" alt="MIT">
  <img src="https://img.shields.io/badge/Author-Fattah_Pradipta_Kumara-0D2B4E?style=flat-square" alt="Author">
</p>

</div>

---

## ✨ Why `microsoft-office-mcp`?

Most Office MCP servers only edit **closed files on disk** (causing SharePoint sync conflicts / `File Locked` errors) or insert **flattened static screenshots** into PowerPoint. **`microsoft-office-mcp`** attaches directly to your **running Microsoft Office Desktop applications** via **Windows COM**:

- 🤝 **SharePoint / OneDrive Live Co-Authoring Safe:** Edits happen inside your open Office window with AutoSave ON — collaborators see your changes live without file-lock collisions.
- 🎨 **100% Native Editable Objects:** Every PowerPoint shape, textbox, multi-run rich text, arrow, table, and chart is a real clickable Office object — never a static picture.
- ↩️ **Native Undo (`Ctrl+Z`) & Tracked Changes:** Word edits wrap in `UndoRecord` and native **Track Changes** stamped with your author name & initials.
- ⚡ **Zero Cold-Start Lag (`<100ms`):** Pre-installed local `.exe` binaries & isolated Python 3.12 virtual environments (no `npx`/`uvx` download delays).
- 🌐 **Universal 17-Agent Support:** One installer auto-detects and safely merges into **Antigravity, Claude Code, Claude Desktop, OpenAI Codex, Cursor, Windsurf, VS Code Copilot, Gemini CLI, Qwen Code, Kiro, Cline, Roo Code, opencode, jcode, Oh My Pi (`omp`), & Pi (`pi`)**.

---

## 🏗️ Architecture

```mermaid
flowchart LR
  subgraph Agents["🤖 17 Supported AI Coding Agents"]
    A1["Antigravity · Claude Code · Codex"]
    A2["Cursor · Windsurf · VS Code · Kiro"]
    A3["jcode · omp · pi · opencode · Gemini CLI"]
  end

  subgraph Transport["🔌 Dual Transport"]
    T1["stdio (Default · <100ms)"]
    T2["Streamable HTTP /mcp (Anti-Sandbox)"]
  end

  subgraph Servers["⚙️ microsoft-office-mcp (259 Tools)"]
    S1["excel-live (64 tools)"]
    S2["word-live (120 tools)"]
    S3["pptx-live (75 tools · 12 Native Builder)"]
    S4["outlook-live & teams-live (Planned)"]
  end

  subgraph Desktop["🖥️ Live Windows Office + SharePoint"]
    D1["Excel · Word · PowerPoint Desktop"]
    D2["☁️ SharePoint / OneDrive AutoSave"]
  end

  Agents --> Transport --> Servers --> D1 --> D2
```

---

## ⚡ 1-Click Universal Installation (Windows 10 / 11)

> **Prerequisites:** Windows 10/11 + Microsoft Office Desktop (2016 / 2019 / 2021 / Microsoft 365). `install.ps1` automatically installs `Node.js` and `uv` if missing.

```powershell
git clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

### Useful Installer Options

```powershell
# 1. Auto-detect ALL installed AI agents on this PC (default):
.\install.ps1

# 2. Custom author name & initials for Word Tracked Changes:
.\install.ps1 -Author "Fattah Pradipta Kumara" -Initials "FPK"

# 3. Target specific clients only (comma-separated) or ALL 17 clients:
.\install.ps1 -Client "antigravity,claude-code,codex,cursor,jcode"
.\install.ps1 -Client all
```

---

## 🤖 Step-by-Step Guide for Every AI Coding Agent

Click any agent below to expand its exact config path, format, and verification command. *(Or run `.\scripts\print-config.ps1 -Client <name>` to print the ready-to-paste config for your machine!)*

<details>
<summary><strong>1. Google Antigravity</strong> — <code>~/.gemini/config/mcp_config.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Run `.\install.ps1 -Client antigravity` (or `-Client auto`).
2. In Antigravity UI, open **Additional Options (`...`) > MCP Servers** and click **Refresh** (or restart Antigravity).
3. Supports both `stdio` (default) and Streamable HTTP (`http://127.0.0.1:8765-8767/mcp`).

</details>

<details>
<summary><strong>2. Claude Code (CLI)</strong> — <code>~/.claude.json</code> (via <code>claude mcp add --scope user</code>)</summary>

1. Run `.\install.ps1 -Client claude-code` — automatically runs `claude mcp add --scope user` for `excel-live`, `word-live`, and `pptx-live`.
2. Verify inside terminal: `claude mcp list`
3. Start a new `claude` session and ask it to inspect your open Office window.

</details>

<details>
<summary><strong>3. Claude Desktop</strong> — <code>%APPDATA%\Claude\claude_desktop_config.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Run `.\install.ps1 -Client claude-desktop`.
2. Completely quit Claude Desktop from the system tray and reopen it.
3. Click the **🔌 Tools / Connectors** icon in the chat input to confirm `excel-live`, `word-live`, and `pptx-live` are active. *(Note: Claude Desktop uses `stdio` only).*

</details>

<details>
<summary><strong>4. OpenAI Codex (CLI &amp; IDE)</strong> — <code>~/.codex/config.toml</code> (TOML · <code>[mcp_servers.*]</code>)</summary>

1. Run `.\install.ps1 -Client codex` — safely appends `[mcp_servers.excel-live]`, `[mcp_servers.word-live]`, and `[mcp_servers.pptx-live]` with `startup_timeout_sec = 60` and `tool_timeout_sec = 300`.
2. Verify: `codex mcp list`
3. Restart your Codex session / IDE extension.

</details>

<details>
<summary><strong>5. Cursor</strong> — <code>~/.cursor/mcp.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Run `.\install.ps1 -Client cursor`.
2. Open **Cursor Settings (`Ctrl+Shift+J`) > Features > MCP** and click **Refresh** if needed.

</details>

<details>
<summary><strong>6. Windsurf (Codeium)</strong> — <code>~/.codeium/windsurf/mcp_config.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Run `.\install.ps1 -Client windsurf`.
2. Open the **Cascade** panel > **MCP Servers** icon > **Refresh**. *(In HTTP mode, Windsurf automatically uses `serverUrl`).*

</details>

<details>
<summary><strong>7. VS Code + GitHub Copilot &amp; Copilot CLI</strong> — <code>%APPDATA%\Code\User\mcp.json</code> &amp; <code>~/.copilot/mcp-config.json</code></summary>

- **VS Code Copilot:** Run `.\install.ps1 -Client vscode` (writes `"servers"` with `"type": "stdio"`), then reload VS Code (`Ctrl+Shift+P` → `Developer: Reload Window`).
- **GitHub Copilot CLI:** Run `.\install.ps1 -Client copilot-cli` (writes `~/.copilot/mcp-config.json` with `"type": "local"` and `"tools": ["*"]`).

</details>

<details>
<summary><strong>8. Gemini CLI &amp; Qwen Code</strong> — <code>~/.gemini/settings.json</code> &amp; <code>~/.qwen/settings.json</code></summary>

1. Run `.\install.ps1 -Client gemini-cli` or `-Client qwen-code`.
2. Restart `gemini` / `qwen` CLI and run `/mcp` to verify all 3 servers are connected.

</details>

<details>
<summary><strong>9. Kiro, Cline, &amp; Roo Code</strong> — <code>~/.kiro/settings/mcp.json</code> &amp; VS Code <code>globalStorage</code></summary>

- **Kiro:** `.\install.ps1 -Client kiro`
- **Cline:** `.\install.ps1 -Client cline`
- **Roo Code:** `.\install.ps1 -Client roo-code`

</details>

<details>
<summary><strong>10. opencode</strong> — <code>~/.config/opencode/opencode.json</code> (JSON · <code>mcp</code>)</summary>

1. Run `.\install.ps1 -Client opencode` — automatically formats `"mcp"` entries with `"type": "local"` and `"command": ["..."]`.
2. Restart `opencode`.

</details>

<details>
<summary><strong>11. jcode</strong> — <code>~/.jcode/mcp.json</code> (JSON · <code>servers</code> / <code>mcpServers</code> · <code>stdio</code>)</summary>

1. Run `.\install.ps1 -Client jcode` — automatically detects whether your `~/.jcode/mcp.json` uses `"servers"` or `"mcpServers"` and merges cleanly.
2. Restart `jcode` (uses fast `stdio` transport).

</details>

<details>
<summary><strong>12. Oh My Pi (<code>omp</code>) &amp; Pi coding agent (<code>pi</code>)</strong> — <code>~/.omp/agent/mcp.json</code> &amp; <code>~/.pi/agent/mcp.json</code></summary>

- **Oh My Pi (`omp`):** Run `.\install.ps1 -Client omp`.
- **Pi (`pi`):** Run `.\install.ps1 -Client pi` (make sure `pi-mcp-adapter` is installed via `pi install npm:pi-mcp-adapter`). Run `/mcp` inside Pi to verify.

</details>

---

## 🛡️ Anti-Sandbox Desktop HTTP Bridge (Optional Fallback)

If an AI client runs its MCP host inside an isolated desktop session that cannot see your open Office windows, switch to **Streamable HTTP (`/mcp`)** running in your interactive Windows session:

```powershell
cd C:\GitHub\microsoft-office-mcp
.\scripts\switch-transport.ps1 -Mode http -Client auto
.\scripts\start-http-bridge.ps1
```

To stop the background HTTP bridge or switch back to `stdio`:
```powershell
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio -Client auto
```

---

## 🗺️ Roadmap

- [x] **Phase 1:** Excel Live (`64` tools), Word Live (`120` tools), Enhanced PowerPoint Live (`75` tools with 12 native editable builder tools), &amp; 17-Client Auto-Installer.
- [ ] **Phase 2 (`outlook-live`):** Live Outlook Desktop COM (`Outlook.Application`) — inbox triage, draft composer, attachments, calendar &amp; meeting invites (`:8768/mcp`).
- [ ] **Phase 3 (`teams-live`):** Microsoft Teams integration — channel/chat context, Adaptive Cards, meeting action-items sync (`:8769/mcp`).

---

## 👤 Author &amp; License

**Created &amp; Maintained by Fattah Pradipta Kumara** · Licensed under [MIT](./LICENSE).  
Built upon and extending open-source foundations from [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel), [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live), and [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live).
