<div align="center">

<!-- Language Switcher -->
<p>
  <a href="./README.md"><img src="https://img.shields.io/badge/🇬🇧_English-Read_Here-0B5EA8?style=for-the-badge" alt="English"></a>
  <a href="./README.id.md"><img src="https://img.shields.io/badge/🇮🇩_Bahasa_Indonesia-Aktif-1E8E5A?style=for-the-badge" alt="Bahasa Indonesia"></a>
</p>

<h1>🚀 Microsoft Office MCP (<code>microsoft-office-mcp</code>)</h1>

<p>
  <strong>Platform Otomasi Live COM Universal untuk Semua AI Coding Agent</strong><br>
  Kontrol langsung jendela <strong>Microsoft Excel, Word, &amp; PowerPoint yang sedang terbuka</strong> secara <em>real-time</em> — <strong>100% aman untuk SharePoint / OneDrive Live Co-Authoring</strong> &amp; <strong>100% objek asli yang bisa diklik dan diedit</strong>.
</p>

<!-- Colorful Badges -->
<p>
  <img src="https://img.shields.io/badge/Total_Tools-259_Siap_Pakai-1E8E5A?style=flat-square&logo=modelcontextprotocol&logoColor=white" alt="259 Tools">
  <img src="https://img.shields.io/badge/Excel_Live-64_Tools_(437_Operasi)-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/Word_Live-120_Tools-2B579A?style=flat-square&logo=microsoftword&logoColor=white" alt="Word">
  <img src="https://img.shields.io/badge/PowerPoint_Live-75_Tools_(37_COM)-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Outlook_%26_Teams-Roadmap-6264A7?style=flat-square&logo=microsoftteams&logoColor=white" alt="Roadmap">
</p>
<p>
  <img src="https://img.shields.io/badge/AI_Clients-17_Agent_Didukung-7C3AED?style=flat-square" alt="17 Clients">
  <img src="https://img.shields.io/badge/Platform-Windows_10_%2F_11-0078D6?style=flat-square&logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/Lisensi-MIT-F59E0B?style=flat-square" alt="MIT">
  <img src="https://img.shields.io/badge/Pembuat-Fattah_Pradipta_Kumara-0D2B4E?style=flat-square" alt="Author">
</p>

</div>

---

## ✨ Mengapa `microsoft-office-mcp`?

Kebanyakan MCP Office hanya mengedit **file tertutup di disk** (menyebabkan konflik sinkronisasi SharePoint / *File Locked*) atau menempelkan **gambar statis** ke PowerPoint. **`microsoft-office-mcp`** terhubung langsung ke **aplikasi Desktop Microsoft Office yang sedang aktif** melalui **Windows COM**:

- 🤝 **Aman untuk SharePoint / OneDrive Live Co-Authoring:** Perubahan terjadi langsung di jendela Office Anda dengan AutoSave aktif — rekan kerja melihat perubahan secara *live* tanpa bentrok file.
- 🎨 **100% Objek Asli (*Native Editable*):** Setiap kotak, *textbox*, teks multi-warna, panah, tabel, dan grafik di PowerPoint adalah objek asli PowerPoint yang bisa diklik, digeser, dan diedit — bukan foto.
- ↩️ **Undo (`Ctrl+Z`) & Tracked Changes Asli:** Perubahan di Word dibungkus `UndoRecord` dan **Track Changes** resmi atas nama & inisial Anda.
- ⚡ **Tanpa Jeda Loading (`<100ms`):** Menggunakan *binary* lokal & *virtual environment* Python 3.12 terisolasi (tanpa jeda unduhan `npx`/`uvx` berulang).
- 🌐 **Mendukung 17 AI Coding Agent Sekaligus:** Satu *installer* otomatis mendeteksi dan menggabungkan (*safe merge*) ke **Antigravity, Claude Code, Claude Desktop, OpenAI Codex, Cursor, Windsurf, VS Code Copilot, Gemini CLI, Qwen Code, Kiro, Cline, Roo Code, opencode, jcode, Oh My Pi (`omp`), & Pi (`pi`)**.

---

## 🏗️ Arsitektur Sistem

```mermaid
flowchart LR
  subgraph Agents["🤖 17 AI Coding Agent yang Didukung"]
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
    S4["outlook-live & teams-live (Roadmap)"]
  end

  subgraph Desktop["🖥️ Office Desktop Live + SharePoint"]
    D1["Excel · Word · PowerPoint Desktop"]
    D2["☁️ SharePoint / OneDrive AutoSave"]
  end

  Agents --> Transport --> Servers --> D1 --> D2
```

---

## ⚡ Instalasi 1-Klik Universal (Windows 10 / 11)

> **Prasyarat:** Windows 10/11 + Microsoft Office Desktop (2016 / 2019 / 2021 / Microsoft 365). `install.ps1` otomatis memasang `Node.js` dan `uv` jika belum ada.

```powershell
git clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

### Opsi Tambahan Installer

```powershell
# 1. Deteksi otomatis SEMUA AI agent yang terpasang di PC Anda (default):
.\install.ps1

# 2. Atur nama & inisial penulis untuk Tracked Changes Word:
.\install.ps1 -Author "Fattah Pradipta Kumara" -Initials "FPK"

# 3. Pilih client tertentu (pisahkan dengan koma) atau SEMUA 17 client:
.\install.ps1 -Client "antigravity,claude-code,codex,cursor,jcode"
.\install.ps1 -Client all
```

---

## 🤖 Panduan Step-by-Step untuk Setiap AI Coding Agent

Klik nama *agent* di bawah untuk melihat lokasi file konfigurasi, format, dan cara aktivasi lengkapnya. *(Atau jalankan `.\scripts\print-config.ps1 -Client <nama>` untuk mencetak konfigurasi siap salin!)*

<details>
<summary><strong>1. Google Antigravity</strong> — <code>~/.gemini/config/mcp_config.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Jalankan `.\install.ps1 -Client antigravity` (atau `-Client auto`).
2. Di Antigravity, buka **Additional Options (`...`) > MCP Servers** lalu klik **Refresh** (atau *restart* Antigravity).
3. Mendukung `stdio` (default) maupun Streamable HTTP (`http://127.0.0.1:8765-8767/mcp`).

</details>

<details>
<summary><strong>2. Claude Code (CLI)</strong> — <code>~/.claude.json</code> (lewat <code>claude mcp add --scope user</code>)</summary>

1. Jalankan `.\install.ps1 -Client claude-code` — otomatis menjalankan `claude mcp add --scope user` untuk `excel-live`, `word-live`, dan `pptx-live`.
2. Cek di terminal: `claude mcp list`
3. Buka sesi `claude` baru dan langsung perintahkan untuk membaca/mengedit Office yang terbuka.

</details>

<details>
<summary><strong>3. Claude Desktop</strong> — <code>%APPDATA%\Claude\claude_desktop_config.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Jalankan `.\install.ps1 -Client claude-desktop`.
2. Tutup total Claude Desktop dari *system tray* lalu buka kembali.
3. Klik ikon **🔌 Tools / Connectors** di kotak chat untuk memastikan `excel-live`, `word-live`, dan `pptx-live` aktif. *(Catatan: Claude Desktop hanya memakai `stdio`).*

</details>

<details>
<summary><strong>4. OpenAI Codex (CLI &amp; IDE)</strong> — <code>~/.codex/config.toml</code> (TOML · <code>[mcp_servers.*]</code>)</summary>

1. Jalankan `.\install.ps1 -Client codex` — otomatis menambahkan blok `[mcp_servers.excel-live]`, `[mcp_servers.word-live]`, dan `[mcp_servers.pptx-live]` dengan `startup_timeout_sec = 60` dan `tool_timeout_sec = 300`.
2. Cek di terminal: `codex mcp list`
3. *Restart* sesi Codex / ekstensi IDE Anda.

</details>

<details>
<summary><strong>5. Cursor</strong> — <code>~/.cursor/mcp.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Jalankan `.\install.ps1 -Client cursor`.
2. Buka **Cursor Settings (`Ctrl+Shift+J`) > Features > MCP** lalu klik **Refresh**.

</details>

<details>
<summary><strong>6. Windsurf (Codeium)</strong> — <code>~/.codeium/windsurf/mcp_config.json</code> (JSON · <code>mcpServers</code>)</summary>

1. Jalankan `.\install.ps1 -Client windsurf`.
2. Buka panel **Cascade** > ikon **MCP Servers** > **Refresh**. *(Pada mode HTTP, Windsurf otomatis memakai kunci `serverUrl`).*

</details>

<details>
<summary><strong>7. VS Code + GitHub Copilot &amp; Copilot CLI</strong> — <code>%APPDATA%\Code\User\mcp.json</code> &amp; <code>~/.copilot/mcp-config.json</code></summary>

- **VS Code Copilot:** Jalankan `.\install.ps1 -Client vscode` (menulis kunci `"servers"` dengan `"type": "stdio"`), lalu muat ulang VS Code (`Ctrl+Shift+P` → `Developer: Reload Window`).
- **GitHub Copilot CLI:** Jalankan `.\install.ps1 -Client copilot-cli` (menulis `~/.copilot/mcp-config.json` dengan `"type": "local"` dan `"tools": ["*"]`).

</details>

<details>
<summary><strong>8. Gemini CLI &amp; Qwen Code</strong> — <code>~/.gemini/settings.json</code> &amp; <code>~/.qwen/settings.json</code></summary>

1. Jalankan `.\install.ps1 -Client gemini-cli` atau `-Client qwen-code`.
2. *Restart* CLI `gemini` / `qwen` dan ketik `/mcp` untuk memastikan ketiga server terhubung.

</details>

<details>
<summary><strong>9. Kiro, Cline, &amp; Roo Code</strong> — <code>~/.kiro/settings/mcp.json</code> &amp; VS Code <code>globalStorage</code></summary>

- **Kiro:** `.\install.ps1 -Client kiro`
- **Cline:** `.\install.ps1 -Client cline`
- **Roo Code:** `.\install.ps1 -Client roo-code`

</details>

<details>
<summary><strong>10. opencode</strong> — <code>~/.config/opencode/opencode.json</code> (JSON · <code>mcp</code>)</summary>

1. Jalankan `.\install.ps1 -Client opencode` — otomatis menulis entri `"mcp"` dengan `"type": "local"` dan `"command": ["..."]`.
2. *Restart* `opencode`.

</details>

<details>
<summary><strong>11. jcode</strong> — <code>~/.jcode/mcp.json</code> (JSON · <code>servers</code> / <code>mcpServers</code> · <code>stdio</code>)</summary>

1. Jalankan `.\install.ps1 -Client jcode` — otomatis mendeteksi apakah `~/.jcode/mcp.json` Anda memakai `"servers"` atau `"mcpServers"` dan menggabungkannya dengan aman.
2. *Restart* `jcode` (menggunakan transport `stdio` cepat).

</details>

<details>
<summary><strong>12. Oh My Pi (<code>omp</code>) &amp; Pi coding agent (<code>pi</code>)</strong> — <code>~/.omp/agent/mcp.json</code> &amp; <code>~/.pi/agent/mcp.json</code></summary>

- **Oh My Pi (`omp`):** Jalankan `.\install.ps1 -Client omp`.
- **Pi (`pi`):** Jalankan `.\install.ps1 -Client pi` (pastikan `pi-mcp-adapter` sudah terpasang lewat `pi install npm:pi-mcp-adapter`). Ketik `/mcp` di Pi untuk memverifikasi.

</details>

---

## 🛡️ Jembatan HTTP Desktop Anti-Sandbox (Opsional)

Jika ada *AI client* yang berjalan di dalam *sandbox* terisolasi sehingga tidak bisa melihat jendela Office yang terbuka, aktifkan mode **Streamable HTTP (`/mcp`)** langsung dari sesi Windows utama Anda:

```powershell
cd C:\GitHub\microsoft-office-mcp
.\scripts\switch-transport.ps1 -Mode http -Client auto
.\scripts\start-http-bridge.ps1
```

Untuk menghentikan jembatan HTTP atau kembali ke mode `stdio`:
```powershell
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio -Client auto
```

---

## 🗺️ Peta Pengembangan (Roadmap)

- [x] **Tahap 1:** Excel Live (`64` tools), Word Live (`120` tools), PowerPoint Live Enhanced (`75` tools dengan 12 *native editable builder tools*), &amp; Auto-Installer 17 AI Agent.
- [ ] **Tahap 2 (`outlook-live`):** Otomasi Live Outlook Desktop COM (`Outlook.Application`) — triase *inbox*, draf email, lampiran, jadwal kalender &amp; undangan rapat (`:8768/mcp`).
- [ ] **Tahap 3 (`teams-live`):** Integrasi Microsoft Teams — konteks *channel*/chat, *Adaptive Cards*, sinkronisasi *action items* rapat (`:8769/mcp`).

---

## 👤 Pembuat &amp; Lisensi

**Dibuat &amp; Dikelola oleh Fattah Pradipta Kumara** · Berlisensi [MIT](./LICENSE).  
Dibangun di atas dan memperluas fondasi *open-source* dari [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel), [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live), dan [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live).
