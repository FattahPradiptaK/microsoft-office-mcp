<div align="center">

<p>
  <a href="./README.md"><img src="https://img.shields.io/badge/🇬🇧_English-Read_Here-0B5EA8?style=for-the-badge" alt="English"></a>
  <a href="./README.id.md"><img src="https://img.shields.io/badge/🇮🇩_Bahasa_Indonesia-Aktif-1E8E5A?style=for-the-badge" alt="Bahasa Indonesia"></a>
</p>

<h1>🚀 Microsoft Office MCP</h1>

<p>
  <strong>Otomasi Microsoft Office secara langsung untuk semua AI coding agent</strong><br>
  Excel · Word · PowerPoint · Outlook · Teams — dikendalikan lewat Windows COM native, di jendela yang sudah Anda buka.
</p>

<p>
  <img src="https://img.shields.io/badge/MCP_Tools-273_Siap-1E8E5A?style=flat-square" alt="273 Tools">
  <img src="https://img.shields.io/badge/Excel-64_Tools-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/Word-120_Tools-2B579A?style=flat-square&logo=microsoftword&logoColor=white" alt="Word">
  <img src="https://img.shields.io/badge/PowerPoint-75_Tools-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Outlook-8_Tools-0078D4?style=flat-square&logo=microsoftoutlook&logoColor=white" alt="Outlook">
  <img src="https://img.shields.io/badge/Teams-6_Tools-6264A7?style=flat-square&logo=microsoftteams&logoColor=white" alt="Teams">
</p>
<p>
  <img src="https://img.shields.io/badge/AI_Agent-17_Didukung-7C3AED?style=flat-square" alt="17 agent">
  <img src="https://img.shields.io/badge/Platform-Windows_10_%2F_11-0078D6?style=flat-square&logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/Lisensi-MIT-F59E0B?style=flat-square" alt="MIT">
  <img src="https://img.shields.io/badge/Pembuat-Fattah_Pradipta_Kumara-0D2B4E?style=flat-square" alt="Author">
</p>

</div>

---

## ✨ Mengapa proyek ini?

Banyak MCP Office hanya mengedit **file tertutup di disk** — yang bentrok dengan sinkronisasi SharePoint dan *file lock* — atau menempelkan **screenshot statis** ke slide. `microsoft-office-mcp` terhubung ke **aplikasi Office desktop yang sedang berjalan** lewat Windows COM:

- 🤝 **Ramah SharePoint / OneDrive co-authoring** — perubahan terjadi di jendela yang terbuka dengan AutoSave aktif, sehingga rekan kerja melihatnya langsung dan tidak ada file terkunci.
- 🎨 **Objek PowerPoint asli yang bisa diedit** — kotak, *textbox*, teks multi-warna, panah, tabel, dan grafik adalah objek Office sungguhan, bukan gambar.
- ↩️ **Undo & jejak revisi asli** — edit Word memakai `UndoRecord` (satu `Ctrl+Z`) dan **Track Changes** resmi atas nama Anda.
- 📬 **Outlook & Teams tanpa persetujuan admin** — Classic Outlook via COM; Teams via inspeksi jendela, *deep-link*, *webhook*, dan pembaca cache lokal *read-only*. Tanpa registrasi aplikasi Azure, tanpa OAuth.
- ⚡ **Cepat dimulai** — *binary* lokal terpasang dan *virtual environment* Python 3.12 terisolasi (tanpa unduhan `npx`/`uvx` tiap peluncuran).
- 🌐 **Satu installer, 17 agent** — mendeteksi dan menggabungkan konfigurasi tiap agent dengan aman.

> **Catatan batasan (jujur)**
> - Hanya Windows (COM). Perlu Office desktop; Office web / mobile tidak didukung.
> - Tool Outlook butuh **Classic Outlook** (`OUTLOOK.EXE`). *New Outlook* (`olk.exe`) tidak punya COM API — kembali ke Classic lewat *toggle* "New Outlook".
> - Teams tidak bisa mengirim pesan tanpa API yang disetujui admin: `teams_open_chat` hanya mengisi chat dan **Anda menekan Enter**; pengiriman otomatis memakai *Workflow webhook*.
> - Pembaca cache Teams bersifat *best-effort* dan *read-only*: mengambil potongan teks yang terbaca, bukan API chat terstruktur.

---

## 🧩 Modul

| Modul | Aplikasi | Tools | Unggulan |
| :--- | :--- | :---: | :--- |
| `excel-live` | Excel | **64** | Workbook SharePoint terbuka, rumus & diagnostik, PivotTable, Power Query, Data Model/DAX, grafik, *conditional formatting*, VBA, *screenshot* sheet |
| `word-live` | Word | **120** | Edit langsung, Track Changes asli, undo satu langkah, komentar berutas, tabel, persamaan, diagnostik layout |
| `pptx-live` | PowerPoint | **75** | 37 tool COM live termasuk *native builder* (`add_shape`, `add_textbox`, `add_table`, `add_chart`, `add_line`, `batch_build`, `get_shape_details`, duplikasi slide/pewarisan layout) |
| `outlook-live` | Outlook (Classic) | **8** | Akun, inbox/folder, cari, baca, draf & balasan (tidak pernah kirim otomatis), kalender dengan `happening_now`, draf rapat |
| `teams-live` | Teams | **6** | **Deteksi status rapat**, *webhook* Adaptive Card, *deep-link* chat/rapat, pencarian cache lokal |

Dokumentasi per modul: [`servers/outlook-mcp-live`](./servers/outlook-mcp-live/README.md) · [`servers/teams-mcp-live`](./servers/teams-mcp-live/README.md)

---

## 🏗️ Arsitektur

```mermaid
flowchart LR
  subgraph Agents["🤖 17 AI coding agent"]
    A1["Antigravity · Claude Code · Codex"]
    A2["Cursor · Windsurf · VS Code · Kiro"]
    A3["jcode · omp · pi · opencode · Gemini CLI"]
  end
  subgraph Transport["🔌 Transport"]
    T1["stdio (default)"]
    T2["Streamable HTTP /mcp (cadangan)"]
  end
  subgraph Servers["⚙️ microsoft-office-mcp"]
    S1["excel-live"]
    S2["word-live"]
    S3["pptx-live"]
    S4["outlook-live"]
    S5["teams-live"]
  end
  subgraph Desktop["🖥️ Aplikasi Windows yang terbuka"]
    D1["Excel · Word · PowerPoint · Classic Outlook · Teams"]
    D2["☁️ SharePoint / OneDrive / Microsoft 365"]
  end
  Agents --> Transport --> Servers --> D1 --> D2
```

---

## ⚡ Instalasi (Windows 10 / 11)

> **Prasyarat:** Windows 10/11 dan Office desktop (2016+ / Microsoft 365). `install.ps1` memasang `Node.js` dan `uv` bila belum ada dan membutuhkan akses internet.

```powershell
git clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

Installer membangun *runtime*, mendaftarkan kelima server ke setiap agent yang terdeteksi (*safe merge*, cadangan `.bak-msoffice-mcp`), lalu menjalankan *handshake* JSON-RPC ke tiap server dan melaporkan total tool.

### Opsi

```powershell
.\install.ps1                                             # deteksi otomatis agent terpasang (default)
.\install.ps1 -Author "Nama Anda" -Initials "NA"          # nama untuk Track Changes Word
.\install.ps1 -Client "antigravity,claude-code,codex"     # agent tertentu (pisahkan koma)
.\install.ps1 -Client all                                 # seluruh 17 agent
.\scripts\print-config.ps1 -Client cursor                 # cetak konfigurasi siap tempel
.\uninstall.ps1 -Client all                               # hapus entri (MCP lain tidak disentuh)
```

Kunci client: `antigravity`, `claude-code`, `claude-desktop`, `codex`, `cursor`, `windsurf`, `vscode`, `copilot-cli`, `gemini-cli`, `qwen-code`, `kiro`, `cline`, `roo-code`, `opencode`, `jcode`, `omp`, `pi`.

---

## 🤖 Panduan per agent

Klik nama agent untuk membuka. Setelah instalasi, **muat ulang daftar MCP agent atau restart agent**.

<details>
<summary><strong>Google Antigravity</strong> — <code>~/.gemini/config/mcp_config.json</code></summary>

1. `.\install.ps1 -Client antigravity`
2. **Additional Options (`...`) → MCP Servers → Refresh** (atau restart).
3. Mendukung `stdio` dan Streamable HTTP.

</details>

<details>
<summary><strong>Claude Code (CLI)</strong> — lewat <code>claude mcp add --scope user</code></summary>

1. `.\install.ps1 -Client claude-code` (menjalankan `claude mcp add` untuk tiap server).
2. Cek: `claude mcp list`
3. Mulai sesi `claude` baru.

</details>

<details>
<summary><strong>Claude Desktop</strong> — <code>%APPDATA%\Claude\claude_desktop_config.json</code></summary>

1. `.\install.ps1 -Client claude-desktop`
2. Tutup total Claude Desktop (system tray) lalu buka lagi.
3. Periksa ikon tools/connectors. Hanya `stdio`.

</details>

<details>
<summary><strong>OpenAI Codex (CLI &amp; IDE)</strong> — <code>~/.codex/config.toml</code></summary>

1. `.\install.ps1 -Client codex` (menambah blok `[mcp_servers.*]` dengan *timeout* longgar).
2. Cek: `codex mcp list`
3. Restart sesi Codex / ekstensi IDE.

</details>

<details>
<summary><strong>Cursor</strong> — <code>~/.cursor/mcp.json</code></summary>

1. `.\install.ps1 -Client cursor`
2. **Cursor Settings → Features → MCP** → refresh.

</details>

<details>
<summary><strong>Windsurf</strong> — <code>~/.codeium/windsurf/mcp_config.json</code></summary>

1. `.\install.ps1 -Client windsurf`
2. Panel Cascade → ikon MCP → refresh. (Mode HTTP memakai `serverUrl`.)

</details>

<details>
<summary><strong>VS Code + Copilot / Copilot CLI</strong> — <code>%APPDATA%\Code\User\mcp.json</code> · <code>~/.copilot/mcp-config.json</code></summary>

- VS Code: `.\install.ps1 -Client vscode`, lalu **Developer: Reload Window**.
- Copilot CLI: `.\install.ps1 -Client copilot-cli`.

</details>

<details>
<summary><strong>Gemini CLI &amp; Qwen Code</strong> — <code>~/.gemini/settings.json</code> · <code>~/.qwen/settings.json</code></summary>

1. `.\install.ps1 -Client gemini-cli` atau `-Client qwen-code`
2. Restart CLI lalu jalankan `/mcp`.

</details>

<details>
<summary><strong>Kiro, Cline, Roo Code</strong></summary>

- Kiro: `.\install.ps1 -Client kiro` (`~/.kiro/settings/mcp.json`)
- Cline: `.\install.ps1 -Client cline` (`globalStorage` VS Code)
- Roo Code: `.\install.ps1 -Client roo-code` (`globalStorage` VS Code)

</details>

<details>
<summary><strong>opencode</strong> — <code>~/.config/opencode/opencode.json</code></summary>

1. `.\install.ps1 -Client opencode` (menulis entri `mcp` dengan `type: local`).
2. Restart `opencode`.

</details>

<details>
<summary><strong>jcode</strong> — <code>~/.jcode/mcp.json</code></summary>

1. `.\install.ps1 -Client jcode` (mendeteksi `servers` vs `mcpServers`, entri lama dipertahankan).
2. Restart `jcode`. Hanya `stdio`.

</details>

<details>
<summary><strong>Oh My Pi (<code>omp</code>) &amp; Pi (<code>pi</code>)</strong> — <code>~/.omp/agent/mcp.json</code> · <code>~/.pi/agent/mcp.json</code></summary>

- omp: `.\install.ps1 -Client omp`
- pi: `.\install.ps1 -Client pi` — butuh `pi install npm:pi-mcp-adapter`; jalankan `/mcp` untuk verifikasi.

</details>

---

## 🛡️ Jembatan HTTP (cadangan)

Jika sebuah agent menjalankan MCP host di sesi yang tidak bisa melihat jendela Office Anda, jalankan server di sesi interaktif Anda dan sambungkan lewat Streamable HTTP:

```powershell
.\scripts\switch-transport.ps1 -Mode http -Client auto
.\scripts\start-http-bridge.ps1        # 8765 excel · 8766 word · 8767 pptx · 8768 outlook · 8769 teams
# ... nanti
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio -Client auto
```

Semua port hanya terikat ke `127.0.0.1`.

---

## 🔐 Keamanan & privasi

- Server berjalan **lokal** dan hanya berbicara dengan aplikasi desktop Anda; proyek ini tidak mengunggah apa pun.
- Draf dan balasan Outlook **tidak pernah dikirim otomatis**; *deep-link* chat Teams tidak pernah kirim otomatis.
- Memberi agent kendali COM atas Office itu kuat: tinjau perubahan, aktifkan AutoSave/riwayat versi, dan waspadai *prompt* serta dokumen yang tidak tepercaya.
- Penggabungan konfigurasi installer membuat cadangan `*.bak-msoffice-mcp` di samping tiap file yang diubah.

---

## 🧪 Verifikasi

```powershell
.\servers\word-mcp-live\.venv\Scripts\python.exe .\scripts\verify_all.py
```

Menjalankan `initialize → tools/list` ke kelima server dan mencetak total tool.

---

## 🗺️ Roadmap

- [x] Server live Excel, Word, PowerPoint dengan *native builder* PowerPoint
- [x] Server COM Outlook (Classic) dan server Teams tanpa persetujuan admin
- [x] Auto-installer 17 agent, dokumentasi dwibahasa
- [ ] Mode Microsoft Graph opsional untuk New Outlook / chat Teams penuh (butuh persetujuan tenant)
- [ ] Alur lintas aplikasi (mis. rentang Excel → grafik PowerPoint → draf Outlook)

---

## 👤 Pembuat & lisensi

**Fattah Pradipta Kumara** · [MIT](./LICENSE)

Dibangun di atas dan memperluas [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel), [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live), dan [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live) (MIT).
