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
  <img src="https://img.shields.io/badge/MCP_Tools-279_Full_(168_Live)-1E8E5A?style=flat-square" alt="279 Full / 168 Live Tools">
  <img src="https://img.shields.io/badge/Excel-64_Tools-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/Word-120_Full_(45_Live)-2B579A?style=flat-square&logo=microsoftword&logoColor=white" alt="Word">
  <img src="https://img.shields.io/badge/PowerPoint-76_Full_(40_Live)-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Outlook-12_Tools-0078D4?style=flat-square&logo=microsoftoutlook&logoColor=white" alt="Outlook">
  <img src="https://img.shields.io/badge/Teams-7_Tools-6264A7?style=flat-square&logo=microsoftteams&logoColor=white" alt="Teams">
</p>
<p>
  <a href="https://github.com/FattahPradiptaK/microsoft-office-mcp/releases"><img src="https://img.shields.io/github/v/release/FattahPradiptaK/microsoft-office-mcp?style=flat-square&color=0B5EA8" alt="Release"></a>
  <img src="https://img.shields.io/badge/AI_Agent-17_Didukung-7C3AED?style=flat-square" alt="17 agent">
  <img src="https://img.shields.io/badge/Platform-Windows_10_%2F_11-0078D6?style=flat-square&logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/Lisensi-MIT-F59E0B?style=flat-square" alt="MIT">
  <img src="https://img.shields.io/badge/Pembuat-Fattah_Pradipta_Kumara-0D2B4E?style=flat-square" alt="Author">
</p>

<p>
  <a href="#install"><strong>⚡ Instalasi</strong></a> ·
  <a href="#agents"><strong>🤖 Panduan per agent</strong></a> ·
  <a href="#try-it"><strong>💬 Contoh prompt</strong></a> ·
  <a href="#troubleshooting"><strong>🩺 Troubleshooting</strong></a> ·
  <a href="./CHANGELOG.md"><strong>📝 Changelog</strong></a>
</p>

</div>

---

<a id="why"></a>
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

<a id="modules"></a>
## 🧩 Modul

| Modul | Aplikasi | Full | Live (`-Profile live`) | Unggulan |
| :--- | :--- | :---: | :---: | :--- |
| `excel-live` | Excel | **64** | **64** | Workbook SharePoint terbuka, rumus & diagnostik, PivotTable, Power Query, Data Model/DAX, grafik, *conditional formatting*, VBA, *screenshot* sheet |
| `word-live` | Word | **120** | **45** | Edit langsung dengan supresi `ScreenUpdating` & `UndoRecord`, Track Changes asli, komentar berutas, tabel, persamaan, diagnostik layout (45 tool COM live + 75 `python-docx`) |
| `pptx-live` | PowerPoint | **76** | **40** | 39 tool COM live (executor STA COM khusus, *fallback* ROT/SharePoint) + `get_server_info`: *native builder* (`add_shape`, `add_textbox`, `add_table`, `add_chart`, `add_line`, `batch_build`, `list_layouts`, `get_shape_details`, duplikasi slide/pewarisan layout) |
| `outlook-live` | Outlook (Classic) | **12** | **12** | STA COM + baca/cari cepat via MAPI `GetTable`, `list_folders`, `save_attachments`, `mark_read`, `move_email`, draf & balasan dengan *fallback* `mailto:` (tidak pernah kirim otomatis), kalender (`happening_now`), draf rapat |
| `teams-live` | Teams | **7** | **7** | Eksekusi *async*, **deteksi status rapat**, *webhook* Adaptive Card, *deep-link* chat/rapat, pencarian cache Teams v2 (UTF-8 + UTF-16LE + LevelDB Snappy) & `teams_list_recent_chats` |
| **Total** | | **279** | **168** | `-Profile full` (default) mendaftarkan semua tool; `-Profile live` (`MCP_LIVE_ONLY=1`) hanya memuat tool COM live untuk Word & PowerPoint |

Dokumentasi per modul: [`servers/outlook-mcp-live`](./servers/outlook-mcp-live/README.md) · [`servers/teams-mcp-live`](./servers/teams-mcp-live/README.md)

---

<a id="try-it"></a>
## 💬 Contoh prompt untuk dicoba

Setelah terpasang, coba minta agent Anda:

| Aplikasi | Contoh prompt |
| :--- | :--- |
| 📗 Excel | *"Baca sheet aktif dan jelaskan bagaimana total di C42 dihitung."* · *"Cari error #REF! di workbook terbuka dan lacak sumbernya."* |
| 📘 Word | *"Dengan Track Changes aktif, rapikan ringkasan eksekutif dokumen yang terbuka."* · *"Daftar semua komentar dan usulkan balasannya."* |
| 📙 PowerPoint | *"Periksa gaya slide 3, lalu tambahkan slide ringkasan setelahnya memakai shape asli dengan gaya yang sama."* |
| 📬 Outlook | *"Ringkas email belum terbaca hari ini dan buatkan draf balasan (jangan kirim) untuk yang pertama."* · *"Apa jadwal kalender saya minggu ini?"* |
| 💬 Teams | *"Apakah saya sedang ikut rapat sekarang? Rapat apa?"* · *"Buka chat Teams ke `nama@kantor.com` dengan draf ringkasan ini."* |
| 🔗 Lintas aplikasi | *"Ambil total dari sheet Excel terbuka, buat grafik asli di slide PowerPoint terbuka, dan buat draf email Outlook-nya."* |

> Tips: minta agent memanggil `ppt_live_get_shape_details` sebelum membuat slide baru agar hasilnya mengikuti template Anda.

---

<a id="architecture"></a>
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

<a id="install"></a>
## ⚡ Instalasi (Windows 10 / 11)

> **Prasyarat:** Windows 10/11 dan Office desktop (2016+ / Microsoft 365). `install.ps1` memasang `Node.js` dan `uv` bila belum ada dan membutuhkan akses internet.

```powershell
git clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git C:\GitHub\microsoft-office-mcp
cd C:\GitHub\microsoft-office-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

Installer membangun *runtime*, mendaftarkan kelima server ke setiap agent yang terdeteksi (*safe merge*, cadangan `.bak-msoffice-mcp`), lalu menjalankan *handshake* JSON-RPC ke tiap server dan melaporkan total tool (harapan: **279** pada profil `full`, **168** pada profil `live`).

### Opsi

```powershell
.\install.ps1                                                   # deteksi otomatis agent terpasang (default: profil full, 279 tools)
.\install.ps1 -Profile live                                     # profil ringkas khusus COM live untuk Word & PowerPoint (168 tools)
.\install.ps1 -Author "Nama Anda" -Initials "NA"                # nama untuk Track Changes Word
.\install.ps1 -Client "antigravity,claude-code,codex"           # agent tertentu (pisahkan koma)
.\install.ps1 -Client all                                       # seluruh 17 agent
.\scripts\switch-transport.ps1 -Mode stdio -Profile live        # ganti profil full/live pada agent yang sudah terpasang
.\scripts\print-config.ps1 -Client cursor                       # cetak konfigurasi siap tempel (mendukung -Profile live)
.\uninstall.ps1 -Client all                                     # hapus entri (MCP lain tidak disentuh)
```

> **Memilih profil (`-Profile full|live`)**
> - **`full` (default, 279 tools):** mendaftarkan semua tool COM live ditambah tool file tertutup `python-docx` (75) dan `python-pptx` (36).
> - **`live` (168 tools):** menyetel `MCP_LIVE_ONLY=1` untuk `word-live` (45 tools) dan `pptx-live` (40 tools), sehingga konteks tool lebih ringkas dan agent tidak salah memilih tool file tertutup pada dokumen SharePoint/OneDrive yang terbuka.

Kunci client: `antigravity`, `claude-code`, `claude-desktop`, `codex`, `cursor`, `windsurf`, `vscode`, `copilot-cli`, `gemini-cli`, `qwen-code`, `kiro`, `cline`, `roo-code`, `opencode`, `jcode`, `omp`, `pi`.

> Hanya ingin beberapa aplikasi? Hapus entri `*-live` yang tidak diinginkan dari konfigurasi MCP agent Anda.

### Pembaruan (Update)

```powershell
cd C:\GitHub\microsoft-office-mcp
git pull
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

---

<a id="agents"></a>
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

<a id="http-bridge"></a>
## 🛡️ Jembatan HTTP (cadangan)

Jika sebuah agent menjalankan MCP host di sesi yang tidak bisa melihat jendela Office Anda, jalankan server di sesi interaktif Anda dan sambungkan lewat Streamable HTTP:

```powershell
.\scripts\switch-transport.ps1 -Mode http -Client auto   # tambah -Profile live untuk mode ringkas
.\scripts\start-http-bridge.ps1                          # 8765 excel · 8766 word · 8767 pptx · 8768 outlook · 8769 teams (mendukung -Profile live)
# ... nanti
.\scripts\stop-http-bridge.ps1
.\scripts\switch-transport.ps1 -Mode stdio -Client auto
```

Semua port hanya terikat ke `127.0.0.1`. (Claude Desktop dan jcode hanya mendukung `stdio` dan otomatis dilewati di mode HTTP.)

---

<a id="troubleshooting"></a>
## 🩺 Troubleshooting

| Gejala | Kemungkinan penyebab | Solusi |
| :--- | :--- | :--- |
| Agent tidak menampilkan server | Konfigurasi belum dimuat ulang | Refresh/restart agent; jalankan `.\scripts\print-config.ps1 -Client <nama>` untuk membandingkan |
| Tidak bisa melihat dokumen terbuka / "operation unavailable" | MCP host berjalan di sesi terisolasi, atau Office dan agent berjalan di level hak akses berbeda | Pakai [jembatan HTTP](#http-bridge); jalankan Office dan agent sama-sama tanpa *Run as Administrator* |
| Tool Outlook gagal atau kosong | Anda memakai **New Outlook** (`olk.exe`) | Beralih ke Classic Outlook (matikan *toggle* "New Outlook") |
| Kalender terlihat kosong | Rentang waktu terlalu sempit atau kalender berbeda | Perbesar `days_back` / `days_ahead`; cek kalender default profil yang aktif |
| Panggilan Office macet | Ada dialog modal terbuka atau Excel sedang dalam mode edit sel | Tutup dialog / tekan Esc, lalu coba lagi |
| `install.ps1` diblokir | Kebijakan eksekusi PowerShell | Jalankan sesuai contoh (`-ExecutionPolicy Bypass`); AppLocker/AV kantor mungkin perlu izin IT untuk `.exe` lokal |
| Error penggabungan konfigurasi JSON | File konfigurasi agent berisi komentar (JSONC) | Pakai `print-config.ps1` dan tempel entri secara manual |
| `pptx-live` gagal start (`mcp.server.fastmcp`) | Terpasang MCP SDK 2.x | Jalankan ulang `install.ps1` (mengunci `mcp<2`) |
| Pesan Teams tidak terkirim | Memang dirancang demikian | `teams_open_chat` hanya mengisi kotak ketik; tekan **Enter** di Teams (atau pakai *webhook*) |
| `teams_read_local_cache` sedikit hasil | Cache bersifat *best-effort*; Teams klasik tidak didukung | Khusus Teams v2; coba `query` yang lebih spesifik |

Masih bermasalah? Jalankan `.\servers\word-mcp-live\.venv\Scripts\python.exe .\scripts\verify_all.py` dan buka *issue* dengan menyertakan output-nya.

---

<a id="faq"></a>
## ❓ FAQ

- **Apakah jalan di macOS / Linux?** Tidak — proyek ini memakai Windows COM.
- **Apakah aman untuk SharePoint co-authoring?** Edit masuk lewat jendela Office terbuka dengan AutoSave, jadi tersinkronisasi seperti edit manual. Tinjau perubahan AI seperti meninjau kerja rekan, dan aktifkan riwayat versi.
- **Apakah proyek ini mengirim data saya ke mana pun?** Server berjalan lokal dan tidak mengunggah apa pun. Perlu diingat bahwa AI agent yang Anda pakai mengirim konteks yang dibaca ke penyedia modelnya sesuai kebijakan mereka.
- **Apakah butuh izin Azure / admin IT?** Tidak untuk semua tool yang ada saat ini. Mode berbasis Microsoft Graph (untuk New Outlook / chat Teams penuh) butuh persetujuan tenant dan ada di roadmap.
- **Apakah bisa mengirim email saya secara otomatis?** Tidak. Draf dibuka untuk Anda tinjau sendiri.

---

<a id="security"></a>
## 🔐 Keamanan & privasi

- Server berjalan **lokal** dan hanya berbicara dengan aplikasi desktop Anda.
- Draf dan balasan Outlook **tidak pernah dikirim otomatis**; *deep-link* chat Teams tidak pernah kirim otomatis.
- Memberi agent kendali COM atas Office itu kuat: tinjau perubahan, aktifkan AutoSave/riwayat versi, dan waspadai *prompt* serta dokumen yang tidak tepercaya.
- Penggabungan konfigurasi installer membuat cadangan `*.bak-msoffice-mcp` di samping tiap file yang diubah.

---

<a id="verify"></a>
## 🧪 Verifikasi

```powershell
.\servers\word-mcp-live\.venv\Scripts\python.exe .\scripts\verify_all.py
```

Menjalankan `initialize → tools/list` ke kelima server pada profil **`full`** (**279 tools**) dan **`live`** (**168 tools**) serta mencetak jumlah tool per server dan total (gunakan `--profile full` atau `--profile live` untuk menguji satu profil).

---

<a id="roadmap"></a>
## 🗺️ Roadmap

- [x] Server live Excel, Word, PowerPoint dengan *native builder* PowerPoint
- [x] Server COM Outlook (Classic) dan server Teams tanpa persetujuan admin
- [x] Auto-installer 17 agent, dokumentasi dwibahasa
- [ ] Mode Microsoft Graph opsional untuk New Outlook / chat Teams penuh (butuh persetujuan tenant)
- [ ] Alur lintas aplikasi (mis. rentang Excel → grafik PowerPoint → draf Outlook)

---

<a id="contributing"></a>
## 🤝 Kontribusi

*Issue* dan *pull request* sangat diterima. Sebelum membuka PR, jalankan `scripts/verify_all.py` dan pastikan tidak ada *path* pribadi atau nama dokumen internal yang ikut masuk. Lihat [Changelog](./CHANGELOG.md) untuk riwayat rilis.

---

## 👤 Pembuat & lisensi

**Fattah Pradipta Kumara** · [MIT](./LICENSE)

Dibangun di atas dan memperluas [`sbroenne/mcp-server-excel`](https://github.com/sbroenne/mcp-server-excel), [`ykarapazar/word-mcp-live`](https://github.com/ykarapazar/word-mcp-live), dan [`ykarapazar/pptx-mcp-live`](https://github.com/ykarapazar/pptx-mcp-live) (MIT).
