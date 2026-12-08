# Prompt Copy-Paste Antigravity — `microsoft-office-mcp`

> **Created by Fattah Pradipta Kumara**

Setelah repositori ini Anda *push* ke GitHub (ganti `<USERNAME_GITHUB_ANDA>` dengan username GitHub Anda), cukup *copy-paste* prompt di bawah ini ke chat **Antigravity** di laptop/PC Windows mana pun:

```text
Pasang dan verifikasi "microsoft-office-mcp" (Excel, Word, PowerPoint Live COM — 259 tools native editable) di device Windows ini hingga selesai tanpa bertanya kecuali ada blokir izin:

1. Pastikan `git` tersedia, lalu clone repo `https://github.com/<USERNAME_GITHUB_ANDA>/microsoft-office-mcp.git` ke `C:\GitHub\microsoft-office-mcp` (atau `$env:USERPROFILE\microsoft-office-mcp` bila `C:\GitHub` tidak diizinkan).
2. Jalankan installer otomatis:
   `powershell -ExecutionPolicy Bypass -File "<path_repo>\install.ps1"`
3. Pastikan hasil `verify_all.py` melaporkan `ALL 3 LIVE OFFICE MCP SERVERS PASSED (259 TOTAL TOOLS READY)` (`excel-live`: 64 tools, `word-live`: 120 tools, `pptx-live`: 75 tools termasuk 12 native editable builder tools) dan entri sudah tergabung aman di `$env:USERPROFILE\.gemini\config\mcp_config.json` tanpa menghapus MCP server lain.
4. Laporkan ringkasan hasil verifikasi dan ingatkan saya untuk klik Refresh di menu `Additional Options (...) > MCP Servers`.
```
