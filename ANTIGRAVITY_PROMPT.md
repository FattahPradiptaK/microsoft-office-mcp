# Prompt Copy-Paste untuk AI Agent — `microsoft-office-mcp`

> **Dibuat oleh Fattah Pradipta Kumara**

Tempel ke chat Antigravity / Claude Code / Codex / Cursor / jcode / omp / pi di PC Windows mana pun:

```text
Pasang dan verifikasi "microsoft-office-mcp" (Excel, Word, PowerPoint, Outlook Classic, Teams — 279 tools full / 168 tools live-only) di PC Windows ini sampai selesai, tanpa bertanya kecuali ada blokir izin:

1. Pastikan `git` tersedia, lalu clone https://github.com/FattahPradiptaK/microsoft-office-mcp.git ke C:\GitHub\microsoft-office-mcp (atau $env:USERPROFILE\microsoft-office-mcp bila C:\GitHub tidak diizinkan).
2. Jalankan: powershell -ExecutionPolicy Bypass -File "<path_repo>\install.ps1"
   (otomatis mendeteksi semua AI coding agent yang terpasang dan menggabungkan konfigurasi dengan aman; tambahkan `-Profile live` bila ingin mode ringan khusus dokumen yang sedang terbuka).
3. Pastikan scripts\verify_all.py melaporkan "ALL 5 LIVE OFFICE MCP SERVERS PASSED (full=279 tools, live=168 tools)".
4. Laporkan ringkasan hasil dan daftar agent yang berhasil dikonfigurasi. Ingatkan saya untuk me-refresh/restart agent.
```

Catatan: tool Outlook membutuhkan **Classic Outlook** (bukan New Outlook).
