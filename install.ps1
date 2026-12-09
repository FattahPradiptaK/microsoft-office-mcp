<#
.SYNOPSIS
    One-Click Installer for microsoft-office-mcp (Created by Fattah Pradipta Kumara).
.DESCRIPTION
    Installs and configures the unified Microsoft Office Live MCP suite (Excel, Word, PowerPoint,
    Outlook Classic, and Microsoft Teams). Builds isolated local runtimes (Node native
    binary + Python 3.12 uv virtual environments), auto-detects installed AI coding agents
    (Antigravity, Claude Code, Claude Desktop, OpenAI Codex, Cursor, Windsurf, VS Code Copilot,
    Gemini CLI, Qwen Code, Kiro, Cline, Roo Code, opencode, jcode, omp, pi), and verifies all tools across full/live profiles.
#>
param(
    [string]$Author = $env:USERNAME,
    [string]$Initials = "",
    [string]$Client = "auto",
    [ValidateSet("stdio", "http")]
    [string]$Transport = "stdio",
    [ValidateSet("full", "live")]
    [string]$Profile = "full",
    [switch]$SkipVerify
)

$ErrorActionPreference = "Stop"
$RepoRoot = $PSScriptRoot
. (Join-Path $RepoRoot "scripts\lib\Clients.ps1")

if ([string]::IsNullOrWhiteSpace($Initials)) {
    $Initials = Get-AuthorInitials $Author
}

Write-Host "==================================================================" -ForegroundColor Cyan
Write-Host " microsoft-office-mcp Installer — by Fattah Pradipta Kumara" -ForegroundColor Cyan
Write-Host " Repo Root : $RepoRoot"
Write-Host " Author    : $Author ($Initials) | Client: $Client | Mode: $Transport | Profile: $Profile"
Write-Host "==================================================================" -ForegroundColor Cyan

# 1. Check / Install Prerequisites (Node.js + uv)
if (-not (Get-Command "npm" -ErrorAction SilentlyContinue)) {
    Write-Host "[1/4] Node.js/npm belum ditemukan. Mencoba instalasi via winget..." -ForegroundColor Yellow
    winget install --id OpenJS.NodeJS.LTS -e --accept-package-agreements --accept-source-agreements
    $env:Path = [System.Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path", "User")
}
if (-not (Get-Command "npm" -ErrorAction SilentlyContinue)) {
    throw "npm masih belum ditemukan. Silakan instal Node.js LTS (https://nodejs.org) lalu jalankan ulang install.ps1."
}

if (-not (Get-Command "uv" -ErrorAction SilentlyContinue)) {
    $uvLocal = Join-Path $env:USERPROFILE ".local\bin\uv.exe"
    if (Test-Path $uvLocal) {
        $env:Path = "$(Split-Path $uvLocal);$env:Path"
    } else {
        Write-Host "[1/4] Menginstal uv (Python package manager)..." -ForegroundColor Yellow
        powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
        $env:Path = "$env:USERPROFILE\.local\bin;$env:Path"
    }
}
if (-not (Get-Command "uv" -ErrorAction SilentlyContinue)) {
    throw "uv gagal ditemukan setelah instalasi. Pastikan koneksi internet aktif."
}
Write-Host "[1/4] Prasyarat OK (npm & uv siap)." -ForegroundColor Green

# 2. Install Excel Live MCP (@sbroenne/mcp-server-excel)
Write-Host "[2/4] Memasang Excel Live MCP (@sbroenne/mcp-server-excel)..." -ForegroundColor Cyan
npm install --prefix "$RepoRoot\servers\excel-mcp" --no-audit --no-fund
$excelExeObj = Get-ChildItem "$RepoRoot\servers\excel-mcp\node_modules\@sbroenne" -Recurse -Filter "mcp-excel.exe" | Select-Object -First 1
if (-not $excelExeObj) {
    throw "mcp-excel.exe tidak ditemukan setelah npm install."
}
Write-Host "      -> $($excelExeObj.FullName)" -ForegroundColor DarkGray

# 3. Rebuild clean Python 3.12 virtualenvs (ensures .exe shims match current RepoRoot path)
Write-Host "[3/4] Memasang Word Live MCP & PowerPoint Live MCP (Python 3.12 + pywin32)..." -ForegroundColor Cyan

uv venv "$RepoRoot\servers\word-mcp-live\.venv" --python 3.12 --clear
$wordPy = "$RepoRoot\servers\word-mcp-live\.venv\Scripts\python.exe"
uv pip install --python $wordPy -e "$RepoRoot\servers\word-mcp-live" pywin32 pillow

uv venv "$RepoRoot\servers\pptx-mcp-live\.venv" --python 3.12 --clear
$pptxPy = "$RepoRoot\servers\pptx-mcp-live\.venv\Scripts\python.exe"
uv pip install --python $pptxPy -e "$RepoRoot\servers\pptx-mcp-live" "mcp[cli]>=1.8.0,<2.0.0" pywin32 pillow

uv venv "$RepoRoot\servers\outlook-mcp-live\.venv" --python 3.12 --clear
$outlookPy = "$RepoRoot\servers\outlook-mcp-live\.venv\Scripts\python.exe"
uv pip install --python $outlookPy -e "$RepoRoot\servers\outlook-mcp-live"

uv venv "$RepoRoot\servers\teams-mcp-live\.venv" --python 3.12 --clear
$teamsPy = "$RepoRoot\servers\teams-mcp-live\.venv\Scripts\python.exe"
uv pip install --python $teamsPy -e "$RepoRoot\servers\teams-mcp-live"

& $wordPy -c "import win32com.client, pythoncom; print('      -> word-live win32com OK')"
& $pptxPy -c "import win32com.client, pythoncom; print('      -> pptx-live win32com OK')"
& $outlookPy -c "import win32com.client, pythoncom; print('      -> outlook-live win32com OK')"

# 4. Register in Client MCP Configuration(s) (Safe Merge — preserves other MCP servers!)
Write-Host "[4/4] Mendaftarkan konfigurasi MCP (safe merge)..." -ForegroundColor Cyan
& "$RepoRoot\scripts\switch-transport.ps1" -Mode $Transport -Client $Client -Author $Author -Initials $Initials -Profile $Profile

# 5. End-to-End Handshake Verification
if (-not $SkipVerify -and $Transport -eq "stdio") {
    Write-Host "`nMenjalankan verifikasi handshake JSON-RPC (profile: $Profile)..." -ForegroundColor Cyan
    & $wordPy "$RepoRoot\scripts\verify_all.py" --profile $Profile
    if ($LASTEXITCODE -ne 0) {
        throw "Verifikasi handshake MCP gagal (exit code $LASTEXITCODE)."
    }
}

Write-Host "`n==================================================================" -ForegroundColor Green
Write-Host " INSTALASI microsoft-office-mcp SELESAI 100%!" -ForegroundColor Green
Write-Host " Silakan reload MCP Servers / restart aplikasi AI coding agent Anda." -ForegroundColor Green
Write-Host "==================================================================" -ForegroundColor Green
