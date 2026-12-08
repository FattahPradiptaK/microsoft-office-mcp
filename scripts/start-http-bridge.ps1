param(
    [string]$Author = $env:USERNAME,
    [string]$Initials = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot

if ([string]::IsNullOrWhiteSpace($Initials)) {
    $clean = ($Author -replace '[^A-Za-z]', '').ToUpper()
    if ($clean.Length -ge 2) { $Initials = $clean.Substring(0, 2) }
    elseif ($clean.Length -eq 1) { $Initials = $clean }
    else { $Initials = "AI" }
}

Write-Host "Menyalakan Office Live Streamable-HTTP Bridge di sesi Desktop Windows..." -ForegroundColor Cyan

# 1. Excel Live HTTP Proxy -> http://127.0.0.1:8765/mcp
Start-Process -FilePath "$RepoRoot\servers\word-mcp-live\.venv\Scripts\python.exe" `
    -ArgumentList "`"$RepoRoot\scripts\excel_http_proxy.py`"" `
    -WorkingDirectory $RepoRoot `
    -WindowStyle Minimized

# 2. Word Live HTTP -> http://127.0.0.1:8766/mcp
$shellExe = if (Get-Command "pwsh.exe" -ErrorAction SilentlyContinue) { "pwsh.exe" } else { "powershell.exe" }
Start-Process -FilePath $shellExe `
    -ArgumentList "-NoProfile -Command `"`$env:MCP_TRANSPORT='streamable-http'; `$env:MCP_HOST='127.0.0.1'; `$env:MCP_PORT='8766'; `$env:MCP_PATH='/mcp'; `$env:MCP_AUTHOR='$Author'; `$env:MCP_AUTHOR_INITIALS='$Initials'; `$env:PYTHONUTF8='1'; & '$RepoRoot\servers\word-mcp-live\.venv\Scripts\word-mcp-live.exe'`"" `
    -WorkingDirectory "$RepoRoot\servers\word-mcp-live" `
    -WindowStyle Minimized

# 3. PowerPoint Live HTTP -> http://127.0.0.1:8767/mcp
Start-Process -FilePath "$RepoRoot\servers\pptx-mcp-live\.venv\Scripts\ppt_mcp_server.exe" `
    -ArgumentList "--transport http --port 8767" `
    -WorkingDirectory "$RepoRoot\servers\pptx-mcp-live" `
    -WindowStyle Minimized

Write-Host "Ketiga server aktif di background (minimized):" -ForegroundColor Green
Write-Host "  - Excel Live      : http://127.0.0.1:8765/mcp"
Write-Host "  - Word Live       : http://127.0.0.1:8766/mcp"
Write-Host "  - PowerPoint Live : http://127.0.0.1:8767/mcp"
