param(
    [string]$Author = $env:USERNAME,
    [string]$Initials = "",
    [ValidateSet("full", "live")]
    [string]$Profile = "full"
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot

if ([string]::IsNullOrWhiteSpace($Initials)) {
    $clean = ($Author -replace '[^A-Za-z]', '').ToUpper()
    if ($clean.Length -ge 2) { $Initials = $clean.Substring(0, 2) }
    elseif ($clean.Length -eq 1) { $Initials = $clean }
    else { $Initials = "AI" }
}

$liveOnly = if ($Profile -eq "live") { "1" } else { "0" }
$safeAuthor = $Author -replace "'", "''"
$safeInitials = $Initials -replace "'", "''"
$safeRepo = $RepoRoot -replace "'", "''"

Write-Host "Menyalakan Office Live Streamable-HTTP Bridge (profile: $Profile) di sesi Desktop Windows..." -ForegroundColor Cyan

# 1. Excel Live HTTP Proxy -> http://127.0.0.1:8765/mcp
Start-Process -FilePath "$RepoRoot\servers\word-mcp-live\.venv\Scripts\python.exe" `
    -ArgumentList "`"$RepoRoot\scripts\excel_http_proxy.py`"" `
    -WorkingDirectory $RepoRoot `
    -WindowStyle Minimized

# 2. Word Live HTTP -> http://127.0.0.1:8766/mcp
$shellExe = if (Get-Command "pwsh.exe" -ErrorAction SilentlyContinue) { "pwsh.exe" } else { "powershell.exe" }
Start-Process -FilePath $shellExe `
    -ArgumentList "-NoProfile -Command `"`$env:MCP_TRANSPORT='streamable-http'; `$env:MCP_HOST='127.0.0.1'; `$env:MCP_PORT='8766'; `$env:MCP_PATH='/mcp'; `$env:MCP_AUTHOR='$safeAuthor'; `$env:MCP_AUTHOR_INITIALS='$safeInitials'; `$env:PYTHONUTF8='1'; `$env:MCP_LIVE_ONLY='$liveOnly'; & '$safeRepo\servers\word-mcp-live\.venv\Scripts\word-mcp-live.exe'`"" `
    -WorkingDirectory "$RepoRoot\servers\word-mcp-live" `
    -WindowStyle Minimized

# 3. PowerPoint Live HTTP -> http://127.0.0.1:8767/mcp
Start-Process -FilePath $shellExe `
    -ArgumentList "-NoProfile -Command `"`$env:MCP_AUTHOR='$safeAuthor'; `$env:MCP_AUTHOR_INITIALS='$safeInitials'; `$env:PYTHONUTF8='1'; `$env:MCP_LIVE_ONLY='$liveOnly'; & '$safeRepo\servers\pptx-mcp-live\.venv\Scripts\ppt_mcp_server.exe' --transport http --port 8767`"" `
    -WorkingDirectory "$RepoRoot\servers\pptx-mcp-live" `
    -WindowStyle Minimized

# 4. Outlook Live HTTP -> http://127.0.0.1:8768/mcp
Start-Process -FilePath "$RepoRoot\servers\outlook-mcp-live\.venv\Scripts\outlook-mcp-live.exe" `
    -ArgumentList "--transport http --port 8768" `
    -WorkingDirectory "$RepoRoot\servers\outlook-mcp-live" `
    -WindowStyle Minimized

# 5. Teams Live HTTP -> http://127.0.0.1:8769/mcp
Start-Process -FilePath "$RepoRoot\servers\teams-mcp-live\.venv\Scripts\teams-mcp-live.exe" `
    -ArgumentList "--transport http --port 8769" `
    -WorkingDirectory "$RepoRoot\servers\teams-mcp-live" `
    -WindowStyle Minimized

Write-Host "Kelima server aktif di background (minimized):" -ForegroundColor Green
Write-Host "  - Excel Live      : http://127.0.0.1:8765/mcp"
Write-Host "  - Word Live       : http://127.0.0.1:8766/mcp"
Write-Host "  - PowerPoint Live : http://127.0.0.1:8767/mcp"
Write-Host "  - Outlook Live    : http://127.0.0.1:8768/mcp"
Write-Host "  - Teams Live      : http://127.0.0.1:8769/mcp"
