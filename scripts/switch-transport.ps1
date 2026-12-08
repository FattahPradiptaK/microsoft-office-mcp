param(
    [ValidateSet("stdio", "http")]
    [string]$Mode = "stdio",
    [ValidateSet("antigravity", "claude", "cursor", "all")]
    [string]$Client = "antigravity",
    [string]$Author = $env:USERNAME,
    [string]$Initials = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot

if ([string]::IsNullOrWhiteSpace($Initials)) {
    $words = ($Author -split '\s+') | Where-Object { $_ -match '[A-Za-z]' }
    if ($words.Count -ge 2) {
        $Initials = (($words | ForEach-Object { ($_ -replace '[^A-Za-z]', '').Substring(0, 1) }) -join '').ToUpper()
    } else {
        $clean = ($Author -replace '[^A-Za-z]', '').ToUpper()
        if ($clean.Length -ge 2) { $Initials = $clean.Substring(0, 2) }
        elseif ($clean.Length -eq 1) { $Initials = $clean }
        else { $Initials = "AI" }
    }
}

function ConvertTo-HashtableRecursive($InputObject) {
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $ht = [ordered]@{}
        foreach ($k in $InputObject.Keys) {
            $ht[$k] = ConvertTo-HashtableRecursive $InputObject[$k]
        }
        return $ht
    }
    if ($InputObject -is [System.Collections.IEnumerable] -and -not ($InputObject -is [string])) {
        $arr = @()
        foreach ($item in $InputObject) {
            $arr += ,(ConvertTo-HashtableRecursive $item)
        }
        return $arr
    }
    if ($InputObject -is [psobject] -and $InputObject.PSObject.Properties.Count -gt 0 -and
        -not ($InputObject -is [ValueType]) -and -not ($InputObject -is [string])) {
        $ht = [ordered]@{}
        foreach ($prop in $InputObject.PSObject.Properties) {
            $ht[$prop.Name] = ConvertTo-HashtableRecursive $prop.Value
        }
        return $ht
    }
    return $InputObject
}

if ($Mode -eq "stdio") {
    $excelExeObj = Get-ChildItem "$RepoRoot\servers\excel-mcp\node_modules\@sbroenne" -Recurse -Filter "mcp-excel.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $excelExeObj) {
        throw "mcp-excel.exe belum terpasang. Jalankan install.ps1 terlebih dahulu."
    }
    $newEntries = [ordered]@{
        "excel-live" = [ordered]@{
            command = $excelExeObj.FullName
            args    = @()
        }
        "word-live"  = [ordered]@{
            command = "$RepoRoot\servers\word-mcp-live\.venv\Scripts\word-mcp-live.exe"
            args    = @()
            env     = [ordered]@{
                MCP_AUTHOR          = $Author
                MCP_AUTHOR_INITIALS = $Initials
                PYTHONUTF8          = "1"
            }
        }
        "pptx-live"  = [ordered]@{
            command = "$RepoRoot\servers\pptx-mcp-live\.venv\Scripts\ppt_mcp_server.exe"
            args    = @()
            env     = [ordered]@{
                PYTHONUTF8 = "1"
            }
        }
    }
} else {
    $newEntries = [ordered]@{
        "excel-live" = [ordered]@{
            url = "http://127.0.0.1:8765/mcp"
        }
        "word-live"  = [ordered]@{
            url = "http://127.0.0.1:8766/mcp"
        }
        "pptx-live"  = [ordered]@{
            url = "http://127.0.0.1:8767/mcp"
        }
    }
}

$targets = @()
if ($Client -in @("antigravity", "all")) {
    $targets += Join-Path $env:USERPROFILE ".gemini\config\mcp_config.json"
}
if ($Client -in @("claude", "all")) {
    $targets += Join-Path $env:APPDATA "Claude\claude_desktop_config.json"
}
if ($Client -in @("cursor", "all")) {
    $targets += Join-Path $env:USERPROFILE ".cursor\mcp.json"
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

foreach ($cfgPath in $targets) {
    $parentDir = Split-Path -Parent $cfgPath
    if (-not (Test-Path $parentDir)) {
        New-Item -ItemType Directory -Force -Path $parentDir | Out-Null
    }

    $cfg = [ordered]@{ mcpServers = [ordered]@{} }
    if (Test-Path $cfgPath) {
        $raw = [System.IO.File]::ReadAllText($cfgPath)
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $parsedObj = $raw | ConvertFrom-Json
            if ($null -ne $parsedObj) {
                $cfg = ConvertTo-HashtableRecursive $parsedObj
                if (-not $cfg.Contains("mcpServers") -or $null -eq $cfg["mcpServers"]) {
                    $cfg["mcpServers"] = [ordered]@{}
                }
            }
        }
    }

    foreach ($k in $newEntries.Keys) {
        $cfg["mcpServers"][$k] = $newEntries[$k]
    }

    $jsonOut = $cfg | ConvertTo-Json -Depth 10
    [System.IO.File]::WriteAllText($cfgPath, $jsonOut, $utf8NoBom)
    Write-Host "Berhasil mendaftarkan Office Live MCP ($Mode) ke: $cfgPath" -ForegroundColor Green
}
