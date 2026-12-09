# =====================================================================
#  microsoft-office-mcp — Universal Agent Client Registry
#  Author: Fattah Pradipta Kumara  |  License: MIT
#  Compatible with Windows PowerShell 5.1 and PowerShell 7+.
# =====================================================================

$script:ServerNames = @("excel-live", "word-live", "pptx-live", "outlook-live", "teams-live")
$script:HttpPorts = @{ "excel-live" = 8765; "word-live" = 8766; "pptx-live" = 8767; "outlook-live" = 8768; "teams-live" = 8769 }
$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# ---------------------------------------------------------------------
# Supported clients (auto-configurable)
# ---------------------------------------------------------------------
function Get-ClientCatalog {
    $u = $env:USERPROFILE
    $a = $env:APPDATA
    $gs = Join-Path $a "Code\User\globalStorage"
    return [ordered]@{
        "antigravity"    = @{ Label = "Google Antigravity";        Format = "mcpServers"; Path = (Join-Path $u ".gemini\config\mcp_config.json");           Detect = @((Join-Path $u ".gemini\antigravity"), (Join-Path $u ".gemini\config")) }
        "claude-desktop" = @{ Label = "Claude Desktop";            Format = "mcpServers"; Path = (Join-Path $a "Claude\claude_desktop_config.json");         Detect = @((Join-Path $a "Claude")); NoHttp = $true }
        "claude-code"    = @{ Label = "Claude Code (CLI)";         Format = "claude-code"; Path = (Join-Path $u ".claude.json");                              Detect = @((Join-Path $u ".claude.json"), (Join-Path $u ".claude")) }
        "codex"          = @{ Label = "OpenAI Codex (CLI / IDE)";  Format = "codex-toml"; Path = (Join-Path $u ".codex\config.toml");                        Detect = @((Join-Path $u ".codex")) }
        "cursor"         = @{ Label = "Cursor";                    Format = "mcpServers"; Path = (Join-Path $u ".cursor\mcp.json");                          Detect = @((Join-Path $u ".cursor")) }
        "windsurf"       = @{ Label = "Windsurf (Codeium)";        Format = "mcpServers"; Path = (Join-Path $u ".codeium\windsurf\mcp_config.json");         Detect = @((Join-Path $u ".codeium\windsurf")); HttpKey = "serverUrl" }
        "vscode"         = @{ Label = "VS Code + GitHub Copilot";  Format = "vscode";     Path = (Join-Path $a "Code\User\mcp.json");                        Detect = @((Join-Path $a "Code\User")) }
        "copilot-cli"    = @{ Label = "GitHub Copilot CLI";        Format = "copilot";    Path = (Join-Path $u ".copilot\mcp-config.json");                  Detect = @((Join-Path $u ".copilot")) }
        "gemini-cli"     = @{ Label = "Gemini CLI";                Format = "mcpServers"; Path = (Join-Path $u ".gemini\settings.json");                     Detect = @((Join-Path $u ".gemini\settings.json")); HttpKey = "httpUrl" }
        "qwen-code"      = @{ Label = "Qwen Code";                 Format = "mcpServers"; Path = (Join-Path $u ".qwen\settings.json");                       Detect = @((Join-Path $u ".qwen")); HttpKey = "httpUrl" }
        "kiro"           = @{ Label = "Kiro";                      Format = "mcpServers"; Path = (Join-Path $u ".kiro\settings\mcp.json");                   Detect = @((Join-Path $u ".kiro")) }
        "cline"          = @{ Label = "Cline (VS Code)";           Format = "cline";      Path = (Join-Path $gs "saoudrizwan.claude-dev\settings\cline_mcp_settings.json"); Detect = @((Join-Path $gs "saoudrizwan.claude-dev")) }
        "roo-code"       = @{ Label = "Roo Code (VS Code)";        Format = "cline";      Path = (Join-Path $gs "rooveterinaryinc.roo-cline\settings\mcp_settings.json");   Detect = @((Join-Path $gs "rooveterinaryinc.roo-cline")) }
        "opencode"       = @{ Label = "opencode";                  Format = "opencode";   Path = (Join-Path $u ".config\opencode\opencode.json");            Detect = @((Join-Path $u ".config\opencode")) }
        "jcode"          = @{ Label = "jcode";                     Format = "jcode";      Path = (Join-Path $u ".jcode\mcp.json");                           Detect = @((Join-Path $u ".jcode")); NoHttp = $true }
        "omp"            = @{ Label = "Oh My Pi (omp)";            Format = "mcpServers"; Path = (Join-Path $u ".omp\agent\mcp.json");                       Detect = @((Join-Path $u ".omp")) }
        "pi"             = @{ Label = "Pi coding agent (pi-mcp-adapter)"; Format = "mcpServers"; Path = (Join-Path $u ".pi\agent\mcp.json");               Detect = @((Join-Path $u ".pi")) }
    }
}

# ---------------------------------------------------------------------
# JSON helpers (PS 5.1-safe, preserves arrays of length 0/1)
# ---------------------------------------------------------------------
function ConvertTo-PlainObject($InputObject) {
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [string] -or $InputObject -is [ValueType]) { return $InputObject }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $ht = [ordered]@{}
        foreach ($k in $InputObject.Keys) { $ht[$k] = ConvertTo-PlainObject $InputObject[$k] }
        return $ht
    }
    if ($InputObject -is [System.Collections.IEnumerable]) {
        $list = New-Object System.Collections.ArrayList
        foreach ($item in $InputObject) { [void]$list.Add((ConvertTo-PlainObject $item)) }
        return ,($list.ToArray())
    }
    if ($InputObject -is [psobject]) {
        $ht = [ordered]@{}
        foreach ($p in $InputObject.PSObject.Properties) { $ht[$p.Name] = ConvertTo-PlainObject $p.Value }
        return $ht
    }
    return $InputObject
}

function Read-JsonConfig([string]$Path) {
    if (-not (Test-Path $Path)) { return [ordered]@{} }
    $raw = [System.IO.File]::ReadAllText($Path)
    if ([string]::IsNullOrWhiteSpace($raw)) { return [ordered]@{} }
    try {
        $obj = ConvertTo-PlainObject ($raw | ConvertFrom-Json)
        if ($null -eq $obj -or -not ($obj -is [System.Collections.IDictionary])) { return [ordered]@{} }
        return $obj
    } catch {
        throw "Cannot parse JSON (comments/JSONC?) in '$Path'. Use scripts\print-config.ps1 and paste manually."
    }
}

function Write-JsonConfig([string]$Path, $Object) {
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    if (Test-Path $Path) { Copy-Item $Path "$Path.bak-msoffice-mcp" -Force }
    $json = $Object | ConvertTo-Json -Depth 20
    [System.IO.File]::WriteAllText($Path, $json, $script:Utf8NoBom)
}

function Get-SectionKey($Cfg, [string]$Key) {
    if (-not $Cfg.Contains($Key) -or $null -eq $Cfg[$Key] -or -not ($Cfg[$Key] -is [System.Collections.IDictionary])) {
        $Cfg[$Key] = [ordered]@{}
    }
    return $Key
}

# ---------------------------------------------------------------------
# Server definitions
# ---------------------------------------------------------------------
function Get-AuthorInitials([string]$Author) {
    $words = @(($Author -split '\s+') | Where-Object { $_ -match '[A-Za-z]' })
    if ($words.Count -ge 2) {
        return (($words | ForEach-Object { ($_ -replace '[^A-Za-z]', '').Substring(0, 1) }) -join '').ToUpper()
    }
    $clean = ($Author -replace '[^A-Za-z]', '').ToUpper()
    if ($clean.Length -ge 2) { return $clean.Substring(0, 2) }
    if ($clean.Length -eq 1) { return $clean }
    return "AI"
}

function Get-ServerDefinitions([string]$RepoRoot, [string]$Author, [string]$Initials, [string]$Profile = "full") {
    if ($Profile -notin @("full", "live")) {
        throw "Unknown profile '$Profile'. Valid: full, live"
    }
    $excel = Get-ChildItem (Join-Path $RepoRoot "servers\excel-mcp\node_modules\@sbroenne") -Recurse -Filter "mcp-excel.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $excel) { throw "mcp-excel.exe not found. Run install.ps1 first." }
    $wordEnv = [ordered]@{ MCP_AUTHOR = $Author; MCP_AUTHOR_INITIALS = $Initials; PYTHONUTF8 = "1" }
    $pptxEnv = [ordered]@{ MCP_AUTHOR = $Author; MCP_AUTHOR_INITIALS = $Initials; PYTHONUTF8 = "1" }
    if ($Profile -eq "live") {
        $wordEnv["MCP_LIVE_ONLY"] = "1"
        $pptxEnv["MCP_LIVE_ONLY"] = "1"
    }
    return [ordered]@{
        "excel-live" = [ordered]@{ command = $excel.FullName; args = @(); env = [ordered]@{} }
        "word-live"  = [ordered]@{
            command = (Join-Path $RepoRoot "servers\word-mcp-live\.venv\Scripts\word-mcp-live.exe"); args = @()
            env = $wordEnv
        }
        "pptx-live"  = [ordered]@{
            command = (Join-Path $RepoRoot "servers\pptx-mcp-live\.venv\Scripts\ppt_mcp_server.exe"); args = @()
            env = $pptxEnv
        }
        "outlook-live" = [ordered]@{
            command = (Join-Path $RepoRoot "servers\outlook-mcp-live\.venv\Scripts\outlook-mcp-live.exe"); args = @()
            env = [ordered]@{ PYTHONUTF8 = "1" }
        }
        "teams-live" = [ordered]@{
            command = (Join-Path $RepoRoot "servers\teams-mcp-live\.venv\Scripts\teams-mcp-live.exe"); args = @()
            env = [ordered]@{ PYTHONUTF8 = "1" }
        }
    }
}

function Get-HttpUrl([string]$Name) { return "http://127.0.0.1:$($script:HttpPorts[$Name])/mcp" }

# Build one entry in the client's dialect
function New-ClientEntry([string]$Format, [string]$Name, $Def, [string]$Mode, $Meta) {
    if ($Mode -eq "http") {
        $url = Get-HttpUrl $Name
        switch ($Format) {
            "vscode"   { return [ordered]@{ type = "http"; url = $url } }
            "copilot"  { return [ordered]@{ type = "http"; url = $url; tools = @("*") } }
            "cline"    { return [ordered]@{ type = "streamableHttp"; url = $url; disabled = $false } }
            "opencode" { return [ordered]@{ type = "remote"; url = $url; enabled = $true } }
            default {
                $key = "url"; if ($Meta.HttpKey) { $key = $Meta.HttpKey }
                $e = [ordered]@{}; $e[$key] = $url; return $e
            }
        }
    }
    switch ($Format) {
        "vscode"   { return [ordered]@{ type = "stdio"; command = $Def.command; args = @(); env = $Def.env } }
        "copilot"  { return [ordered]@{ type = "local"; command = $Def.command; args = @(); env = $Def.env; tools = @("*") } }
        "cline"    { return [ordered]@{ command = $Def.command; args = @(); env = $Def.env; disabled = $false; autoApprove = @() } }
        "opencode" { return [ordered]@{ type = "local"; command = @($Def.command); enabled = $true; environment = $Def.env } }
        default    { return [ordered]@{ command = $Def.command; args = @(); env = $Def.env } }
    }
}

# ---------------------------------------------------------------------
# Codex TOML helpers
# ---------------------------------------------------------------------
function Remove-CodexBlocks([string]$Text) {
    $names = ($script:ServerNames | ForEach-Object { [regex]::Escape($_) }) -join "|"
    $hdr = "^\s*\[\s*mcp_servers\.(`"?)($names)\1(\.|\s*\])"
    $out = New-Object System.Collections.ArrayList
    $skip = $false
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match '^\s*\[') { $skip = ($line -match $hdr) }
        if (-not $skip) { [void]$out.Add($line) }
    }
    return (($out -join "`r`n").TrimEnd() + "`r`n")
}

function ConvertTo-TomlString([string]$s) { return '"' + ($s -replace '\\', '\\' -replace '"', '\"') + '"' }

function New-CodexBlocks($Defs, [string]$Mode) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("# >>> microsoft-office-mcp (Fattah Pradipta Kumara) >>>")
    foreach ($name in $Defs.Keys) {
        $d = $Defs[$name]
        [void]$sb.AppendLine("[mcp_servers.$name]")
        if ($Mode -eq "http") {
            [void]$sb.AppendLine("url = '$(Get-HttpUrl $name)'")
        } else {
            [void]$sb.AppendLine("command = '$($d.command)'")
            [void]$sb.AppendLine("args = []")
            [void]$sb.AppendLine("startup_timeout_sec = 60")
            [void]$sb.AppendLine("tool_timeout_sec = 300")
            if ($d.env.Count -gt 0) {
                $pairs = @(); foreach ($k in $d.env.Keys) { $pairs += "$k = $(ConvertTo-TomlString $d.env[$k])" }
                [void]$sb.AppendLine("env = { " + ($pairs -join ", ") + " }")
            }
        }
        [void]$sb.AppendLine("")
    }
    [void]$sb.AppendLine("# <<< microsoft-office-mcp <<<")
    return $sb.ToString()
}

function Remove-CodexMarkers([string]$Text) {
    return ($Text -replace "(?m)^# >>> microsoft-office-mcp.*\r?\n", "" -replace "(?m)^# <<< microsoft-office-mcp.*\r?\n?", "")
}

# ---------------------------------------------------------------------
# Register / Unregister per client
# ---------------------------------------------------------------------
function Resolve-ClientList([string]$Client) {
    $catalog = Get-ClientCatalog
    $req = @($Client -split "[,; ]+" | Where-Object { $_ })
    if ($req -contains "all") { return @($catalog.Keys) }
    if ($req -contains "auto") {
        $found = @()
        foreach ($k in $catalog.Keys) {
            foreach ($p in $catalog[$k].Detect) { if (Test-Path $p) { $found += $k; break } }
        }
        if ($found.Count -eq 0) { $found = @("antigravity") }
        return $found
    }
    foreach ($r in $req) { if (-not $catalog.Contains($r)) { throw "Unknown client '$r'. Valid: auto, all, $($catalog.Keys -join ', ')" } }
    return $req
}

function Register-Client([string]$Key, $Defs, [string]$Mode) {
    $meta = (Get-ClientCatalog)[$Key]
    if ($Mode -eq "http" -and $meta.NoHttp) {
        Write-Host ("  [skip] {0,-16} does not support HTTP transport; keep stdio." -f $Key) -ForegroundColor DarkYellow
        return
    }
    $path = $meta.Path

    if ($meta.Format -eq "codex-toml") {
        $text = ""
        if (Test-Path $path) { $text = [System.IO.File]::ReadAllText($path); Copy-Item $path "$path.bak-msoffice-mcp" -Force }
        else { New-Item -ItemType Directory -Force -Path (Split-Path -Parent $path) | Out-Null }
        $text = Remove-CodexMarkers (Remove-CodexBlocks $text)
        $text = $text.TrimEnd() + "`r`n" + (New-CodexBlocks $Defs $Mode)
        [System.IO.File]::WriteAllText($path, $text, $script:Utf8NoBom)
        Write-Host ("  [ok]   {0,-16} -> {1}" -f $Key, $path) -ForegroundColor Green
        return
    }

    if ($meta.Format -eq "claude-code" -and -not $env:MSOFFICE_MCP_NO_CLI -and (Get-Command "claude" -ErrorAction SilentlyContinue)) {
        foreach ($name in $Defs.Keys) {
            $d = $Defs[$name]
            & claude mcp remove --scope user $name 2>$null | Out-Null
            if ($Mode -eq "http") {
                & claude mcp add --transport http --scope user $name (Get-HttpUrl $name) | Out-Null
            } else {
                $cliArgs = @("mcp", "add", "--scope", "user")
                foreach ($k in $d.env.Keys) { $cliArgs += @("-e", "$k=$($d.env[$k])") }
                $cliArgs += @($name, "--", $d.command)
                & claude @cliArgs | Out-Null
            }
        }
        Write-Host ("  [ok]   {0,-16} -> claude mcp add --scope user (CLI)" -f $Key) -ForegroundColor Green
        return
    }

    $cfg = Read-JsonConfig $path
    $section = "mcpServers"
    switch ($meta.Format) {
        "vscode"   { $section = "servers" }
        "opencode" { $section = "mcp"; if (-not $cfg.Contains('$schema')) { $cfg['$schema'] = "https://opencode.ai/config.json" } }
        "jcode"    { if ($cfg.Contains("servers") -and -not $cfg.Contains("mcpServers")) { $section = "servers" } }
    }
    [void](Get-SectionKey $cfg $section)
    $fmt = $meta.Format
    if ($fmt -in @("claude-code", "jcode")) { $fmt = "mcpServers" }
    foreach ($name in $Defs.Keys) {
        $cfg[$section][$name] = New-ClientEntry $fmt $name $Defs[$name] $Mode $meta
    }
    Write-JsonConfig $path $cfg
    Write-Host ("  [ok]   {0,-16} -> {1}" -f $Key, $path) -ForegroundColor Green
}

function Unregister-Client([string]$Key) {
    $meta = (Get-ClientCatalog)[$Key]
    $path = $meta.Path
    if ($meta.Format -eq "claude-code" -and -not $env:MSOFFICE_MCP_NO_CLI -and (Get-Command "claude" -ErrorAction SilentlyContinue)) {
        foreach ($name in $script:ServerNames) { & claude mcp remove --scope user $name 2>$null | Out-Null }
        Write-Host ("  [del]  {0,-16} (claude CLI)" -f $Key) -ForegroundColor Yellow
        return
    }
    if (-not (Test-Path $path)) { return }
    if ($meta.Format -eq "codex-toml") {
        $text = [System.IO.File]::ReadAllText($path)
        Copy-Item $path "$path.bak-msoffice-mcp" -Force
        $text = Remove-CodexMarkers (Remove-CodexBlocks $text)
        [System.IO.File]::WriteAllText($path, $text, $script:Utf8NoBom)
        Write-Host ("  [del]  {0,-16} -> {1}" -f $Key, $path) -ForegroundColor Yellow
        return
    }
    try { $cfg = Read-JsonConfig $path } catch { Write-Host "  [warn] $_" -ForegroundColor DarkYellow; return }
    $changed = $false
    foreach ($section in @("mcpServers", "servers", "mcp")) {
        if ($cfg.Contains($section) -and $cfg[$section] -is [System.Collections.IDictionary]) {
            foreach ($name in $script:ServerNames) {
                if ($cfg[$section].Contains($name)) { $cfg[$section].Remove($name); $changed = $true }
            }
        }
    }
    if ($changed) {
        Write-JsonConfig $path $cfg
        Write-Host ("  [del]  {0,-16} -> {1}" -f $Key, $path) -ForegroundColor Yellow
    }
}
