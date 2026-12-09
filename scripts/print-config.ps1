param(
    [string]$Client = "antigravity",
    [ValidateSet("stdio", "http")]
    [string]$Mode = "stdio",
    [string]$Author = $env:USERNAME,
    [string]$Initials = "",
    [ValidateSet("full", "live")]
    [string]$Profile = "full"
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot "lib\Clients.ps1")

if ([string]::IsNullOrWhiteSpace($Initials)) { $Initials = Get-AuthorInitials $Author }
$defs = Get-ServerDefinitions $RepoRoot $Author $Initials $Profile
$catalog = Get-ClientCatalog

if (-not $catalog.Contains($Client)) {
    throw "Unknown client '$Client'. Valid: $($catalog.Keys -join ', ')"
}

$meta = $catalog[$Client]
Write-Host "=== $($meta.Label) ($($meta.Path)) ===" -ForegroundColor Cyan

if ($meta.Format -eq "codex-toml") {
    Write-Output (New-CodexBlocks $defs $Mode)
    exit 0
}

$section = "mcpServers"
switch ($meta.Format) {
    "vscode"   { $section = "servers" }
    "opencode" { $section = "mcp" }
}
$fmt = $meta.Format
if ($fmt -in @("claude-code", "jcode")) { $fmt = "mcpServers" }

$out = [ordered]@{}
$out[$section] = [ordered]@{}
foreach ($name in $defs.Keys) {
    $out[$section][$name] = New-ClientEntry $fmt $name $defs[$name] $Mode $meta
}
Write-Output ($out | ConvertTo-Json -Depth 10)
