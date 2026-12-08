param(
    [ValidateSet("stdio", "http")]
    [string]$Mode = "stdio",
    [string]$Client = "auto",
    [string]$Author = $env:USERNAME,
    [string]$Initials = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot "lib\Clients.ps1")

if ([string]::IsNullOrWhiteSpace($Initials)) {
    $Initials = Get-AuthorInitials $Author
}

$defs = Get-ServerDefinitions $RepoRoot $Author $Initials
$targets = Resolve-ClientList $Client

Write-Host "Mendaftarkan Office Live MCP ($Mode) ke client: $($targets -join ', ')" -ForegroundColor Cyan
foreach ($key in $targets) {
    try {
        Register-Client $key $defs $Mode
    } catch {
        Write-Host ("  [err]  {0,-16} -> {1}" -f $key, $_) -ForegroundColor Red
    }
}
