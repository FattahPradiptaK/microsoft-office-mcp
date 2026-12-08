param(
    [string]$Client = "all"
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "scripts\lib\Clients.ps1")

$targets = Resolve-ClientList $Client
Write-Host "Menghapus konfigurasi microsoft-office-mcp dari: $($targets -join ', ')" -ForegroundColor Yellow
foreach ($key in $targets) {
    try {
        Unregister-Client $key
    } catch {
        Write-Host ("  [warn] {0,-16} -> {1}" -f $key, $_) -ForegroundColor DarkYellow
    }
}
