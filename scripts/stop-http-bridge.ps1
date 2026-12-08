$ErrorActionPreference = "SilentlyContinue"
foreach ($port in @(8765, 8766, 8767, 8768, 8769)) {
    $conns = Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue
    foreach ($c in $conns) {
        if ($c.OwningProcess -gt 4) {
            Stop-Process -Id $c.OwningProcess -Force
            Write-Host "Menghentikan server pada port $port (PID $($c.OwningProcess))" -ForegroundColor Yellow
        }
    }
}
Write-Host "Selesai memeriksa/menghentikan Office Live HTTP Bridge." -ForegroundColor Green
