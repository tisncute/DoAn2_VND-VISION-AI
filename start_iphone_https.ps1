# ==============================================================================
# TẠO LINK HTTPS MỞ NGAY TRÊN IPHONE (CHẠY ĐƯỢC CAMERA SAU + CÀI APP PWA)
# ==============================================================================
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$cf = Join-Path $root "tools\cloudflared.exe"

Write-Host "=================================================================" -ForegroundColor Cyan
Write-Host "  MO APP NHAN DIEN TIEN AI TREN IPHONE (HTTPS + CAMERA SAU)" -ForegroundColor Cyan
Write-Host "=================================================================" -ForegroundColor Cyan

# Kiểm tra WebApp cổng 5050 đã chạy chưa; nếu chưa thì tự chạy nền luôn
$listening = Get-NetTCPConnection -LocalPort 5050 -State Listen -ErrorAction SilentlyContinue
$webProc = $null
if (-not $listening) {
    Write-Host "[1/2] Dang tu dong khoi dong WebApp + AIService tai http://localhost:5050 ..." -ForegroundColor Yellow
    $webProc = Start-Process -FilePath "dotnet" `
        -ArgumentList "run", "--urls", "http://127.0.0.1:5050" `
        -WorkingDirectory (Join-Path $root "WebApp") `
        -PassThru
    Start-Sleep -Seconds 6
} else {
    Write-Host "[1/2] Phat hien WebApp dang chay san o cong 5050." -ForegroundColor Green
}

Write-Host "[2/2] Dang tao duong link HTTPS cho iPhone qua Cloudflare Tunnel..." -ForegroundColor Green
Write-Host "      -> Hay copy link 'https://....trycloudflare.com/Recognize/Mobile' mo tren Safari iPhone!" -ForegroundColor Yellow
Write-Host "      -> Nhan Ctrl+C de dung." -ForegroundColor Gray
Write-Host ""

try {
    & $cf tunnel --url http://127.0.0.1:5050 --no-autoupdate
}
finally {
    if ($webProc -and -not $webProc.HasExited) {
        Stop-Process -Id $webProc.Id -Force -ErrorAction SilentlyContinue
    }
}

