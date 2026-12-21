# Khởi chạy nhanh toàn bộ Hệ thống (AI FastAPI + ASP.NET Core MVC)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  HE THONG NHAN DIEN MENH GIA TIEN VIET NAM AI (DO AN 2)" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

$py = Join-Path $root "AIService\.venv\Scripts\python.exe"
if (-not (Test-Path $py)) {
    Write-Error "Chua thay .venv tai $py. Hay cai moi truong Python theo README.md."
}

Write-Host "[1/2] Khoi dong FastAPI AI Service (http://127.0.0.1:8001)..." -ForegroundColor Yellow
$aiProc = Start-Process -FilePath $py `
    -ArgumentList "-m", "uvicorn", "main:app", "--host", "127.0.0.1", "--port", "8001" `
    -WorkingDirectory (Join-Path $root "AIService") `
    -PassThru

Start-Sleep -Seconds 3

Write-Host "[2/2] Khoi dong ASP.NET Core MVC WebApp (http://localhost:5050)..." -ForegroundColor Green
Write-Host "      Nhan Ctrl+C de dung ca 2 dich vu." -ForegroundColor Gray
try {
    Push-Location (Join-Path $root "WebApp")
    $env:ASPNETCORE_URLS = "http://localhost:5050"
    dotnet run
}
finally {
    Pop-Location
    if ($aiProc -and -not $aiProc.HasExited) {
        Write-Host "Dang tat FastAPI AI Service..." -ForegroundColor Yellow
        Stop-Process -Id $aiProc.Id -Force -ErrorAction SilentlyContinue
    }
}

