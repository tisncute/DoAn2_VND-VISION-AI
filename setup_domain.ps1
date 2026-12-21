# ==============================================================================
# CÀI ĐẶT TÊN MIỀN BẢO MẬT HTTPS CỤC BỘ: https://vnd-vision.ai
# - Bật Webcam & Camera trực tiếp ngay trên https://vnd-vision.ai (không còn "Không bảo mật")
# - Chạy 1 lần duy nhất: .\setup_domain.ps1 (chọn Yes ở hộp thoại UAC)
# ==============================================================================
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Host "Dang yeu cau quyen Administrator de cau hinh HTTPS cho https://vnd-vision.ai ..." -ForegroundColor Yellow
    Start-Process powershell -Verb RunAs -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`""
    exit
}

$rootDir = Split-Path -Parent $PSCommandPath
$certDir = Join-Path $rootDir "WebApp\certs"
New-Item -ItemType Directory -Force -Path $certDir | Out-Null
$pfxPath = Join-Path $certDir "vnd-vision-ai.pfx"
$cerPath = Join-Path $certDir "vnd-vision-ai.cer"
$friendly = "VND Vision AI Local HTTPS"

# 1. Cập nhật file hosts (ghi chuẩn ASCII để Windows DNS nhận ngay)
$hosts = "$env:SystemRoot\System32\drivers\etc\hosts"
$content = [System.IO.File]::ReadAllText($hosts)
$entries = @("127.0.0.1 vnd-vision.ai", "127.0.0.1 www.vnd-vision.ai")
foreach ($line in $entries) {
    if ($content -notmatch "(?m)^\s*127\.0\.0\.1\s+$([regex]::Escape(($line -split '\s+')[1]))\b") {
        [System.IO.File]::AppendAllText($hosts, "`r`n$line", [System.Text.Encoding]::ASCII)
        Write-Host "[OK] Da them vao hosts: $line" -ForegroundColor Green
    } else {
        Write-Host "[OK] Da co trong hosts: $line" -ForegroundColor Cyan
    }
}

# 2. Tạo chứng chỉ SSL nội bộ chuẩn Chrome/Edge (SAN: vnd-vision.ai, www.vnd-vision.ai, localhost)
Get-ChildItem Cert:\LocalMachine\My   | Where-Object { $_.FriendlyName -eq $friendly } | Remove-Item -Force -ErrorAction SilentlyContinue
Get-ChildItem Cert:\LocalMachine\Root | Where-Object { $_.FriendlyName -eq $friendly } | Remove-Item -Force -ErrorAction SilentlyContinue

$cert = New-SelfSignedCertificate `
    -DnsName "vnd-vision.ai", "www.vnd-vision.ai", "localhost" `
    -FriendlyName $friendly `
    -CertStoreLocation "Cert:\LocalMachine\My" `
    -KeyAlgorithm RSA `
    -KeyLength 2048 `
    -HashAlgorithm SHA256 `
    -KeyExportPolicy Exportable `
    -TextExtension @("2.5.29.37={text}1.3.6.1.5.5.7.3.1") `
    -NotAfter (Get-Date).AddDays(365)

$pwd = ConvertTo-SecureString -String "vndvisionai" -Force -AsPlainText
Export-PfxCertificate -Cert $cert -FilePath $pfxPath -Password $pwd | Out-Null
Export-Certificate    -Cert $cert -FilePath $cerPath | Out-Null
Import-Certificate    -FilePath $cerPath -CertStoreLocation "Cert:\LocalMachine\Root" | Out-Null
Remove-Item -Path $cerPath -Force -ErrorAction SilentlyContinue
Write-Host "[OK] Da tao va tin cay chung chi SSL tai: $pfxPath" -ForegroundColor Green

# 3. Bật dịch vụ IP Helper (iphlpsvc) & chuyển tiếp cổng 80 -> 5050, 443 -> 5051
Set-Service -Name iphlpsvc -StartupType Automatic -ErrorAction SilentlyContinue
Start-Service -Name iphlpsvc -ErrorAction SilentlyContinue
netsh interface portproxy delete v4tov4 listenaddress=127.0.0.1 listenport=80  2>$null | Out-Null
netsh interface portproxy delete v4tov4 listenaddress=127.0.0.1 listenport=443 2>$null | Out-Null
netsh interface portproxy add v4tov4 listenaddress=127.0.0.1 listenport=80  connectaddress=127.0.0.1 connectport=5050 | Out-Null
netsh interface portproxy add v4tov4 listenaddress=127.0.0.1 listenport=443 connectaddress=127.0.0.1 connectport=5051 | Out-Null
ipconfig /flushdns | Out-Null
Write-Host "[OK] Da bat iphlpsvc va chuyen tiep cong 80->5050, 443->5051" -ForegroundColor Green

Write-Host ""
Write-Host "=====================================================================" -ForegroundColor Green
Write-Host "  HOAN TAT HTTPS! TU GIO HAY MO TRINH DUYET TAI:                     " -ForegroundColor Green
Write-Host "     https://vnd-vision.ai                                           " -ForegroundColor Yellow
Write-Host "  (Hay Restart WebApp trong VS Code: Ctrl+Shift+F5, va khoi dong     " -ForegroundColor Green
Write-Host "   lai Chrome 1 lan neu trinh duyet chua nhan chung chi SSL moi!)    " -ForegroundColor Green
Write-Host "=====================================================================" -ForegroundColor Green
Read-Host "Nhan Enter de dong"
