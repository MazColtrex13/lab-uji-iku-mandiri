param(
    [int]$Port = 8088
)

# Jalankan Lab Uji Sumber Data 11 IKU (Mandiri) secara lokal bersama Laragon
Set-Location $PSScriptRoot
$env:PREFER_LARAGON = "true"
Write-Host "Menyalakan Lab Uji Sumber Data 11 IKU di http://127.0.0.1:$Port ..." -ForegroundColor Green
Write-Host "  - Web Explorer : http://127.0.0.1:$Port  (Login: admin / admin123)"
Write-Host "  - Swagger API  : http://127.0.0.1:$Port/docs"
python -m uvicorn app:app --host 127.0.0.1 --port $Port --reload
