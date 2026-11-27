$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
Write-Host "Executando coleta de precos agora..." -ForegroundColor Cyan
python "$PSScriptRoot\monitor_precos.py"
Write-Host "Abrindo relatorio visual..." -ForegroundColor Green
Start-Process "$PSScriptRoot\RELATORIO_BLACK_FRIDAY.html"
