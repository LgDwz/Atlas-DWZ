# Instalador curto do Atlas: irm https://raw.githubusercontent.com/LgDwz/Atlas-DWZ/main/i.ps1 | iex
$f = "$env:TEMP\instalar_atlas.ps1"
Invoke-RestMethod "https://raw.githubusercontent.com/LgDwz/Atlas-DWZ/main/instalar.ps1" -OutFile $f
powershell -NoProfile -ExecutionPolicy Bypass -File $f
Write-Host ""
Read-Host "Aperte Enter para fechar"
