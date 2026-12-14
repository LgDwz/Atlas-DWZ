@echo off
chcp 65001 >nul
title Atualizar o Atlas
echo Atualizando o Atlas pelo GitHub...
set "P=C:\CIP\Orquestrador\Atlas-DWZ\instalar.ps1"
if not exist "%P%" set "P=C:\CIP\Orquestrador\atlas-cip\instalar.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -File "%P%" -SoAtualizar
pause
