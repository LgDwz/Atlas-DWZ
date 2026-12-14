@echo off
chcp 65001 >nul
title Atualizar o Atlas
echo Atualizando o Atlas pelo GitHub...
powershell -NoProfile -ExecutionPolicy Bypass -File "C:\CIP\Orquestrador\atlas-cip\instalar.ps1" -SoAtualizar
pause
