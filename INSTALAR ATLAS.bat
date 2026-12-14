@echo off
chcp 65001 >nul
title Instalar o Atlas
rem ================================================================
rem  Instalador do Atlas (Atlas-DWZ) - dois cliques e pronto.
rem  Instala o Git, baixa o Atlas do GitHub (repositorio privado)
rem  e roda o instalar.ps1 (Python, Chrome, bibliotecas, pastas e atalhos).
rem ================================================================
set "GITHUB_USUARIO=LgDwz"
set "PASTA=C:\CIP\Orquestrador\Atlas-DWZ"
if not exist "%PASTA%\.git" if exist "C:\CIP\Orquestrador\atlas-cip\.git" ren "C:\CIP\Orquestrador\atlas-cip" Atlas-DWZ

if "%GITHUB_USUARIO%"=="" set /p "GITHUB_USUARIO=Usuario do GitHub onde esta o Atlas-DWZ: "
if "%GITHUB_USUARIO%"=="" (echo Sem usuario do GitHub - cancelado. & pause & exit /b 1)

echo.
echo [1/3] Conferindo o Git...
set "GIT=%ProgramFiles%\Git\cmd\git.exe"
where git >nul 2>&1 && set "GIT=git"
if not "%GIT%"=="git" if not exist "%GIT%" (
    winget install -e --id Git.Git --accept-source-agreements --accept-package-agreements --silent
)
if not "%GIT%"=="git" if not exist "%GIT%" (echo Nao consegui instalar o Git. Instale pelo site git-scm.com e rode de novo. & pause & exit /b 1)

echo.
echo [2/3] Baixando o Atlas do GitHub (na primeira vez ele pede o seu login do GitHub)...
if exist "%PASTA%\.git" (
    "%GIT%" -C "%PASTA%" remote set-url origin "https://github.com/%GITHUB_USUARIO%/Atlas-DWZ.git"
    "%GIT%" -C "%PASTA%" pull --ff-only
) else (
    if not exist "C:\CIP\Orquestrador" mkdir "C:\CIP\Orquestrador"
    "%GIT%" clone "https://github.com/%GITHUB_USUARIO%/Atlas-DWZ.git" "%PASTA%"
)
if not exist "%PASTA%\instalar.ps1" (echo Nao consegui baixar o Atlas. Confira o usuario e o login do GitHub. & pause & exit /b 1)

echo.
echo [3/3] Instalando (Python, Chrome, bibliotecas, pastas e atalhos)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%PASTA%\instalar.ps1"
echo.
pause
