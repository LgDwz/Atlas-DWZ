# Instalador / atualizador do Atlas (Atlas-DWZ)
# Uso: powershell -NoProfile -ExecutionPolicy Bypass -File instalar.ps1  [-SoAtualizar]
param([switch]$SoAtualizar, [string]$Repo = "https://github.com/LgDwz/Atlas-DWZ.git")
$ErrorActionPreference = "Stop"
$Base = "C:\CIP"
$Orq  = "$Base\Orquestrador"
$Clone = "$Orq\Atlas-DWZ"
$Sis  = "$Orq\sistema"

function Passo($t) { Write-Host ""; Write-Host "==> $t" -ForegroundColor Cyan }
function Atualizar-Path {
    $env:Path = [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [Environment]::GetEnvironmentVariable("Path", "User")
}
function Tem($cmd) { return [bool](Get-Command $cmd -ErrorAction SilentlyContinue) }
function Winget($id) {
    if (-not (Tem "winget")) { throw "O winget nao existe neste Windows. Instale o '$id' na mao e rode de novo." }
    # 14/12: sem "| Out-Host" (escondia o progresso) e sem perguntas escondidas
    winget install -e --id $id --accept-source-agreements --accept-package-agreements --silent --disable-interactivity
    Atualizar-Path
}
# 14/12: o Python pelo winget ficou parado sem mostrar nada num PC. Agora baixa o instalador oficial do python.org
# (barra com % no download e na instalação); se der errado, tenta o winget.
$PyVersao = "3.13.16"
function Instalar-Python {
    $url = "https://www.python.org/ftp/python/$PyVersao/python-$PyVersao-amd64.exe"
    $exe = "$env:TEMP\python-$PyVersao-amd64.exe"
    try {
        Write-Host "Baixando o Python $PyVersao do python.org (uns 28 MB) - a barra mostra a %..."
        try {
            # 14/12: o BITS mostra a barra com % e é rápido (o Invoke-WebRequest com barra é muito lento no PowerShell 5)
            Start-BitsTransfer -Source $url -Destination $exe -DisplayName "Baixando o Python $PyVersao" -Description "python.org"
        } catch {
            $ProgressPreference = "SilentlyContinue"
            Invoke-WebRequest $url -OutFile $exe -UseBasicParsing
        }
        Write-Host "Instalando o Python - abre uma janelinha do Python com a barra de progresso (1 a 3 minutos)..."
        # /passive: mostra a barra de progresso do instalador do Python, sem perguntar nada
        $p = Start-Process $exe -ArgumentList "/passive InstallAllUsers=1 PrependPath=1 Include_launcher=1 Include_test=0" -Wait -PassThru
        if ($p.ExitCode -ne 0) { throw "instalador do Python saiu com codigo $($p.ExitCode)" }
        Atualizar-Path
    } catch {
        Write-Host "Nao deu pelo python.org ($_). Tentando pelo winget..." -ForegroundColor Yellow
        Winget "Python.Python.3.13"
    }
}

if (-not $SoAtualizar) {
    Passo "Conferindo os programas (Git, Python 3.13, Google Chrome)"
    if (-not (Tem "git")) { Write-Host "Instalando o Git..."; Winget "Git.Git" }
    $temPy = $false
    try { & py -3.13 -c "print(1)" *> $null; $temPy = ($LASTEXITCODE -eq 0) } catch { $temPy = $false }
    if (-not $temPy) { Instalar-Python }
    $chrome = @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe", "$env:LocalAppData\Google\Chrome\Application\chrome.exe")
    if (-not ($chrome | Where-Object { Test-Path $_ })) { Write-Host "Instalando o Google Chrome..."; Winget "Google.Chrome" }
    $excel = $false
    try { $x = New-Object -ComObject Excel.Application; $x.Quit(); $excel = $true } catch { $excel = $false }
    if (-not $excel) { Write-Host "ATENCAO: nao achei o Microsoft Excel. O Atlas precisa dele para o consolidado (tabelas dinamicas)." -ForegroundColor Yellow }
}

Passo "Baixando o Atlas do GitHub"
# 14/12: o repositorio mudou de atlas-cip para Atlas-DWZ — aproveita a pasta antiga, se existir
if ((-not (Test-Path "$Clone\.git")) -and (Test-Path "$Orq\atlas-cip\.git")) {
    Rename-Item "$Orq\atlas-cip" "Atlas-DWZ"
}
if (Test-Path "$Clone\.git") {
    git -C $Clone remote set-url origin $Repo
    git -C $Clone pull --ff-only | Out-Host
} else {
    New-Item -ItemType Directory -Force -Path $Orq | Out-Null
    git clone $Repo $Clone | Out-Host
}
if (-not (Test-Path "$Clone\sistema\orquestrador_cip_v19.py")) { throw "Nao consegui baixar o Atlas do GitHub ($Repo)." }

Passo "Criando as pastas em C:\CIP"
foreach ($p in @("$Base\Consolidado", "$Base\dados", "$Base\logs", "$Orq\IQ09", $Sis)) { New-Item -ItemType Directory -Force -Path $p | Out-Null }

Passo "Copiando o Atlas para $Sis (o config e os relatorios deste PC nao sao tocados)"
robocopy "$Clone\sistema" $Sis /E /NFL /NDL /NJH /NJS /NP /XF config_orquestrador.json /XD __pycache__ | Out-Null
Copy-Item "$Clone\INICIAR ATLAS.bat" "$Orq\INICIAR ATLAS.bat" -Force
Copy-Item "$Clone\atualizar.bat" "$Orq\Atualizar Atlas.bat" -Force

$cfg = "$Sis\config_orquestrador.json"
if (-not (Test-Path $cfg)) {
    Passo "Criando o config deste PC"
    $dl = (New-Object -ComObject Shell.Application).NameSpace("shell:Downloads").Self.Path
    if (-not $dl) { $dl = "$env:USERPROFILE\Downloads" }
    New-Item -ItemType Directory -Force -Path "$dl\Nova pasta" | Out-Null
    $txt = Get-Content "$Sis\config_orquestrador.modelo.json" -Raw -Encoding UTF8
    $txt = $txt.Replace("__DOWNLOADS__", $dl.Replace("\", "\\"))
    [IO.File]::WriteAllText($cfg, $txt, (New-Object Text.UTF8Encoding($false)))
    Write-Host "Pasta dos downloads do WFM: $dl\Nova pasta"
}

Passo "Instalando as bibliotecas do Python"
& py -3.13 -m pip install --quiet --disable-pip-version-check --upgrade pip | Out-Host
& py -3.13 -m pip install --quiet --disable-pip-version-check -r "$Clone\requirements.txt" | Out-Host
if ($LASTEXITCODE -ne 0) { throw "Falhou a instalacao das bibliotecas (pip)." }

if (-not $SoAtualizar) {
    Passo "Criando os atalhos na Area de Trabalho"
    $ws = New-Object -ComObject WScript.Shell
    $desk = [Environment]::GetFolderPath("Desktop")
    foreach ($a in @(@("Atlas", "$Orq\INICIAR ATLAS.bat"), @("Atlas - Atualizar", "$Orq\Atualizar Atlas.bat"))) {
        $s = $ws.CreateShortcut("$desk\$($a[0]).lnk")
        $s.TargetPath = $a[1]; $s.WorkingDirectory = $Orq; $s.IconLocation = "$Sis\atlas_globo.ico"; $s.WindowStyle = 7
        $s.Save()
    }
}

$ver = (git -C $Clone log -1 --format="%h %cd" --date=format:"%d/%m/%Y %H:%M")
Write-Host ""
Write-Host "PRONTO! Atlas versao $ver em $Sis" -ForegroundColor Green
if (-not $SoAtualizar) {
    Write-Host "Falta (uma vez so neste PC):"
    Write-Host "  1. Copiar o consolidado do mes para C:\CIP\Consolidado (ex.: Dezembro.xlsx) e a IQ09 para $Orq\IQ09"
    Write-Host "  2. Abrir o Atlas (atalho 'Atlas') e fazer os logins no Chrome dele: Microsoft/Ativa, WFM, COB, OLT Cloud (VPN) e CRM"
    Write-Host "  3. Nunca rodar o Atlas em dois PCs ao mesmo tempo (o Ativa so aceita 1 login)"
}
