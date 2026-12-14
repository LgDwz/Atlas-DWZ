# Atlas — CIP Telecom

Automação das medições (WFM → consolidado → Ativa → resolve → CRM → K.System).

## Instalar num PC novo

Mande o **`INSTALAR ATLAS.bat`** para o PC (WhatsApp, e-mail, pendrive) e dê **dois cliques**.
Na primeira vez o GitHub pede o login (o repositório é privado).

Se preferir o CMD, o comando equivalente é:

```
winget install -e --id Git.Git --accept-source-agreements --accept-package-agreements & "%ProgramFiles%\Git\cmd\git.exe" clone https://github.com/LgDwz/atlas-cip.git C:\CIP\Orquestrador\atlas-cip & powershell -NoProfile -ExecutionPolicy Bypass -File C:\CIP\Orquestrador\atlas-cip\instalar.ps1
```

O instalador:
- instala o que faltar: Git, Python 3.13, Google Chrome e as bibliotecas (`requirements.txt`);
- cria `C:\CIP` (Consolidado, dados, logs, Orquestrador\IQ09, Orquestrador\sistema);
- copia o Atlas e cria o `config_orquestrador.json` com a pasta de downloads do usuário do PC;
- cria os atalhos **Atlas** e **Atlas - Atualizar** na Área de Trabalho.

Depois, uma vez só: copiar o consolidado do mês e a IQ09, abrir o Atlas e fazer os logins (Ativa, WFM, COB, OLT Cloud com VPN, CRM).

## Atualizar

Atalho **Atlas - Atualizar** (ou `C:\CIP\Orquestrador\Atualizar Atlas.bat`). Não mexe no config, nos relatórios nem nos dados do PC.

## Cuidados
- Não rodar o Atlas em dois PCs ao mesmo tempo (o Ativa só aceita 1 login).
- O consolidado fica em cada PC: usar sempre o mesmo PC, ou o consolidado numa pasta compartilhada.
- Repositório **privado**: tem endereços internos e regras de medição. Nada de senha no código.
