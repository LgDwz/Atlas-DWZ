# Atlas-DWZ

Automação das medições (WFM → consolidado → Ativa → resolve → CRM → K.System), feita pelo Luiz (LgDwz).

## Instalar num PC novo

Abra o **PowerShell** (botão direito no Iniciar → Windows PowerShell), cole e aperte Enter:

```
irm https://raw.githubusercontent.com/LgDwz/Atlas-DWZ/main/i.ps1 | iex
```

Não clique dentro da janela enquanto instala. No fim aparece **PRONTO!**.

O instalador:
- instala o que faltar: Git, Python 3.13, Google Chrome e as bibliotecas (`requirements.txt`);
- cria `C:\CIP` (Consolidado, dados, logs, Orquestrador\IQ09, Orquestrador\sistema);
- copia o Atlas e cria o `config_orquestrador.json` com a pasta de downloads do usuário do PC;
- cria os atalhos **Atlas** e **Atlas - Atualizar** na Área de Trabalho.

Também dá para instalar com dois cliques no **`INSTALAR ATLAS.bat`**.

Depois, uma vez só: copiar o consolidado do mês e a IQ09, abrir o Atlas e fazer os logins (Ativa, WFM, COB, OLT Cloud com VPN, CRM, CIP Platform).

## Atualizar

Atalho **Atlas - Atualizar**. Não mexe no config, nos relatórios nem nos dados do PC.

## Cuidados
- Não rodar o Atlas em dois PCs ao mesmo tempo (o Ativa só aceita 1 login).
- O consolidado fica em cada PC: usar sempre o mesmo PC, ou o consolidado numa pasta compartilhada.
- Nada de senha no código: os logins são feitos no Chrome de cada PC.
