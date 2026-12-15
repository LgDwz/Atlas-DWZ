# -*- coding: utf-8 -*-
"""Atlas (antigo Orquestrador CIP) — roda o processo diário inteiro e, no fim, a "Automação Ligga v10" da CIP.

Fluxo (o mesmo que o Luiz faz à mão):
  1. OFS (copel.etadirect.com): baixa os CSVs dos dias que faltam no consolidado (até D-1), nas filas CIP / CIP_CAPITAL / CIP_LITORAL.
  2. Consolidado do mês (ex.: Desktop\\Outubro.xlsx): insere as linhas no fim das abas CONSOLIDADO, salva e atualiza as tabelas dinâmicas.
  3. Pega as executadas com o filtro da tabela dinâmica (Status = Concluída e Tarefa = vazio / GPON Cliente / Novo Cliente [+ RDM no Curitiba]).
  4. Ativa: lê os boletins da CIP do mês (somente leitura) e compara — reparo pelo GOS, o resto pelo contrato.
  5/6. Abre UMA janela de Chrome para cada polo + tipo (Reparo Cascavel, Reparo Curitiba, Ativação Curitiba...) e roda a automação da CIP
     (2026.07.10_automacao_ligga.py, sem alterar nada nela) em todas ao mesmo tempo, entregando as linhas direto para ela.
     (Com "paralelo_por_tipo": false no config, volta ao modo antigo: uma de cada vez, colando na planilha do Google.)
  7. Lê o Ativa de novo e gera um relatório: lançadas / tentou e não entrou / não suportadas pela automação.
  8. Roda o "Ler boletins" (o mesmo do script_ativa_new_v1.py) e envia a leitura para o CRM.

Como abrir:  dois cliques em  iniciar_orquestrador.bat   (ou:  py orquestrador_cip.py)
Opções:
  --so-conferir     faz 1 a 4 e gera o relatório das faltantes, SEM colar no Google e SEM rodar a automação da CIP (bom para testar)
  --sem-ofs         não baixa nada do OFS (usa os CSVs que já estão na pasta)
  --sem-consolidado não mexe no Excel (usa o consolidado como está)
  --dia DD/MM/AAAA  trabalha até esse dia em vez de D-1

Não altera nenhum arquivo da CIP. Usa um perfil de Chrome só dele (pasta perfil_chrome_orquestrador) para lembrar os logins.
"""
import argparse
import csv
import datetime as dt
import glob
import importlib.util
import json
from urllib.parse import quote
import logging
import os
import re
import shutil
import sys
import time
import traceback
from collections import defaultdict, Counter

AQUI = os.path.dirname(os.path.abspath(__file__))
ARQ_CONFIG = os.path.join(AQUI, 'config_orquestrador.json')


def _pasta_cip():
    """Pasta da automação da CIP (2026.07.10_automacao_ligga.py, script_ativa_new_v1.py, dir_automacao_v7, leituras).
    O orquestrador fica numa pasta própria; a CIP continua na V3-Automação. Dá para mudar no config: "pasta_automacao_cip"."""
    try:
        with open(ARQ_CONFIG, encoding='utf-8') as f:
            p = json.load(f).get('pasta_automacao_cip')
    except Exception:
        p = None
    return p or os.path.join(os.path.dirname(AQUI), 'V3-Automação')


PASTA_CIP = _pasta_cip()
ARQ_CIP = os.path.join(PASTA_CIP, '2026.07.10_automacao_ligga.py')
# 19/11: o que é "lixo de trabalho" (logs, telas salvas, backups do consolidado e os perfis do Chrome) fica FORA do
# OneDrive, em C:\CIP — o OneDrive ficava sincronizando milhares de arquivos e travando o Chrome/Excel.
# Os relatórios continuam aqui (são o que o Luiz abre).
PASTA_CIP_LOCAL = r'C:\CIP'
_ATLAS_ABERTO_EM = __import__('time').time()
PASTA_LOGS = os.path.join(PASTA_CIP_LOCAL, 'logs')
PASTA_RELATORIOS = os.path.join(AQUI, 'orquestrador_relatorios')
PERFIL_CHROME = os.path.join(PASTA_CIP_LOCAL, 'perfil_chrome_orquestrador')

CONFIG_PADRAO = {
    "pasta_consolidado": r'C:\CIP\Consolidado',
    "pasta_csv": os.path.join(os.path.expanduser('~'), 'Downloads', 'Nova pasta'),
    "url_planilha_google": "https://docs.google.com/spreadsheets/d/1QPtPHMr5o-GGTtY8mzDWEVhsx2bUce6vK6jArPI7bnY/edit#gid=0",
    "url_ofs": "https://copel.etadirect.com/",
    "url_ativa": "https://ativaext-horizonstelecom.msappproxy.net/",
    "integrador_ativa": ["BDX-ELEVIE"],
    # polo do consolidado -> fila do OFS, aba do consolidado, aba do Google (= aba da automação da CIP), lote no Ativa
    "polos": {
        "CASCAVEL": {"fila_ofs": "CIP", "fila_ofs_id": "5676", "aba_consolidado": "CONSOLIDADO CASCAVEL", "aba_google": "CASCAVEL", "lote_ativa": "CEL"},
        "CURITIBA": {"fila_ofs": "CIP_CAPITAL", "fila_ofs_id": "5522", "aba_consolidado": "CONSOLIDADO CURITIBA", "aba_google": "CURITIBA", "lote_ativa": "CTA"},
        "LITORAL": {"fila_ofs": "CIP_LITORAL", "fila_ofs_id": "6765", "aba_consolidado": "CONSOLIDADO LITORAL", "aba_google": "MATINHOS", "lote_ativa": "MAT"}
    },
    # filtro da tabela dinâmica (Tarefa visível). "" = (vazio)
    "tarefas_executadas": ["", "GPON Cliente", "Novo Cliente"],
    "tarefas_executadas_extra": {"CURITIBA": ["RDM - NAP/FTTA Modernização"]},
    "ordem_tipos": ["Reparo", "Ativação", "Remanejamento Externo", "Remanejamento Interno"],
    "tipos_ignorar": ["Refeição", "Deslocamento", "Assistência"],
    # Tipos que a tabela dinâmica do consolidado mostra (o resto fica oculto e não conta). Igual ao Outubro.xlsx.
    "tipos_executados": ["Ativação", "Ativação Corporativo", "Remanejamento Externo", "Remanejamento Interno", "Reparo"],
    "tipos_executados_extra": {"CURITIBA": ["RDM"]},
    # Tipos que o Luiz lança à mão (a automação da CIP não consegue): o orquestrador nem tenta, já manda para "Lançar à mão".
    "tipos_lancar_a_mao": ["Remanejamento Interno", "RDM", "Ativação MESH"],
    # Tarefas do OFS que são MESH: entram na conferência, mas a automação da CIP não lança (vão para "Lançar à mão")
    "tarefas_mesh": ["Roteador MESH"],
    "max_dias_para_tras": 15,
    "paralelo_por_polo": True,
    "paralelo_por_tipo": True,
    "max_janelas": 12,
    "ler_boletins_no_fim": True,
    "crm_url": "http://212.85.22.151:5000",
    "script_ler_boletins": "script_ativa_new_v3.py",
    "zoom_chrome": "60%",
    # Módulo Ativação (preencher os "Em Preenchimento" dos BMs de Ativação GPON e Corporativo)
    # ativacao_modo: "teste" (só monta o plano e o relatório) | "salvar" (Apenas Salvar) | "submeter" (submete; SN fora da IQ09 é reprovado)
    "preencher_ativacoes": True,
    "ativacao_modo": "teste",
    "arquivo_iq09": "",
    "pasta_iq09": "",
    "url_cob": "https://cob.liggatelecom.com.br/"
}

MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
MESES_OFS = {m.lower(): i + 1 for i, m in enumerate(MESES)}
MESES_OFS['marco'] = 3

log = logging.getLogger('orquestrador')


# ═══════════════════════════════════════════ utilidades (sem navegador / sem Excel) ═══════════════════════════════════════════
def carregar_config():
    cfg = json.loads(json.dumps(CONFIG_PADRAO))
    if os.path.isfile(ARQ_CONFIG):
        with open(ARQ_CONFIG, encoding='utf-8') as f:
            user = json.load(f)
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    else:
        with open(ARQ_CONFIG, 'w', encoding='utf-8') as f:
            json.dump(cfg, f, indent=2, ensure_ascii=False)
    if PASTA_LOCAL_ATIVA:
        # 19/11: durante a rodada o consolidado é trabalhado numa cópia FORA do OneDrive (o OneDrive trocava o arquivo
        # por baixo do Excel e derrubava a gravação). No fim da rodada a cópia volta para a pasta do OneDrive.
        cfg['pasta_consolidado_onedrive'] = cfg['pasta_consolidado']
        cfg['pasta_consolidado'] = PASTA_LOCAL_ATIVA
    return cfg


PASTA_LOCAL_ATIVA = None
PASTA_LOCAL_PADRAO = r'C:\CIP\Consolidado'


def _arquivos_mes(pasta):
    if not pasta or not os.path.isdir(pasta):
        return []
    return [n for n in os.listdir(pasta) if n.lower().endswith('.xlsx') and not n.startswith('~$')
            and os.path.splitext(n)[0] in MESES]


def consolidado_para_local(cfg):
    """Copia as planilhas dos meses da pasta do OneDrive para a pasta local (só se a do OneDrive for mais nova)."""
    import shutil
    origem, local = cfg['pasta_consolidado'], cfg.get('pasta_consolidado_local') or PASTA_LOCAL_PADRAO
    os.makedirs(local, exist_ok=True)
    for n in _arquivos_mes(origem):
        o, d = os.path.join(origem, n), os.path.join(local, n)
        if not os.path.isfile(d) or os.path.getmtime(o) > os.path.getmtime(d) + 2:
            if consolidado_integro(o):
                shutil.copy2(o, d)
                log.info('Consolidado: copiei %s do OneDrive para a pasta local %s.', n, local)
            else:
                log.warning('Consolidado: %s no OneDrive está corrompido — uso a cópia local.', n)
    return local


def consolidado_para_onedrive(local, destino):
    """Devolve para o OneDrive as planilhas que a rodada mudou (só se estiverem inteiras)."""
    import shutil
    for n in _arquivos_mes(local):
        l, d = os.path.join(local, n), os.path.join(destino, n)
        if os.path.isfile(d) and os.path.getmtime(l) <= os.path.getmtime(d) + 2:
            continue
        if not consolidado_integro(l):
            log.warning('Consolidado: %s local está corrompido — NÃO copiei para o OneDrive.', n)
            continue
        for tent in range(5):
            try:
                tmp = d + '.tmp_orq'
                shutil.copy2(l, tmp)
                os.replace(tmp, d)
                log.info('Consolidado: %s atualizado no OneDrive (%s).', n, destino)
                break
            except Exception as e:
                if tent == 4:
                    log.warning('Consolidado: não consegui copiar %s para o OneDrive (%s). A versão certa está em %s.', n, e, l)
                time.sleep(3)


def nome_csv(fila, dia):
    """Nome que o próprio OFS dá ao exportar: Atividades-CIP_CAPITAL_27_10_26.csv"""
    return 'Atividades-%s_%s.csv' % (fila, dia.strftime('%d_%m_%y'))


def arquivo_consolidado(cfg, dia):
    """Planilha do mês. Procura na pasta do config; se não estiver lá, procura na pasta de cima e na Área de Trabalho
    (o arquivo às vezes é movido). Se não existir em lugar nenhum, devolve o caminho na pasta do config."""
    nome = '%s.xlsx' % MESES[dia.month - 1]
    pasta = cfg['pasta_consolidado']
    cands = [pasta, os.path.dirname(pasta.rstrip('\\/')), os.path.join(os.path.expanduser('~'), 'OneDrive', 'Desktop'),
             os.path.join(os.path.expanduser('~'), 'Desktop')]
    # o mês que já fechou às vezes é guardado na pasta do ano (ex.: Área de Trabalho\2026\Outubro.xlsx)
    cands += [os.path.join(c, str(dia.year)) for c in list(cands) if c]
    for c in cands:
        p = os.path.join(c, nome)
        if c and os.path.isfile(p):
            return p
    return os.path.join(pasta, nome)


def chaves_cabecalho(cab):
    """Nomes únicos, no padrão do Excel para cabeçalho repetido: OLD, OLD_1, OLD_2…"""
    vistos, out = Counter(), []
    for h in cab:
        h = (h or '').strip()
        out.append(h if vistos[h] == 0 else '%s_%d' % (h, vistos[h]))
        vistos[h] += 1
    return out


def para_data(v):
    """Aceita datetime, date, '27/10/26', '27/10/2026', '2026-10-27'. Devolve date ou None."""
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return dt.date(v.year, v.month, v.day)
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()[:10]
    for fmt in ('%d/%m/%y', '%d/%m/%Y', '%Y-%m-%d'):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def texto(v):
    """Valor do Excel/CSV -> texto como aparece na planilha (int sem .0, data dd/mm/aaaa, hora HH:MM)."""
    if v is None:
        return ''
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    if isinstance(v, dt.datetime):
        if (v.year, v.month, v.day) in ((1899, 12, 30), (1899, 12, 31), (1900, 1, 1)):
            return '%02d:%02d' % (v.hour, v.minute)
        if v.hour == 0 and v.minute == 0:
            return '%02d/%02d/%04d' % (v.day, v.month, v.year)
        return '%02d/%02d/%04d %02d:%02d' % (v.day, v.month, v.year, v.hour, v.minute)
    if isinstance(v, dt.time):
        return '%02d:%02d' % (v.hour, v.minute)
    if isinstance(v, dt.date):
        return '%02d/%02d/%04d' % (v.day, v.month, v.year)
    return str(v).strip()


def chave_gos(id_externo):
    """'GOS-20260930-169912-1272111' -> 'GOS-20260930-169912'"""
    m = re.match(r'\s*(GOS-\d{8}-\d+)', str(id_externo or ''), re.I)
    return m.group(1).upper() if m else None


def chave_ativa(identificador):
    """Identificador da coluna 'Atividade' do Ativa -> chave de comparação."""
    s = str(identificador or '').strip()
    g = chave_gos(s)
    if g:
        return g
    m = re.match(r'INT-(\d+)', s, re.I)
    if m:
        return m.group(1)
    return s


def id_externo_para_ativa(reg):
    """O que vai no campo 'ID Sistema Externo' do Ativa. No Reparo, o Ativa não reconhece o GOS com o 3º número
    (GOS-20261022-185967-1286405): vai só GOS-data-protocolo (GOS-20261022-185967), igual o Luiz faz na planilha."""
    v = texto(reg.get('ID Sistema Externo'))
    if texto(reg.get('Tipo de Atividade')).lower() == 'reparo':
        return chave_gos(v) or v
    return v


def eh_mesh(reg, cfg):
    return texto(reg.get('Tarefa')) in set(cfg.get('tarefas_mesh', ['Roteador MESH']))


def no_ativa(reg, idx, cfg):
    """A atividade já está no Ativa? MESH só conta se estiver num boletim de MESH, e o resto só num boletim que não é de MESH
    (o mesmo contrato pode ter a ativação GPON e a do MESH)."""
    k = chave_atividade(reg)
    if not k or k not in idx:
        return False
    mesh = eh_mesh(reg, cfg)
    return any(('mesh' in str(b[3] or '').lower()) == mesh for b in idx[k])


def chave_atividade(reg):
    """Chave pela qual a atividade aparece no Ativa: reparo pelo GOS, o resto pelo contrato."""
    tipo = texto(reg.get('Tipo de Atividade'))
    if tipo.lower() == 'reparo':
        return chave_gos(reg.get('ID Sistema Externo'))
    if tipo.upper() == 'RDM':   # 14/12 (Luiz): o RDM aparece no BM de Manutenção pelo ID da atividade
        return re.sub(r'\.0$', '', texto(reg.get('ID Atividade'))) or None
    return texto(reg.get('Contrato')) or None


def filtrar_executadas(registros, cfg, polo):
    """Mesmo filtro da tabela dinâmica: Concluída + Tarefa permitida. Tira Refeição/Deslocamento."""
    permitidas = set(cfg['tarefas_executadas']) | set(cfg.get('tarefas_executadas_extra', {}).get(polo, [])) | set(cfg.get('tarefas_mesh', []))
    tipos_ok = set(cfg.get('tipos_executados') or []) | set(cfg.get('tipos_executados_extra', {}).get(polo, []))
    out = []
    for r in registros:
        if texto(r.get('Status da Atividade')) != 'Concluída':
            continue
        if texto(r.get('Tarefa')) not in permitidas:
            continue
        tipo = texto(r.get('Tipo de Atividade'))
        if tipo in cfg['tipos_ignorar']:
            continue
        if tipos_ok and tipo not in tipos_ok:
            continue
        out.append(r)
    return out


# 🧪 BETA: tipos que normalmente ficam "lançar à mão" e que a automação da CIP passa a lançar quando a caixinha Beta está marcada.
# Chave = tipo (como o orquestrador chama); valor = texto procurado na "Descrição Adicional" do BM (sem diferenciar maiúscula).
BETA_DESC_BM = {'ativação corporativo': 'ativação corporativo', 'ativação mesh': 'ativação mesh', 'remanejamento interno': 'remanejamento interno'}
BETA_ATIVO = False


def tipos_suportados_cip(caminho_config_polos, aba_google):
    """Lê o config_polos.json da automação da CIP (aba 'Configuração por Polo'), menos os tipos que o Luiz lança à mão.
    Com o Beta ligado, os tipos de BETA_DESC_BM também entram."""
    a_mao = {t.lower() for t in carregar_config().get('tipos_lancar_a_mao', [])}
    tipos = _tipos_config_cip(caminho_config_polos, aba_google)
    if BETA_ATIVO:
        return (tipos | set(BETA_DESC_BM)) - (a_mao - set(BETA_DESC_BM))
    return tipos - a_mao


def _tipos_config_cip(caminho_config_polos, aba_google):
    try:
        with open(caminho_config_polos, encoding='utf-8') as f:
            c = json.load(f)
        return {t.lower() for t, desc in (c.get(aba_google) or {}).items() if str(desc).strip()}
    except Exception:
        return {'reparo', 'ativação', 'remanejamento externo', 'remanejamento interno'}


def dias_faltando(ultimo_dia, ate, max_para_tras):
    """Dias depois do último que está no consolidado, até 'ate' (inclusive)."""
    inicio = (ultimo_dia + dt.timedelta(days=1)) if ultimo_dia else dt.date(ate.year, ate.month, 1)
    inicio = max(inicio, ate - dt.timedelta(days=max_para_tras))
    out, d = [], inicio
    while d <= ate:
        out.append(d)
        d += dt.timedelta(days=1)
    return out


# ═══════════════════════════════════════════ janelas de aviso ═══════════════════════════════════════════
_tk = None


def tk_root():
    global _tk
    if _tk is None:
        import tkinter as tk
        _tk = tk.Tk()
        _tk.withdraw()
        _tk.attributes('-topmost', True)
    return _tk


UI = None  # a tela (App) quando aberta pela janela; None no modo terminal


class Parado(Exception):
    """A pessoa clicou em Parar."""


def checar_parada():
    if UI is not None and UI.parar.is_set():
        raise Parado('Parado pelo usuário.')
    esperar_se_pausado()


def esperar_se_pausado():
    """⏸ Pausa: segura aqui enquanto o botão Pausar estiver ligado (Parar continua valendo)."""
    if UI is None or not UI.pausa.is_set():
        return
    log.info('⏸ Pausado — clique em Continuar para seguir.')
    while UI.pausa.is_set() and not UI.parar.is_set():
        time.sleep(0.5)
    if UI.parar.is_set():
        raise Parado('Parado pelo usuário.')
    log.info('▶ Continuando.')


class EventoComPausa:
    """Fica no lugar do stop_requested da automação da CIP: ela pergunta "devo parar?" antes de cada passo;
    enquanto o orquestrador estiver pausado, a pergunta fica esperando — então ela pausa entre um passo e outro,
    sem mexer no código dela."""
    def __init__(self, ev):
        self._ev = ev

    def is_set(self):
        while UI is not None and UI.pausa.is_set() and not self._ev.is_set() and not UI.parar.is_set():
            time.sleep(0.5)
        return self._ev.is_set()

    def __getattr__(self, nome):
        return getattr(self._ev, nome)


def aviso(titulo, msg):
    log.info('[AVISO] %s — %s', titulo, msg.replace('\n', ' '))
    if UI is not None:
        UI.mensagem(titulo, msg)
        return
    from tkinter import messagebox
    messagebox.showinfo(titulo, msg, parent=tk_root())


def pergunta(titulo, msg):
    if UI is not None:
        r = UI.confirmar(titulo, msg)
    else:
        from tkinter import messagebox
        r = messagebox.askyesno(titulo, msg, parent=tk_root())
    log.info('[PERGUNTA] %s — resposta: %s', titulo, 'sim' if r else 'não')
    return r


def salvar_opcao_config(chave, valor):
    """15/12: grava uma opção no config_orquestrador.json (para lembrar a chave das Opções)."""
    try:
        caminho = ARQ_CONFIG
        with open(caminho, encoding='utf-8') as f:
            c = json.load(f)
        if c.get(chave) == valor:
            return
        c[chave] = valor
        tmp = caminho + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(c, f, ensure_ascii=False, indent=2)
        os.replace(tmp, caminho)
    except Exception as e:
        log.warning('Não consegui gravar a opção %s no config (%s).', chave, str(e)[:80])


_BW_PERGUNTOU = {'feito': False}


def bitwarden_pronto(cfg=None):
    """15/12: desbloqueia o cofre do Bitwarden uma vez (pede a senha mestra numa janelinha). False = segue sem ele."""
    try:
        import cofre_bitwarden as BW
    except Exception:
        return False
    if BW.ativo():
        return True
    cfg = cfg or carregar_config()
    if not cfg.get('usar_bitwarden', False) or _BW_PERGUNTOU['feito']:
        return False
    _BW_PERGUNTOU['feito'] = True          # pergunta uma vez só por rodada
    if not BW.instalado():
        log.warning('Bitwarden ligado nas Opções, mas o programa "bw" não está instalado neste PC (o "Atlas - Atualizar" instala). Logins manuais.')
        return False
    if UI is None or not hasattr(UI, 'pedir_senha'):
        return False
    senha = UI.pedir_senha('Bitwarden', 'Senha mestra do Bitwarden (para o Atlas fazer os logins sozinho).\n'
                                        'Ela não é gravada. Deixe vazio para fazer os logins à mão nesta rodada.')
    if not senha:
        log.info('Bitwarden: sem senha mestra — logins manuais nesta rodada.')
        return False
    ok = BW.desbloquear(senha)
    senha = None
    if ok:
        log.info('Bitwarden: cofre desbloqueado — os logins vão ser feitos sozinhos.')
    else:
        log.warning('Bitwarden: %s — logins manuais nesta rodada.', BW.motivo())
    return ok


def bitwarden_trancar():
    _BW_PERGUNTOU['feito'] = False
    try:
        import cofre_bitwarden as BW
        import login_auto
        BW.trancar()
        login_auto.nova_rodada()
    except Exception:
        pass


def login_bitwarden(sistema, drv, logado):
    """15/12: tenta entrar sozinho pelo Bitwarden. True = logado."""
    try:
        import login_auto
        if login_auto.sistema_do_nome(sistema) is None or not bitwarden_pronto():
            return False
        if UI is not None:
            UI.pedir_login(sistema, 'Estou entrando sozinho pelo Bitwarden — se o celular pedir para aprovar o acesso, aprove.')
        try:
            return login_auto.tentar(drv, sistema, logado)
        finally:
            if UI is not None:
                UI.login_ok()
    except Parado:
        raise
    except Exception as e:
        log.warning('Bitwarden: o login automático no %s falhou (%s) — faça à mão.', sistema, str(e)[:100])
        return False


def esperar_login(sistema, instrucao, logado, recarregar=None, limite_min=20, drv=None):
    """Espera a pessoa logar. Continua quando percebe o login sozinho OU quando a pessoa clica em "OK — já estou logado".
    Um clique libera todas as janelas que estiverem esperando login naquele momento.
    15/12: com o Bitwarden ligado (Opções), antes de pedir tenta entrar sozinho com o usuário/senha do cofre."""
    if logado():
        return
    if drv is not None and login_bitwarden(sistema, drv, logado):
        return
    log.info('Aguardando login no %s…', sistema)
    if UI is not None:
        UI.pedir_login(sistema, instrucao)
    else:
        print('\n>>> Faça o login no %s na janela do Chrome. %s (eu percebo sozinho quando terminar)\n' % (sistema, instrucao))
    try:
        fim = time.time() + limite_min * 60
        cliques = UI.cliques_login if UI is not None else 0
        while time.time() < fim:
            checar_parada()
            if logado():
                log.info('%s: logado.', sistema)
                return
            if UI is not None and UI.cliques_login != cliques:
                cliques = UI.cliques_login
                log.info('%s: você clicou em "OK — já estou logado". Conferindo…', sistema)
                if recarregar:
                    try:
                        recarregar()
                    except Exception as e:
                        log.warning('%s: erro ao recarregar (%s).', sistema, str(e)[:100])
                for _ in range(8):  # até ~16 s para a página carregar logada
                    time.sleep(2)
                    if logado():
                        log.info('%s: logado.', sistema)
                        return
                log.warning('%s: você confirmou o login, mas não reconheci a página de logado. Continuando assim mesmo.', sistema)
                return
            time.sleep(2)
        raise RuntimeError('Passaram %d minutos sem login no %s.' % (limite_min, sistema))
    finally:
        if UI is not None:
            UI.login_ok()


def entrar_cob(drv, cfg):
    """Abre o COB numa aba e espera o login (a busca da NAP no COB só funciona logado). Se não der, segue sem o COB."""
    url = cfg.get('url_cob', 'https://cob.liggatelecom.com.br/')
    antes = drv.current_window_handle
    try:
        drv.switch_to.new_window('tab')
        drv.get(url)
        time.sleep(2)

        def logado():
            try:
                return drv.execute_script(
                    "var p=document.querySelector('input[type=password]');"
                    "return !(p && p.offsetParent!==null) && document.body && document.body.innerText.trim().length>50;")
            except Exception:
                return False
        esperar_login('COB', 'Entre no COB (cob.liggatelecom.com.br) NESSA janela do Chrome. É de lá que eu pego a NAP quando o WFM não tem.',
                      logado, recarregar=lambda: drv.get(url), drv=drv)
        return drv.current_window_handle
    except Parado:
        raise
    except Exception as e:
        log.warning('COB: não consegui confirmar o login (%s) — sigo sem o COB (NAP só do WFM / Splitter).', str(e)[:120])
        return None
    finally:
        try:
            drv.switch_to.window(antes)
        except Exception:
            pass


def copiar_para_area_de_transferencia(txt):
    try:
        importar_win32com()
        import win32clipboard
        import win32con
        for _ in range(5):
            try:
                win32clipboard.OpenClipboard()
                break
            except Exception:
                time.sleep(0.3)
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(txt, win32con.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()
    except Exception as e:
        log.info('Área de transferência pelo tkinter (%s).', e)
        r = tk_root()
        r.clipboard_clear()
        r.clipboard_append(txt)
        r.update()


class TecladoWindows:
    """Teclas de verdade no Windows (como se a pessoa apertasse). O Google Planilhas só aceita Ctrl+V real."""
    VK = {'ctrl': 0x11, 'shift': 0x10, 'alt': 0x12, 'end': 0x23, 'delete': 0x2E, 'v': 0x56, 'home': 0x24}

    def __init__(self):
        import ctypes
        self.u = ctypes.windll.user32
        self.ct = ctypes

    def combo(self, *teclas):
        vks = [self.VK[t] for t in teclas]
        for v in vks:
            self.u.keybd_event(v, 0, 0, 0)
            time.sleep(0.05)
        for v in reversed(vks):
            self.u.keybd_event(v, 0, 2, 0)
            time.sleep(0.05)
        time.sleep(0.4)

    def trazer_para_frente(self, parte_do_titulo):
        ct, u = self.ct, self.u
        achados = []

        @ct.WINFUNCTYPE(ct.c_bool, ct.c_void_p, ct.c_void_p)
        def cb(hwnd, _):
            n = u.GetWindowTextLengthW(hwnd)
            if n and u.IsWindowVisible(hwnd):
                buf = ct.create_unicode_buffer(n + 1)
                u.GetWindowTextW(hwnd, buf, n + 1)
                if parte_do_titulo.lower() in buf.value.lower() and 'chrome' in buf.value.lower():
                    achados.append(hwnd)
            return True
        u.EnumWindows(cb, 0)
        if not achados:
            return False
        h = achados[0]
        u.keybd_event(0x12, 0, 0, 0)
        u.ShowWindow(h, 3)
        u.SetForegroundWindow(h)
        u.keybd_event(0x12, 0, 2, 0)
        time.sleep(0.8)
        return u.GetForegroundWindow() == h


# ═══════════════════════════════════════════ Chrome ═══════════════════════════════════════════
def abrir_chrome(cfg, pasta_download, perfil=None):
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    op = Options()
    op.add_argument('--user-data-dir=%s' % (perfil or PERFIL_CHROME))
    op.add_argument('--start-maximized')
    op.add_argument('--disable-blink-features=AutomationControlled')
    # 19/11: Chrome escondido atrás de outra janela parava de desenhar o inventário do WFM — não deixa ele "dormir"
    op.add_argument('--disable-backgrounding-occluded-windows')
    op.add_argument('--disable-renderer-backgrounding')
    op.add_argument('--disable-background-timer-throttling')
    # 24/11: o DNS próprio do Chrome (e o DNS seguro) ignoram o DNS da VPN — usa o do Windows, senão o OLT Cloud não resolve
    op.add_argument('--disable-features=CalculateNativeWinOcclusion,AsyncDns,DnsOverHttps')
    zoom = str(float(cfg.get('zoom_chrome', '60%').replace('%', '')) / 100.0)
    op.add_argument('--force-device-scale-factor=%s' % zoom)
    op.add_argument('--log-level=3')
    # 30/11: sem a chave "enable-automation" — com ela o Chrome desliga o "Salvar senha" (e mostra a faixa "controlado por software")
    op.add_experimental_option('excludeSwitches', ['enable-logging', 'enable-automation'])
    op.add_experimental_option('prefs', {
        'dns_over_https.mode': 'off',
        'download.default_directory': os.path.abspath(pasta_download),
        'download.prompt_for_download': False,
        'download.directory_upgrade': True,
        'profile.default_content_setting_values.automatic_downloads': 1,
        'profile.default_content_setting_values.clipboard': 1,
        # 30/11 (Luiz): deixa o Chrome do Atlas oferecer "Salvar senha" e preencher sozinho nas próximas vezes.
        # A senha fica no gerenciador do Chrome (protegida pelo usuário do Windows) — o Atlas não lê nem digita senha.
        'credentials_enable_service': True,
        'profile.password_manager_enabled': True,
        'autofill.profile_enabled': True,
    })
    fechar_chrome_orfao(perfil or PERFIL_CHROME)
    try:
        drv = webdriver.Chrome(options=op)
    except Exception as e:
        if 'DevToolsActivePort' in str(e) or 'crashed' in str(e):
            # o perfil ainda estava preso por um Chrome que sobrou de outra rodada: fecha e tenta de novo
            fechar_chrome_orfao(perfil or PERFIL_CHROME, forcar=True)
            try:
                drv = webdriver.Chrome(options=op)
                drv.set_script_timeout(900)
                return drv
            except Exception as e2:
                e = e2
            # continua travando: o perfil do Chrome estragou (ex.: PC reiniciou com o Chrome aberto).
            # Guarda o perfil velho de lado e abre com um perfil novo, limpo (vai pedir login de novo).
            if 'DevToolsActivePort' in str(e) or 'crashed' in str(e):
                pasta = os.path.normpath(perfil or PERFIL_CHROME)
                if os.path.isdir(pasta):
                    ruim = '%s_estragado_%s' % (pasta, dt.datetime.now().strftime('%Y%m%d_%H%M%S'))
                    try:
                        fechar_chrome_orfao(pasta, forcar=True)
                        os.rename(pasta, ruim)
                        log.warning('O Chrome não abria com o perfil do orquestrador (estragado). Guardei em %s e vou abrir com um perfil novo — '
                                    'vai pedir login de novo.', os.path.basename(ruim))
                        try:
                            drv = webdriver.Chrome(options=op)
                            drv.set_script_timeout(900)
                            return drv
                        except Exception as e3:
                            e = e3
                    except Exception as er:
                        log.warning('Não consegui separar o perfil estragado do Chrome (%s).', str(er)[:120])
        log.warning('Selenium Manager falhou (%s). Tentando webdriver-manager…', str(e)[:120])
        from selenium.webdriver.chrome.service import Service
        from webdriver_manager.chrome import ChromeDriverManager
        caminho = ChromeDriverManager().install()
        if not caminho.lower().endswith('chromedriver.exe'):
            caminho = os.path.join(os.path.dirname(caminho), 'chromedriver.exe')
        drv = webdriver.Chrome(service=Service(caminho), options=op)
    drv.set_script_timeout(900)
    return drv


def copiar_login_microsoft(origem, destino):
    """Copia só os cookies do login da Microsoft (não os do Ativa) do Chrome principal para uma janela nova.
    Assim a janela nova entra sozinha pelo SSO, mas abre a SUA PRÓPRIA sessão no Ativa (um robô não mexe no boletim do outro)."""
    try:
        ck = origem.execute_cdp_cmd('Storage.getCookies', {}).get('cookies', [])
    except Exception:
        ck = origem.execute_cdp_cmd('Network.getAllCookies', {}).get('cookies', [])
    marcas = ('microsoftonline', 'login.microsoft', 'login.live', 'msauth', 'msftauth', 'microsoft.com')
    try:
        destino.execute_cdp_cmd('Network.enable', {})
    except Exception:
        pass
    n = 0
    for c in ck:
        dom = c.get('domain', '')
        if not any(m in dom for m in marcas):
            continue
        novo = {'name': c['name'], 'value': c.get('value', ''), 'path': c.get('path', '/'), 'secure': bool(c.get('secure')), 'httpOnly': bool(c.get('httpOnly'))}
        if c['name'].startswith('__Host-'):
            novo['url'] = 'https://%s%s' % (dom.lstrip('.'), novo['path'])
        else:
            novo['domain'] = dom
        if c.get('sameSite'):
            novo['sameSite'] = c['sameSite']
        if not c.get('session') and (c.get('expires') or -1) > 0:
            novo['expires'] = c['expires']
        try:
            if destino.execute_cdp_cmd('Network.setCookie', novo).get('success', True):
                n += 1
        except Exception:
            pass
    return n


def chrome_vivo(drv):
    """True se a janela do Chrome ainda está aberta e respondendo."""
    try:
        drv.current_window_handle
        drv.current_url
        return True
    except Exception:
        return False


def nova_aba(drv, url):
    """Abre o link numa aba. Se a aba atual ainda estiver em branco (a que o Chrome abre sozinho), usa ela,
    em vez de criar outra (assim não ficam duas abas)."""
    try:
        atual = (drv.current_url or '').lower()
    except Exception:
        atual = ''
    em_branco = atual in ('', 'about:blank', 'data:,') or atual.startswith(('chrome://newtab', 'chrome://new-tab-page', 'chrome-search://'))
    if not em_branco:
        drv.switch_to.new_window('tab')
    drv.get(url)
    return drv.current_window_handle


# ═══════════════════════════════════════════ CSV do OFS: leitura e conferência ═══════════════════════════════════════════
# Sem estas colunas o arquivo veio de outra visão/filtro do OFS e NÃO pode entrar no consolidado.
COLUNAS_OBRIGATORIAS_CSV = ['Recurso', 'ID Atividade', 'ID Sistema Externo', 'Data agendada', 'Status da Atividade',
                            'Contrato', 'Tipo de Atividade', 'Tarefa']
COLUNAS_INTEIRAS_CSV = {'ID Atividade', 'ID Recurso'}


def ler_csv_ofs(caminho):
    """Lê o CSV exportado pelo OFS (UTF-8, separado por vírgula) direto no Python. Devolve (cabeçalho, linhas)."""
    import csv
    with open(caminho, encoding='utf-8-sig', newline='') as f:
        linhas = list(csv.reader(f))
    if not linhas:
        return [], []
    return chaves_cabecalho(linhas[0]), [l for l in linhas[1:] if any((c or '').strip() for c in l)]


def problema_csv_ofs(caminho, dia=None):
    """Confere se o CSV é o export de sempre. Devolve o problema em texto, ou None se estiver certo."""
    try:
        cab, dados = ler_csv_ofs(caminho)
    except Exception as e:
        return 'não consegui ler o arquivo (%s)' % e
    faltam = [c for c in COLUNAS_OBRIGATORIAS_CSV if c not in cab]
    if faltam:
        return 'faltam as colunas: %s' % ', '.join(faltam)
    if not dados:
        # Dia zerado é raro, mas existe: com o cabeçalho certo (inclusive Recurso) o arquivo vale e só não insere nada.
        log.warning('%s: o OFS não tem nenhuma atividade nesse dia (arquivo com o cabeçalho certo) — dia zerado.', os.path.basename(caminho))
        return None
    if dia is not None:
        i = cab.index('Data agendada')
        outros = sorted({para_data(l[i]) for l in dados if i < len(l)} - {dia, None})
        if outros:
            return 'tem atividades de outros dias (%s)' % ', '.join(d.strftime('%d/%m') for d in outros[:5])
    return None


def valor_csv(coluna, v):
    """Converte o texto do CSV no tipo que o consolidado usa (data como data, IDs como número)."""
    v = (v or '').strip()
    if v == '':
        return None
    if coluna == 'Data agendada':
        d = para_data(v)
        return dt.datetime(d.year, d.month, d.day) if d else v
    if coluna in COLUNAS_INTEIRAS_CSV and v.isdigit():
        return int(v)
    return v


class CSVInvalido(RuntimeError):
    pass


def erro_csv_invalido(caminho, problema):
    """Tira o arquivo errado do caminho (renomeia para .invalido, não apaga) e para com uma mensagem clara."""
    destino = caminho + '.invalido'
    try:
        if os.path.exists(destino):
            os.remove(destino)
        os.replace(caminho, destino)
    except Exception:
        destino = caminho
    return CSVInvalido(
        'O arquivo %s do OFS veio errado: %s.\n'
        'Isso acontece quando o OFS abre sem a sua visão/filtros de sempre. Na janela do Chrome do orquestrador, '
        'deixe o OFS com as suas colunas e filtros e rode de novo. (O arquivo errado ficou como %s; nada foi inserido no consolidado.)'
        % (os.path.basename(caminho), problema, os.path.basename(destino)))


# ═══════════════════════════════════════════ 1. OFS ═══════════════════════════════════════════
class OFS:
    def __init__(self, drv, cfg):
        self.drv, self.cfg, self.aba = drv, cfg, None

    def _logado(self):
        try:
            return 'Console de Aloca' in (self.drv.title or '') and bool(self.drv.find_elements('css selector', 'button.toolbar-date-picker-button'))
        except Exception:
            return False

    def _limpar_sessao_ofs(self):
        """Apaga só a sessão do OFS (cookies e dados guardados do etadirect), para o login vir sempre do zero,
        sem a janela "Restaurar". O login do Ativa e da Microsoft continuam como estão."""
        try:
            self.drv.execute_cdp_cmd('Network.enable', {})
            ck = self.drv.execute_cdp_cmd('Network.getAllCookies', {}).get('cookies', [])
            n = 0
            for c in ck:
                if 'etadirect' in (c.get('domain') or ''):
                    self.drv.execute_cdp_cmd('Network.deleteCookies', {'name': c['name'], 'domain': c['domain'], 'path': c.get('path', '/')})
                    n += 1
            origem = self.cfg['url_ofs'].rstrip('/')
            self.drv.execute_cdp_cmd('Storage.clearDataForOrigin', {
                'origin': origem,
                'storageTypes': 'local_storage,session_storage,indexeddb,websql,cache_storage,service_workers'})
            log.info('OFS: sessão antiga apagada (%d cookie(s)) — o login vem do zero.', n)
        except Exception as e:
            log.warning('OFS: não consegui apagar a sessão antiga (%s) — sigo assim mesmo.', str(e)[:120])

    def entrar(self):
        if self.cfg.get('ofs_login_do_zero', True):
            self._limpar_sessao_ofs()
        self.aba = nova_aba(self.drv, self.cfg['url_ofs'])
        for _ in range(15):
            if self._logado():
                log.info('OFS: já estava logado.')
                return
            time.sleep(1)
        esperar_login('OFS', 'Entre no copel.etadirect.com até aparecer o Console de Alocação.', self._logado,
                      recarregar=lambda: self.drv.get(self.cfg['url_ofs']), drv=self.drv)

    def _clicar(self, el):
        self.drv.execute_script('arguments[0].scrollIntoView({block:"center"});', el)
        try:
            el.click()
        except Exception:
            self.drv.execute_script('arguments[0].click();', el)

    def _data_na_tela(self):
        b = self.drv.find_element('css selector', 'button.toolbar-date-picker-button')
        rot = (b.get_attribute('aria-label') or b.text or '').strip()
        m = re.search(r'(\d{1,2})\s+([A-Za-zçÇãÃéÉ]+)\s+(\d{4})', rot)
        if not m:
            raise RuntimeError('Não entendi a data do OFS: %r' % rot)
        nome = m.group(2).lower()
        mes = MESES_OFS.get(nome) or MESES_OFS.get(nome.replace('ç', 'c'))
        if not mes:
            raise RuntimeError('Mês desconhecido na data do OFS: %r' % rot)
        return dt.date(int(m.group(3)), mes, int(m.group(1))), rot

    def _ir_para_dia(self, dia):
        for _ in range(60):
            atual, rot = self._data_na_tela()
            if atual == dia:
                return
            botao = 'Anterior' if atual > dia else 'Próximo'
            self._clicar(self.drv.find_element('css selector', 'button[aria-label="%s"]' % botao))
            for _ in range(30):
                time.sleep(0.3)
                try:
                    if self._data_na_tela()[1] != rot:
                        break
                except Exception:
                    pass
        raise RuntimeError('Não consegui chegar no dia %s no OFS.' % dia)

    def filas_cip(self):
        """24/11: todas as filas da árvore do OFS cujo nome começa com CIP (ex.: CIP, CIP_CAPITAL, CIP_LITORAL e outras
        que aparecerem). Técnico em fila que o orquestrador não baixava (ex.: o Davi até 18/11) ficava fora do consolidado."""
        try:
            self.drv.switch_to.window(self.aba)
            r = self.drv.execute_script(
                "return Array.from(document.querySelectorAll('div.edt-item')).map(function (d) {"
                " var b = d.querySelector('button.edt-label'); return [d.getAttribute('data-id'), b ? b.textContent.trim() : '']; });")
        except Exception as e:
            log.warning('OFS: não consegui ler a árvore de filas (%s).', str(e)[:100])
            return []
        vistos, out = set(), []
        for fid, nome in r or []:
            # só filas (CIP, CIP_CAPITAL, CIP_XXX…) — não os técnicos ("CIP _ DAVI LUZ SERRANO")
            n0 = nome.strip()
            eh_fila = re.fullmatch(r'CIP(?:_[A-Z0-9]+)*', n0, re.I) or re.fullmatch(r'CIP\s*-\s*Polo\s+[^()_]+', n0, re.I)
            if nome and eh_fila and nome not in vistos:
                vistos.add(nome)
                out.append((nome, fid))
        return out

    def _selecionar_fila(self, fila, fila_id):
        els = self.drv.find_elements('css selector', 'div.edt-item[data-id="%s"] button.edt-label' % fila_id)
        if not els:
            els = self.drv.find_elements('xpath', '//button[contains(@class,"edt-label")][normalize-space(.)="%s"]' % fila)
        if not els:
            raise RuntimeError('Não achei a fila %s na árvore do OFS.' % fila)
        self._clicar(els[0])
        for _ in range(40):
            time.sleep(0.25)
            try:
                h = self.drv.find_element('css selector', '.page-header-description').text.strip()
                if h == fila:
                    return
            except Exception:
                pass
        log.warning('OFS: não confirmei a troca de fila para %s (seguindo assim mesmo).', fila)

    # Opções do menu "Ver" do OFS que precisam estar marcadas. Sem "Aplicar hierarquia" a fila vem vazia e sem a coluna Recurso.
    _JS_ABRIR_VER = r'''
        const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
        const txt = e => (e.innerText || e.textContent || '').replace(/\s+/g, ' ').trim();
        const bts = [...document.querySelectorAll('button, [role="button"]')].filter(vis);
        const ver = bts.find(b => txt(b) === 'Ver' || (b.getAttribute('aria-label') || '').trim() === 'Ver')
                 || bts.find(b => /^Ver\b/.test(txt(b)));
        if (!ver) return 'sem_botao';
        ver.click();
        return 'ok';
    '''
    _JS_MARCAR = r'''
        const rotulos = arguments[0];
        const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
        const txt = e => (e.innerText || e.textContent || '').replace(/\s+/g, ' ').trim();
        const marcado = c => c.tagName === 'INPUT' ? c.checked : c.getAttribute('aria-checked') === 'true';
        const achar_caixa = el => {
            let c = null;
            if (el.tagName === 'LABEL' && el.htmlFor) c = document.getElementById(el.htmlFor);
            for (let p = el, i = 0; !c && p && i < 4; p = p.parentElement, i++)
                c = p.querySelector('input[type="checkbox"], [role="checkbox"]');
            return c;
        };
        const res = {};
        for (const r of rotulos) {
            const el = [...document.querySelectorAll('label, span, div')].filter(vis).find(e => txt(e) === r && e.children.length <= 2);
            if (!el) { res[r] = 'nao_achei'; continue; }
            const c = achar_caixa(el);
            if (!c) { res[r] = 'sem_caixa'; continue; }
            if (marcado(c)) { res[r] = 'ja_marcado'; continue; }
            c.click();
            if (!marcado(c)) el.click();
            res[r] = marcado(c) ? 'marquei' : 'nao_marcou';
        }
        const apl = [...document.querySelectorAll('button, [role="button"]')].filter(vis).find(b => txt(b) === 'Aplicar');
        if (apl) apl.click();
        res['_aplicar'] = apl ? 'ok' : 'nao_achei';
        return res;
    '''

    _JS_LER = r'''
        const rotulos = arguments[0];
        const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
        const txt = e => (e.innerText || e.textContent || '').replace(/\s+/g, ' ').trim();
        const res = {};
        for (const r of rotulos) {
            const el = [...document.querySelectorAll('label, span, div')].filter(vis).find(e => txt(e) === r && e.children.length <= 2);
            let c = null;
            if (el && el.tagName === 'LABEL' && el.htmlFor) c = document.getElementById(el.htmlFor);
            for (let p = el, i = 0; !c && p && i < 4; p = p.parentElement, i++) c = p.querySelector('input[type="checkbox"], [role="checkbox"]');
            res[r] = !c ? null : (c.tagName === 'INPUT' ? c.checked : c.getAttribute('aria-checked') === 'true');
        }
        return res;
    '''

    def _fechar_menu(self):
        try:
            from selenium.webdriver.common.keys import Keys
            self.drv.find_element('tag name', 'body').send_keys(Keys.ESCAPE)
        except Exception:
            pass

    def _garantir_visao(self):
        """Abre o menu "Ver" do OFS, verifica cada opção da visão de sempre, marca só as que estiverem desmarcadas e aplica.
        Depois abre o menu de novo e confere. Devolve (tudo_certo, texto_para_o_checklist)."""
        rotulos = self.cfg.get('visao_ofs') or ['Aplicar hierarquia', 'Exibir plantão', 'Exibir ausências', 'Exibir rota do recurso']
        try:
            if self.drv.execute_script(self._JS_ABRIR_VER) != 'ok':
                log.warning('OFS: não achei o botão "Ver" para conferir a visão (sigo e confiro o arquivo depois).')
                return False, 'Não achei o botão "Ver" no OFS'
            time.sleep(1.2)
            res = self.drv.execute_script(self._JS_MARCAR, rotulos) or {}
            mudou = [r for r in rotulos if res.get(r) == 'marquei']
            if mudou:
                log.info('OFS: estavam desmarcadas e eu marquei: %s', ', '.join(mudou))
            time.sleep(2.5 if mudou else 1.0)
            # confere de novo, só lendo
            if self.drv.execute_script(self._JS_ABRIR_VER) != 'ok':
                return False, 'Não consegui reabrir o "Ver" para conferir'
            time.sleep(1.0)
            estado = self.drv.execute_script(self._JS_LER, rotulos) or {}
            self._fechar_menu()
            time.sleep(0.5)
            faltando = [r for r in rotulos if estado.get(r) is not True]
            if faltando:
                log.warning('OFS: visão — continuam sem marcar: %s (estado: %s)', ', '.join(faltando), estado)
                return False, 'Sem marcar: %s' % ', '.join(faltando)
            log.info('OFS: visão conferida — %s marcadas.', ', '.join(rotulos))
            return True, ('Marquei: %s' % ', '.join(mudou)) if mudou else 'As %d opções já estavam marcadas' % len(rotulos)
        except Exception as e:
            log.warning('OFS: erro ao conferir a visão (%s) — sigo e confiro o arquivo depois.', str(e)[:150])
            return False, 'Erro ao conferir: %s' % str(e)[:80]

    def exportar(self, fila, fila_id, dia, pasta):
        self.drv.switch_to.window(self.aba)
        self._selecionar_fila(fila, fila_id)
        self._ir_para_dia(dia)
        time.sleep(1.5)
        ok_visao, msg_visao = self._garantir_visao()
        if not ok_visao:
            raise RuntimeError('OFS: a visão não está certa (%s) — não baixei %s de %s.' % (msg_visao, fila, dia.strftime('%d/%m')))
        time.sleep(1.0)
        antes = set(os.listdir(pasta))
        self._clicar(self.drv.find_element('css selector', 'button[aria-label="Ações"]'))
        time.sleep(0.8)
        itens = [b for b in self.drv.find_elements('xpath', '//button[normalize-space(.)="Exportar"] | //*[@role="menuitem"][normalize-space(.)="Exportar"]') if b.is_displayed()]
        if not itens:
            raise RuntimeError('Não achei "Exportar" no menu Ações do OFS.')
        self._clicar(itens[0])
        alvo = os.path.join(pasta, nome_csv(fila, dia))
        for _ in range(120):
            time.sleep(0.5)
            novos = [n for n in set(os.listdir(pasta)) - antes if n.lower().endswith('.csv')]
            if novos:
                novo = os.path.join(pasta, sorted(novos)[0])
                time.sleep(0.5)
                if os.path.abspath(novo) != os.path.abspath(alvo):
                    if os.path.exists(alvo):
                        os.remove(alvo)
                    os.replace(novo, alvo)
                problema = problema_csv_ofs(alvo, dia)
                if problema:
                    raise erro_csv_invalido(alvo, problema)
                log.info('OFS: baixado %s', os.path.basename(alvo))
                return alvo
        raise RuntimeError('O download do OFS não chegou (%s, %s).' % (fila, dia))


# ═══════════════════════════════════════════ 2. consolidado (Excel) ═══════════════════════════════════════════
def importar_win32com():
    """Importa o pywin32 (controle do Excel). Se faltar, instala neste mesmo Python e tenta de novo."""
    import site
    import subprocess

    def _caminhos():
        bases = set(site.getsitepackages() + [site.getusersitepackages()])
        for b in bases:
            for sub in ('win32', os.path.join('win32', 'lib'), 'Pythonwin'):
                p = os.path.join(b, sub)
                if os.path.isdir(p) and p not in sys.path:
                    sys.path.append(p)
            dll = os.path.join(b, 'pywin32_system32')
            if os.path.isdir(dll):
                try:
                    os.add_dll_directory(dll)
                except Exception:
                    pass
                os.environ['PATH'] = dll + os.pathsep + os.environ.get('PATH', '')

    for tentativa in range(2):
        try:
            import win32com.client  # noqa: F401
            import pythoncom  # noqa: F401
            return
        except ImportError:
            _caminhos()
            try:
                import win32com.client  # noqa: F401
                import pythoncom  # noqa: F401
                return
            except ImportError as e:
                if tentativa:
                    raise RuntimeError('Não consegui carregar o pywin32 (controle do Excel): %s\nNo terminal rode:  py -3 -m pip install --upgrade pywin32' % e)
                log.info('pywin32 não encontrado neste Python (%s). Instalando…', sys.executable)
                r = subprocess.run([sys.executable, '-m', 'pip', 'install', '--upgrade', 'pywin32'], capture_output=True, text=True)
                log.info('pip: %s', (r.stdout + r.stderr)[-1500:])
                import importlib
                importlib.invalidate_caches()
                site.main()


def _arq_modelo_tipos():
    return os.path.join(PASTA_DADOS, 'modelo_formato_consolidado.json')


def _ler_modelo_tipos():
    try:
        with open(_arq_modelo_tipos(), encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def _salvar_modelo_tipos(aba, tipos):
    d = _ler_modelo_tipos()
    d[aba] = tipos
    os.makedirs(PASTA_DADOS, exist_ok=True)
    with open(_arq_modelo_tipos(), 'w', encoding='utf-8') as f:
        json.dump(d, f, ensure_ascii=False)


def fechar_chrome_orfao(perfil, forcar=False):
    """Fecha o Chrome que sobrou de uma rodada anterior usando ESTE perfil do orquestrador (senão o Chrome novo não abre).
    Só mexe no Chrome aberto com --user-data-dir do orquestrador; o seu Chrome normal não é tocado."""
    import subprocess
    nome = os.path.basename(os.path.normpath(perfil))
    trava = os.path.join(perfil, 'SingletonLock')
    if not forcar and not os.path.exists(os.path.join(perfil, 'lockfile')) and not os.path.exists(trava):
        return 0
    cmd = ("$p = Get-CimInstance Win32_Process | Where-Object { ($_.Name -eq 'chrome.exe' -or $_.Name -eq 'chromedriver.exe') -and $_.CommandLine -match '%s(?![\\w])' }; "
           "foreach ($x in $p) { Stop-Process -Id $x.ProcessId -Force -ErrorAction SilentlyContinue }; ($p | Measure-Object).Count") % re.escape(nome).replace("'", "")
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-Command', cmd], capture_output=True, text=True, timeout=40,
                           creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        n = int((r.stdout or '0').strip().splitlines()[-1] or 0)
    except Exception:
        n = 0
    if n:
        log.info('Fechei o Chrome do orquestrador que tinha sobrado de outra rodada (%d processo(s)).', n)
        time.sleep(2)
    return n


def fechar_excel_orfaos():
    """Fecha os Excel ESCONDIDOS que o próprio orquestrador abriu (sobras de rodada que parou no meio).
    24/11: só pega Excel aberto com /automation (é assim que o Python abre). Antes também matava qualquer Excel
    "sem janela" ou com -Embedding — e isso pegava o Excel do Luiz enquanto ele ainda estava carregando
    (ou aberto pelo OneDrive/Outlook), e o Excel passava a pedir "modo de segurança"."""
    import subprocess
    cmd = ("$ids = @(); "
           "$ids += Get-CimInstance Win32_Process | Where-Object { $_.Name -eq 'EXCEL.EXE' -and $_.CommandLine -match '/automation' } | ForEach-Object { $_.ProcessId }; "
           "$ids = $ids | Sort-Object -Unique; "
           "foreach ($i in $ids) { Stop-Process -Id $i -Force -ErrorAction SilentlyContinue }; ($ids | Measure-Object).Count")
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-Command', cmd], capture_output=True, text=True, timeout=40,
                           creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        n = int((r.stdout or '0').strip().splitlines()[-1] or 0)
    except Exception:
        n = 0
    if n:
        log.info('Fechei %d Excel escondido(s) que tinha(m) sobrado de outra rodada.', n)
        time.sleep(2)
    return n


class Consolidado:
    """Abre o Outubro.xlsx (ou o do mês) pelo próprio Excel, para não estragar as tabelas dinâmicas."""
    XL_UP, XL_TOLEFT = -4162, -4159

    def __init__(self, caminho):
        importar_win32com()
        import win32com.client as w
        import pythoncom
        pythoncom.CoInitialize()
        self.caminho = os.path.abspath(caminho)
        self.excel, self.wb, self.ja_aberto = None, None, False
        try:
            app = w.GetActiveObject('Excel.Application')
            for wb in app.Workbooks:
                if os.path.abspath(wb.FullName).lower() == self.caminho.lower():
                    self.excel, self.wb, self.ja_aberto = app, wb, True
                    break
        except Exception:
            pass
        if self.wb is None:
            for tentativa in (1, 2):
                self.excel = w.DispatchEx('Excel.Application')
                self.excel.Visible = False
                self.excel.DisplayAlerts = False
                try:
                    self.wb = self.excel.Workbooks.Open(self.caminho)
                    break
                except Exception:
                    try:
                        self.excel.Quit()
                    except Exception:
                        pass
                    if tentativa == 2 or not fechar_excel_orfaos():
                        raise RuntimeError('Não consegui abrir o %s. Ele está aberto em outro programa? Feche e rode de novo.'
                                           % os.path.basename(self.caminho))
        if self.wb.ReadOnly:
            raise RuntimeError('O %s abriu só para leitura (está aberto em outro lugar?). Feche e rode de novo.' % os.path.basename(self.caminho))

    def _ultima(self, ws):
        lin = ws.Cells(ws.Rows.Count, 1).End(self.XL_UP).Row
        col = ws.Cells(1, ws.Columns.Count).End(self.XL_TOLEFT).Column
        return lin, col

    def cabecalho(self, aba):
        ws = self.wb.Worksheets(aba)
        _, col = self._ultima(ws)
        return [texto(v) for v in ws.Range(ws.Cells(1, 1), ws.Cells(1, col)).Value[0]]

    def registros(self, aba):
        ws = self.wb.Worksheets(aba)
        lin, col = self._ultima(ws)
        cab = chaves_cabecalho(self.cabecalho(aba))
        if lin < 2:
            return []
        vals = ws.Range(ws.Cells(2, 1), ws.Cells(lin, col)).Value
        return [dict(zip(cab, linha)) for linha in vals]

    def dias_presentes(self, aba):
        return {para_data(r.get('Data agendada')) for r in self.registros(aba)} - {None}

    def inserir_csv(self, aba, caminho_csv, dia=None, filtro=None):
        """Lê o CSV do OFS e cola as linhas no fim da aba, coluna por coluna pelo nome do cabeçalho.
        Se o arquivo não for o export de sempre (colunas faltando, vazio, outro dia), para sem inserir nada.
        filtro(dict da linha) → True/False: só entram as linhas aprovadas (24/11: completar o mês sem duplicar)."""
        problema = problema_csv_ofs(caminho_csv, dia)
        if problema:
            raise erro_csv_invalido(caminho_csv, problema)
        cab_csv, dados = ler_csv_ofs(caminho_csv)
        if filtro is not None:
            dados = [l for l in dados if filtro(dict(zip(cab_csv, l)))]
        cab_dest = chaves_cabecalho(self.cabecalho(aba))
        pos = {h: i for i, h in enumerate(cab_csv)}
        faltam = [h for h in cab_dest if h and h not in pos]
        if len(faltam) > 5:
            raise erro_csv_invalido(caminho_csv, '%d colunas do consolidado não existem no arquivo (%s…)' % (len(faltam), ', '.join(faltam[:5])))
        if faltam:
            log.info('Consolidado %s: colunas que não vêm no CSV (ficam vazias): %s', aba, ', '.join(faltam))
        linhas = [tuple(valor_csv(h, l[pos[h]]) if h in pos and pos[h] < len(l) else None for h in cab_dest) for l in dados]
        if not linhas:
            return 0
        ws = self.wb.Worksheets(aba)
        lin, _ = self._ultima(ws)
        ini = lin + 1
        fim = ini + len(linhas) - 1
        n = len(cab_dest)
        # Mantém o formato das linhas que já estão lá (as que você cola à mão):
        #  - data sem hora (número de série do Excel, sem fuso: antes ficava 28/10/2026 03:00)
        #  - onde a linha de cima tem número guardado como texto, o novo também vai como texto
        if lin >= 2:
            modelo = ws.Range(ws.Cells(lin, 1), ws.Cells(lin, n)).Value[0]
        else:  # aba vazia (mês novo): usa os tipos guardados da última inserção desta aba
            tipos = _ler_modelo_tipos().get(aba, {})
            modelo = tuple('' if tipos.get(h) == 'texto' else None for h in cab_dest)
        ajust = []
        for l in linhas:
            nova = []
            for j, v in enumerate(l):
                if isinstance(v, dt.datetime):
                    v = float((v.date() - dt.date(1899, 12, 30)).days)
                elif isinstance(v, int) and isinstance(modelo[j], str):
                    v = "'" + str(v)
                elif isinstance(v, str) and re.fullmatch(r'-?\d+(?:[.,]\d+)?', v) and isinstance(modelo[j], str):
                    v = "'" + v
                nova.append(v)
            ajust.append(tuple(nova))
        ws.Range(ws.Cells(ini, 1), ws.Cells(fim, n)).Value = ajust
        fonte_fmt = lin if lin >= 2 else 2  # aba vazia: a linha 2 ficou só com o formato
        if fim > fonte_fmt or lin >= 2:
            try:
                ws.Range(ws.Cells(fonte_fmt, 1), ws.Cells(fonte_fmt, n)).Copy()
                ws.Range(ws.Cells(ini, 1), ws.Cells(fim, n)).PasteSpecial(Paste=-4122)  # só o formato
                self.excel.CutCopyMode = False
            except Exception as e:
                log.warning('Consolidado %s: não consegui copiar o formato da linha de cima (%s).', aba, str(e)[:100])
        try:
            ult = ws.Range(ws.Cells(fim, 1), ws.Cells(fim, n)).Value[0]
            _salvar_modelo_tipos(aba, {h: ('texto' if isinstance(v, str) and v != '' else 'outro') for h, v in zip(cab_dest, ult) if h})
        except Exception:
            pass
        log.info('Consolidado %s: %d linhas inseridas (linhas %d a %d), no formato da linha de cima.', aba, len(linhas), ini, fim)
        return len(linhas)

    def atualizar_e_salvar(self):
        self.wb.RefreshAll()
        try:
            self.excel.CalculateUntilAsyncQueriesDone()
        except Exception:
            time.sleep(5)
        self.wb.Save()
        log.info('Consolidado salvo e tabelas dinâmicas atualizadas: %s', self.caminho)

    def fechar(self):
        if not self.ja_aberto:
            try:
                self.wb.Close(False)
            finally:
                self.excel.Quit()


class ConsolidadoLeitura:
    """Lê o consolidado SÓ PARA LEITURA direto pelo Python (openpyxl), sem abrir o Excel.
    Usado quando o Excel não consegue abrir a planilha escondido (ex.: depois que o PC reinicia no meio de uma rodada)."""

    def __init__(self, caminho):
        import openpyxl
        self.caminho = os.path.abspath(caminho)
        self.wb = openpyxl.load_workbook(self.caminho, read_only=True, data_only=True)

    @staticmethod
    def _v(x):
        if isinstance(x, bool):
            return x
        if isinstance(x, int):
            return float(x)   # o Excel (COM) devolve número sempre como float
        return x

    def _linhas(self, aba):
        ws = self.wb[aba]
        linhas = [list(r) for r in ws.iter_rows(values_only=True)]
        while linhas and all(v in (None, '') for v in linhas[-1]):
            linhas.pop()
        return linhas

    def cabecalho(self, aba):
        linhas = self._linhas(aba)
        if not linhas:
            return []
        cab = linhas[0]
        while cab and cab[-1] in (None, ''):
            cab = cab[:-1]
        return [texto(v) for v in cab]

    def registros(self, aba):
        linhas = self._linhas(aba)
        if len(linhas) < 2:
            return []
        cab = chaves_cabecalho(self.cabecalho(aba))
        return [dict(zip(cab, [self._v(v) for v in l[:len(cab)]])) for l in linhas[1:]]

    def dias_presentes(self, aba):
        return {para_data(r.get('Data agendada')) for r in self.registros(aba)} - {None}

    def fechar(self):
        try:
            self.wb.close()
        except Exception:
            pass


def abrir_consolidado_para_ler(caminho):
    """Abre o consolidado só para ler: tenta pelo Excel (como sempre) e, se o Excel não conseguir, lê pelo Python."""
    try:
        return Consolidado(caminho)
    except Exception as e:
        log.warning('Excel não abriu o %s (%s). Vou ler a planilha direto pelo Python (só leitura).',
                    os.path.basename(caminho), str(e)[:100])
        return ConsolidadoLeitura(caminho)


def _arq_marca_mes_novo(caminho):
    return os.path.join(PASTA_DADOS, 'mes_novo_%s.json' % os.path.splitext(os.path.basename(caminho))[0])


def consolidado_integro(caminho):
    """True se o .xlsx está inteiro (todas as partes do arquivo conferem). Arquivo salvo pela metade (PC reiniciou
    no meio do salvamento) dá False."""
    import zipfile
    try:
        with zipfile.ZipFile(caminho) as z:
            return z.testzip() is None
    except Exception:
        return False


def _pasta_backup_consolidado():
    return os.path.join(PASTA_CIP_LOCAL, 'backups_consolidado')


# 11/12: tipos de relatório do Atlas (menu do botão Relatórios + limpeza que guarda só o último de cada)
TIPOS_RELATORIO = [
    ('Fazer tudo — relatório completo (inserção + resolução, Excel)', 'completo_', ('.xlsx',)),   # 14/12
    ('K.System — JSON para importar', 'ksystem_', ('.json',)),
    ('Resolução — o que não resolveu (Excel)', 'resolucao_', ('.xlsx',)),
    ('Resolução — JSON', 'resolucao_', ('.json',)),
    ('Ativações resolvidas (Excel)', 'ativacao_', ('.xlsx',)),
    ('Reparos com troca de ONT (Excel)', 'reparos_troca_ont_', ('.xlsx',)),
    ('Inserir atividades — falhas e conferência (Excel)', 'relatorio_', ('.xlsx',)),
    ('Inserir atividades — JSON', 'relatorio_', ('.json',)),
]


def ultimo_relatorio(prefixo, extensoes):
    """Arquivo mais novo da pasta de relatórios com esse prefixo e extensão (ou None)."""
    if not os.path.isdir(PASTA_RELATORIOS):
        return None
    arqs = [os.path.join(PASTA_RELATORIOS, n) for n in os.listdir(PASTA_RELATORIOS)
            if n.startswith(prefixo) and n.lower().endswith(tuple(extensoes)) and not n.startswith('~$')]
    return max(arqs, key=os.path.getmtime) if arqs else None


ARQ_ULTIMA_COMPARACAO = os.path.join(r'C:\CIP', 'dados', 'ultima_comparacao_ativa.json')


def conferir_leitura_ativa(ja_estavam, n_exec, meses):
    """14/12: trava contra duplicar. Em 14/12 o Ativa estava fora do ar, a leitura veio com 0 itens em todos os BMs e o
    Atlas ia lançar as 1.910 atividades de novo. Para a rodada (sem lançar nada) se a leitura vier vazia, ou se cair para
    menos da metade do que já estava no Ativa na rodada anterior do mesmo mês."""
    chave = ','.join(meses)
    try:
        with open(ARQ_ULTIMA_COMPARACAO, encoding='utf-8') as f:
            ant = json.load(f)
    except Exception:
        ant = {}
    if n_exec >= 30 and ja_estavam == 0:
        raise RuntimeError('A leitura do Ativa veio VAZIA (0 itens nos boletins de %s) — o Ativa provavelmente está fora do ar. '
                           'Não lancei nada, para não duplicar. Tente de novo daqui a pouco.' % chave)
    if ant.get('meses') == chave and ant.get('ja_estavam', 0) >= 50 and ja_estavam < ant['ja_estavam'] * 0.5:
        raise RuntimeError('A leitura do Ativa veio muito menor que a anterior (%d já lançadas agora, %d na rodada de %s) — '
                           'o Ativa pode estar com problema. Não lancei nada, para não duplicar. Tente de novo daqui a pouco.'
                           % (ja_estavam, ant['ja_estavam'], ant.get('quando', '?')))
    try:
        os.makedirs(os.path.dirname(ARQ_ULTIMA_COMPARACAO), exist_ok=True)
        with open(ARQ_ULTIMA_COMPARACAO, 'w', encoding='utf-8') as f:
            json.dump({'meses': chave, 'ja_estavam': ja_estavam, 'quando': dt.datetime.now().strftime('%d/%m %H:%M')}, f)
    except Exception as e:
        log.warning('Não consegui guardar a última comparação com o Ativa (%s).', e)


def juntar_relatorios(partes, destino):
    """14/12 (Luiz): junta os relatórios do "Fazer tudo" num Excel só, uma aba por aba de cada relatório.
    partes: [(prefixo da aba, caminho .xlsx)]. Copia valores, formatos, larguras e mesclagens. -> destino ou None."""
    import openpyxl
    from copy import copy
    novo = openpyxl.Workbook()
    novo.remove(novo.active)
    usados = set()
    for pref, arq in partes:
        if not arq or not os.path.isfile(arq) or not arq.lower().endswith('.xlsx'):
            continue
        wb = openpyxl.load_workbook(arq)
        for ws in wb.worksheets:
            nome = ('%s - %s' % (pref, ws.title))[:31]
            k = 2
            while nome in usados:
                nome = ('%s - %s' % (pref, ws.title))[:28] + ' %d' % k
                k += 1
            usados.add(nome)
            dst = novo.create_sheet(nome)
            for row in ws.iter_rows():
                for c in row:
                    d = dst.cell(row=c.row, column=c.column, value=c.value)
                    if c.has_style:
                        d.font, d.fill, d.border = copy(c.font), copy(c.fill), copy(c.border)
                        d.alignment, d.number_format = copy(c.alignment), c.number_format
            for col, dim in ws.column_dimensions.items():
                dst.column_dimensions[col].width = dim.width
            for rng in ws.merged_cells.ranges:
                dst.merge_cells(str(rng))
            dst.freeze_panes = ws.freeze_panes
            if ws.auto_filter and ws.auto_filter.ref:
                dst.auto_filter.ref = ws.auto_filter.ref
    if not novo.worksheets:
        return None
    novo.save(destino)
    return destino


def limpar_relatorios():
    """Guarda só a ÚLTIMA rodada de cada tipo (o .xlsx e o .json da mesma rodada ficam juntos); apaga o resto. -> nº apagados"""
    if not os.path.isdir(PASTA_RELATORIOS):
        return 0
    n = 0
    for pref in sorted({t[1] for t in TIPOS_RELATORIO}):
        grupos = {}
        for nome in os.listdir(PASTA_RELATORIOS):
            if nome.startswith(pref) and nome.lower().endswith(('.xlsx', '.json')) and not nome.startswith('~$'):
                p = os.path.join(PASTA_RELATORIOS, nome)
                grupos.setdefault(os.path.splitext(nome)[0], []).append(p)
        if len(grupos) <= 1:
            continue
        mais_novo = max(grupos, key=lambda k: max(os.path.getmtime(x) for x in grupos[k]))
        for stem, arqs in grupos.items():
            if stem == mais_novo:
                continue
            for p in arqs:
                try:
                    os.remove(p)
                    n += 1
                except Exception:
                    pass
    if n:
        log.info('Relatórios: %d arquivo(s) antigo(s) apagado(s) — fica só o último de cada tipo', n)
    return n


def arrumar_pastas_antigas():
    """Uma vez: tira de dentro do OneDrive (pasta sistema) os logs, backups e perfis do Chrome e apaga o que é velho."""
    import shutil
    os.makedirs(PASTA_CIP_LOCAL, exist_ok=True)
    feito = []
    # logs e telas salvas: os dos últimos 15 dias vão para C:\CIP\logs, o resto é apagado
    velha = os.path.join(AQUI, 'orquestrador_logs')
    if os.path.isdir(velha):
        os.makedirs(PASTA_LOGS, exist_ok=True)
        for n in os.listdir(velha):
            p = os.path.join(velha, n)
            try:
                if time.time() - os.path.getmtime(p) > 15 * 86400 or n.startswith('ofs_pesquisa_'):
                    os.remove(p)
                else:
                    shutil.move(p, os.path.join(PASTA_LOGS, n))
            except Exception:
                pass
        try:
            os.rmdir(velha)
            feito.append('logs')
        except Exception:
            pass
    # backups do consolidado: só os 5 mais novos vão para C:\CIP\backups_consolidado
    velha = os.path.join(AQUI, 'backups_consolidado')
    if os.path.isdir(velha):
        nova = _pasta_backup_consolidado()
        os.makedirs(nova, exist_ok=True)
        arqs = sorted((os.path.join(velha, n) for n in os.listdir(velha)), key=os.path.getmtime, reverse=True)
        for i, p in enumerate(arqs):
            try:
                if i < 5:
                    shutil.move(p, os.path.join(nova, os.path.basename(p)))
                else:
                    os.remove(p)
            except Exception:
                pass
        try:
            os.rmdir(velha)
            feito.append('backups')
        except Exception:
            pass
    # 11/12 (pedido do Luiz): na pasta de relatórios fica só o ÚLTIMO de cada tipo (Excel e JSON da mesma rodada juntos)
    if os.path.isdir(PASTA_RELATORIOS):
        n_rel = limpar_relatorios()
        pasta_leit = os.path.join(PASTA_RELATORIOS, 'leituras_crm')
        if os.path.isdir(pasta_leit):
            for p in sorted((os.path.join(pasta_leit, n) for n in os.listdir(pasta_leit)), key=os.path.getmtime, reverse=True)[3:]:
                try:
                    os.remove(p)
                    n_rel += 1
                except Exception:
                    pass
        if n_rel:
            feito.append('%d relatório(s) antigo(s)' % n_rel)
    # perfis do Chrome (o principal, os 9 das janelas e os "estragados"): apaga — os novos nascem em C:\CIP
    import stat

    def _forcar(func, caminho, _info):
        try:
            os.chmod(caminho, stat.S_IWRITE)   # arquivo somente leitura (o Windows não deixava apagar)
            func(caminho)
        except Exception:
            pass
    for n in os.listdir(AQUI):
        if n.startswith('perfil_chrome_orquestrador') and os.path.isdir(os.path.join(AQUI, n)):
            shutil.rmtree(os.path.join(AQUI, n), onerror=_forcar)
            if not os.path.exists(os.path.join(AQUI, n)):
                feito.append(n)
    # logs da automação da CIP (V3-Automação\dir_automacao_v7\logs) com mais de 15 dias — autorizado pelo Luiz em 19/11.
    # Só apaga arquivos .log antigos; o código e o histórico da CIP não são tocados.
    pasta_logs_cip = os.path.join(PASTA_CIP, 'dir_automacao_v7', 'logs')
    if os.path.isdir(pasta_logs_cip):
        n_apag = 0
        for n in os.listdir(pasta_logs_cip):
            p = os.path.join(pasta_logs_cip, n)
            try:
                if n.lower().endswith('.log') and time.time() - os.path.getmtime(p) > 15 * 86400:
                    os.remove(p)
                    n_apag += 1
            except Exception:
                pass
        if n_apag:
            feito.append('%d logs velhos da CIP' % n_apag)
    return feito


def backup_consolidado(caminho, manter=5):
    """Guarda uma cópia do consolidado BOM em sistema\\backups_consolidado (fica só as 'manter' mais novas de cada mês)."""
    pasta = _pasta_backup_consolidado()
    os.makedirs(pasta, exist_ok=True)
    base = os.path.splitext(os.path.basename(caminho))[0]
    destino = os.path.join(pasta, '%s_%s.xlsx' % (base, dt.datetime.now().strftime('%Y%m%d_%H%M%S')))
    shutil.copy2(caminho, destino)
    antigos = sorted(glob.glob(os.path.join(pasta, '%s_*.xlsx' % base)), key=os.path.getmtime, reverse=True)
    for a in antigos[manter:]:
        try:
            os.remove(a)
        except Exception:
            pass
    return destino


def garantir_consolidado(cfg, dia):
    """Antes de mexer no consolidado do mês: se o arquivo estiver corrompido, tira ele do caminho
    (Mes_corrompido_<data>.xlsx) e põe no lugar o último backup bom. Sem backup, deixa sem arquivo para o
    criar_mes_novo recriar a partir do mês anterior (e os dias entram de novo do OFS). Se estiver bom, guarda um backup."""
    arq = arquivo_consolidado(cfg, dia)
    if not os.path.isfile(arq):
        return
    if consolidado_integro(arq):
        if not os.path.exists(_arq_marca_mes_novo(arq)):   # não guarda backup do arquivo novo que ainda tem o mês anterior
            try:
                backup_consolidado(arq)
            except Exception as e:
                log.warning('Não consegui guardar o backup do %s (%s).', os.path.basename(arq), str(e)[:100])
        return
    fechar_excel_orfaos()
    ruim = '%s_corrompido_%s.xlsx' % (os.path.splitext(arq)[0], dt.datetime.now().strftime('%Y%m%d_%H%M%S'))
    os.rename(arq, ruim)
    log.warning('O %s estava CORROMPIDO (provavelmente o PC reiniciou no meio do salvamento). Guardei como %s.',
                os.path.basename(arq), os.path.basename(ruim))
    base = os.path.splitext(os.path.basename(arq))[0]
    bons = [b for b in sorted(glob.glob(os.path.join(_pasta_backup_consolidado(), '%s_*.xlsx' % base)), key=os.path.getmtime, reverse=True)
            if consolidado_integro(b)]
    if bons:
        shutil.copy2(bons[0], arq)
        log.warning('Restaurei o último backup bom (%s). Os dias que faltarem entram de novo do OFS.', os.path.basename(bons[0]))
    else:
        marca = _arq_marca_mes_novo(arq)
        if os.path.exists(marca):
            os.remove(marca)
        log.warning('Não tinha backup do %s: vou recriar o mês a partir do mês anterior e inserir os dias de novo.', os.path.basename(arq))


def criar_mes_novo(cfg, dia):
    """Primeiro dia de um mês novo: copia o arquivo do mês anterior (com as tabelas dinâmicas, filtros e formatos)
    e anota quantas linhas do mês anterior cada aba CONSOLIDADO tem. Essas linhas só são apagadas DEPOIS que os
    dias do mês novo entram embaixo (limpar_mes_anterior): assim a aba nunca fica vazia, a linha nova copia o formato
    da de cima e as tabelas dinâmicas não perdem os filtros de Status/Tarefa."""
    novo = arquivo_consolidado(cfg, dia)
    ant = arquivo_consolidado(cfg, dt.date(dia.year, dia.month, 1) - dt.timedelta(days=1))
    if os.path.exists(novo):
        return
    if not os.path.exists(ant):
        # 14/12 (Luiz): PC novo, sem consolidado nenhum — usa o esqueleto (abas, tabelas dinâmicas e formato,
        # sem dados) que vem junto com o Atlas. Os dias do mês entram do OFS na conferência do mês inteiro.
        modelo = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'consolidado_modelo.xlsx')
        if not os.path.exists(modelo):
            return
        os.makedirs(os.path.dirname(novo), exist_ok=True)
        log.info('Sem o consolidado de %s e do mês anterior: criando o %s a partir do esqueleto do Atlas.',
                 MESES[dia.month - 1], os.path.basename(novo))
        ant = modelo
    shutil.copy2(ant, novo)
    c = Consolidado(novo)
    marca = {}
    try:
        for p in cfg['polos'].values():
            ws = c.wb.Worksheets(p['aba_consolidado'])
            lin, _ = c._ultima(ws)
            marca[p['aba_consolidado']] = lin
    finally:
        c.fechar()
    os.makedirs(PASTA_DADOS, exist_ok=True)
    with open(_arq_marca_mes_novo(novo), 'w', encoding='utf-8') as f:
        json.dump(marca, f)
    log.info('Criado o consolidado do mês novo: %s (copiado de %s; as linhas do mês anterior saem depois que os dias novos entrarem).',
             os.path.basename(novo), os.path.basename(ant))


def limpar_mes_anterior(cfg, c):
    """Se o arquivo é de um mês novo recém-criado, apaga as linhas do mês anterior que vieram na cópia."""
    marca_arq = _arq_marca_mes_novo(c.caminho)
    if not os.path.exists(marca_arq):
        return
    with open(marca_arq, encoding='utf-8') as f:
        marca = json.load(f)
    for aba, lin_ant in marca.items():
        if lin_ant < 2:
            continue
        ws = c.wb.Worksheets(aba)
        lin, _ = c._ultima(ws)
        if lin > lin_ant:   # já tem dia novo embaixo: tira as linhas antigas inteiras
            ws.Range(ws.Rows(2), ws.Rows(lin_ant)).Delete()
        else:               # ainda sem dia novo nesta aba: deixa a linha 2 só com o formato
            if lin_ant >= 3:
                ws.Range(ws.Rows(3), ws.Rows(lin_ant)).Delete()
            ws.Rows(2).ClearContents()
        log.info('Consolidado %s: %d linha(s) do mês anterior retiradas do arquivo novo.', aba, lin_ant - 1)
    os.remove(marca_arq)


CIDADES_POLO_PADRAO = {
    # A cidade manda no polo: técnico da fila de Curitiba que atende no Litoral (ou o contrário) vai para a aba certa.
    'LITORAL': ['MATINHOS', 'PARANAGUA', 'PONTAL DO PARANA', 'ANTONINA', 'GUARATUBA', 'MORRETES', 'GUARAQUECABA'],
    'CURITIBA': ['CURITIBA', 'ARAUCARIA', 'FAZENDA RIO GRANDE', 'LAPA', 'SAO JOSE DOS PINHAIS', 'COLOMBO', 'PINHAIS',
                 'ALMIRANTE TAMANDARE', 'CAMPO LARGO', 'CAMPINA GRANDE DO SUL', 'QUATRO BARRAS', 'PIRAQUARA', 'CONTENDA',
                 'BALSA NOVA', 'MANDIRITUBA', 'RIO NEGRO', 'QUITANDINHA', 'AGUDOS DO SUL', 'TIJUCAS DO SUL', 'ADRIANOPOLIS',
                 'BOCAIUVA DO SUL', 'CERRO AZUL', 'COLOMBO', 'RIO BRANCO DO SUL', 'ITAPERUCU', 'CAMPO MAGRO', 'DOUTOR ULYSSES',
                 'TUNAS DO PARANA', 'CAMPO DO TENENTE', 'PIEN',
                 'MARINGA'],   # 24/11: Maringá é do polo CTA, mas vai no BM de contingência (ver CIDADES_CONTINGENCIA)
}
# 24/11: cidades atendidas fora da área normal — vão para o BM de "Contingência" do polo (um BM só para todos os tipos).
# A automação da CIP não sabe escolher esse BM, então elas vão sempre pelo lançador direto.
CIDADES_CONTINGENCIA_PADRAO = ['MARINGA']
ARQ_CIDADES_CONT = r'C:\CIP\dados\cidades_contingencia.json'


def cidades_contingencia(cfg):
    """Maringá + as do config + as que apareceram na fila 'CIP - Polo Maringá' (guardadas em C:\\CIP\\dados)."""
    out = set(_sem_acento(c) for c in (cfg.get('cidades_contingencia') or CIDADES_CONTINGENCIA_PADRAO))
    try:
        with open(ARQ_CIDADES_CONT, encoding='utf-8') as f:
            out |= set(json.load(f))
    except Exception:
        pass
    return sorted(out)


def salvar_cidades_contingencia(cids):
    try:
        os.makedirs(os.path.dirname(ARQ_CIDADES_CONT), exist_ok=True)
        with open(ARQ_CIDADES_CONT, 'w', encoding='utf-8') as f:
            json.dump(sorted(cids), f, ensure_ascii=False)
    except Exception as e:   # 11/12: registra no log
        log.warning('Não consegui gravar as cidades da contingência (%s).', str(e)[:120])


def _sem_acento(s):
    import unicodedata
    return ''.join(c for c in unicodedata.normalize('NFD', str(s or '')) if unicodedata.category(c) != 'Mn').strip().upper()


def mapa_cidade_aba(cfg):
    """{CIDADE sem acento: aba do consolidado}. Config "cidades_polo" ({polo: [cidades]}) soma/troca o padrão."""
    cid = dict(CIDADES_POLO_PADRAO)
    cid.update(cfg.get('cidades_polo') or {})
    out = {}
    for polo, lista in cid.items():
        if polo in cfg['polos']:
            for c in lista:
                out[_sem_acento(c)] = cfg['polos'][polo]['aba_consolidado']
    # cidades de contingência (Maringá e região) moram na aba do polo de contingência (CTA)
    pc = cfg['polos'].get(cfg.get('polo_contingencia') or 'CURITIBA')
    if pc:
        try:
            with open(ARQ_CIDADES_CONT, encoding='utf-8') as f:
                for c in json.load(f):
                    out.setdefault(_sem_acento(c), pc['aba_consolidado'])
        except Exception:
            pass
    return out


def completar_mes_com_filas(cfg, ofs, c, dias, filas, checar_parada=lambda: None):
    """24/11: baixa do OFS cada dia/fila pedido e coloca no consolidado SÓ as atividades que ainda não estão lá
    (pelo ID Atividade, olhando as 3 abas). A aba vem da cidade; se a cidade não estiver no mapa, vai para a aba
    do polo da fila (filas do config). Fila extra com cidade desconhecida: não entra e fica no log para conferir.
    Devolve (inseridas, sem_polo)."""
    mapa = mapa_cidade_aba(cfg)
    aba_da_fila = {p['fila_ofs']: p['aba_consolidado'] for p in cfg['polos'].values()}
    for x in cfg.get('filas_ofs_extras') or []:
        if len(x) >= 3:
            aba_da_fila[x[0]] = x[2]
    filas_cont = set(cfg.get('filas_contingencia') or ['CIP - Polo Maringá'])
    cid_cont = set(cidades_contingencia(cfg))
    abas = [p['aba_consolidado'] for p in cfg['polos'].values()]
    ids = set()
    for a in abas:
        ids |= {texto(r.get('ID Atividade')).replace('.0', '') for r in c.registros(a)}
    ids.discard('')
    inseridas, sem_polo = 0, []
    for d in dias:
        for fila, fid in filas:
            checar_parada()
            try:
                csvp = ofs.exportar(fila, fid, d, cfg['pasta_csv'])
            except Exception as e:
                log.warning('Completar consolidado: não baixei %s de %s (%s).', fila, d.strftime('%d/%m'), str(e)[:120])
                continue
            cab, dados = ler_csv_ofs(csvp)
            novas = [dict(zip(cab, l)) for l in dados]
            novas = [r for r in novas if texto(r.get('ID Atividade')).replace('.0', '') not in ids]
            if not novas:
                continue
            destino = {}
            for r in novas:
                cid = _sem_acento(r.get('Cidade'))
                if fila in filas_cont and cid and cid not in mapa and cid not in cid_cont:
                    cid_cont.add(cid)   # cidade do polo de contingência (ex.: Sarandi) → BM de contingência do CTA
                    salvar_cidades_contingencia(cid_cont)
                    log.info('Contingência: cidade %s (fila %s) passa a ir para o BM de contingência.', cid, fila)
                aba = mapa.get(cid) or aba_da_fila.get(fila)
                if not aba:
                    sem_polo.append('%s %s %s (%s)' % (d.strftime('%d/%m'), fila, texto(r.get('ID Atividade')), texto(r.get('Cidade'))))
                    continue
                destino.setdefault(aba, set()).add(texto(r.get('ID Atividade')).replace('.0', ''))
            for aba, idset in destino.items():
                n = c.inserir_csv(aba, csvp, d, filtro=lambda r, idset=idset: texto(r.get('ID Atividade')).replace('.0', '') in idset)
                if n:
                    log.info('Completar consolidado: %d atividade(s) de %s %s entraram em %s.', n, fila, d.strftime('%d/%m'), aba)
                inseridas += n
                ids |= idset
    if sem_polo:
        log.warning('Completar consolidado: %d atividade(s) de fila extra sem polo pela cidade (não entraram): %s',
                    len(sem_polo), '; '.join(sem_polo[:30]))
    return inseridas, sem_polo


def realocar_por_cidade(cfg, c):
    """Passa para a aba certa as linhas cuja cidade é de outro polo (ex.: técnico da fila CIP_CAPITAL atendendo em Matinhos
    vai para CONSOLIDADO LITORAL). Só move a linha se a aba de destino já tiver o próprio arquivo daquele dia (senão o
    orquestrador acharia que o dia já entrou lá e não baixaria o dia do polo). Devolve quantas linhas mudaram de aba."""
    mapa = mapa_cidade_aba(cfg)
    abas = [p['aba_consolidado'] for p in cfg['polos'].values()]
    dias = {a: c.dias_presentes(a) for a in abas}
    total = 0
    for aba in abas:
        ws = c.wb.Worksheets(aba)
        lin, _ = c._ultima(ws)
        if lin < 2:
            continue
        cab = chaves_cabecalho(c.cabecalho(aba))
        if 'Cidade' not in cab:
            continue
        ic, idd = cab.index('Cidade'), cab.index('Data agendada') if 'Data agendada' in cab else None
        vals = ws.Range(ws.Cells(2, 1), ws.Cells(lin, len(cab))).Value
        mover = {}
        for i, row in enumerate(vals):
            dest = mapa.get(_sem_acento(row[ic]))
            if not dest or dest == aba:
                continue
            dia = para_data(row[idd]) if idd is not None else None
            if dia not in dias.get(dest, set()):
                continue
            mover.setdefault(dest, []).append((i + 2, row))
        if not mover:
            continue
        for dest, itens in mover.items():
            wd = c.wb.Worksheets(dest)
            cab_d = chaves_cabecalho(c.cabecalho(dest))
            pos = {h: j for j, h in enumerate(cab)}
            novas = [tuple(row[pos[h]] if h in pos else None for h in cab_d) for _, row in itens]
            ld, _ = c._ultima(wd)
            ini, fim = ld + 1, ld + len(novas)
            wd.Range(wd.Cells(ini, 1), wd.Cells(fim, len(cab_d))).Value = novas
            try:
                wd.Range(wd.Cells(ld, 1), wd.Cells(ld, len(cab_d))).Copy()
                wd.Range(wd.Cells(ini, 1), wd.Cells(fim, len(cab_d))).PasteSpecial(Paste=-4122)
                c.excel.CutCopyMode = False
            except Exception:
                pass
            cidades = sorted({texto(r[ic]) for _, r in itens})
            log.info('Consolidado: %d linha(s) de %s passadas para %s pela cidade (%s).', len(novas), aba, dest, ', '.join(cidades))
            total += len(novas)
        for r in sorted((r for itens in mover.values() for r, _ in itens), reverse=True):
            ws.Rows(r).Delete()
    return total


INTEGRADORES_PADRAO = ['BDX-ELEVIE']   # 14/12 (Luiz): só a ELEVIE — a BDX-CIP ficou só com baixa de material (16619), não é lida


def integrador_lancamento(cfg, mes_ref):
    """Empreiteira em que a automação da CIP lança: até 10/2026 BDX-CIP; de 11/2026 em diante BDX-ELEVIE (troca de razão social).
    Dá para forçar no config: "integrador_lancamento": "BDX-ELEVIE"."""
    if cfg.get('integrador_lancamento'):
        return cfg['integrador_lancamento']
    try:
        mm, aa = str(mes_ref).split('/')
        return 'BDX-ELEVIE' if int(aa) * 100 + int(mm) >= 202611 else 'BDX-CIP'
    except Exception:
        return 'BDX-ELEVIE'


def integradores(cfg):
    """Lista dos códigos de integrador do Ativa a ler (o do config + os padrões, sem repetir)."""
    v = cfg.get('integrador_ativa') or []
    lst = [v] if isinstance(v, str) else list(v)
    for x in list(cfg.get('integradores_ativa') or []) + INTEGRADORES_PADRAO:
        if x not in lst:
            lst.append(x)
    return [x for x in lst if x]


# ═══════════════════════════════════════════ 4. Ativa (somente leitura) ═══════════════════════════════════════════
JS_LER_BOLETINS = r"""
var meses = arguments[0], ints = [].concat(arguments[1]), lotes = arguments[2], done = arguments[arguments.length - 1];
(async function () {
  try {
    var dp = async function (u) { var t = await fetch(u, {credentials: 'include'}).then(function (r) { return r.text(); }); return new DOMParser().parseFromString(t, 'text/html'); };
    var cel = function (c) { return Array.from(c).map(function (x) { return x.textContent.trim().replace(/\s+/g, ' '); }); };
    var eh = function (x) { return ints.indexOf(x) >= 0; };
    var bol = {};
    var d = await dp('/contratos/rel_fechamentos.php?opcao=ABERTOS');
    if (/Usuario_expirado|login\.microsoftonline/i.test(location.href) || !d.querySelector('table')) { done({erro: 'login'}); return; }
    Array.from(d.querySelectorAll('tr')).forEach(function (t) { var c = cel(t.cells); if (c.length > 7 && eh(c[2]) && lotes.indexOf(c[3]) >= 0 && meses.indexOf(c[5]) >= 0) bol[c[0]] = {num: c[0], lote: c[3], mes: c[5], desc: c[6], aberto: true}; });
    for (var k = 0; k < ints.length; k++) {
      for (var j = 0; j < lotes.length; j++) {
        var g = await dp('/contratos/boletim_escolher_contrato.php?polo=' + lotes[j] + '&integrador=' + encodeURIComponent(ints[k]) + '&contrato=%25');
        Array.from(g.querySelectorAll('tr')).forEach(function (t) { var c = cel(t.cells); if (c.length >= 9 && /^\d+$/.test(c[0]) && eh(c[3]) && meses.indexOf(c[6]) >= 0 && !bol[c[0]]) bol[c[0]] = {num: c[0], lote: c[2] || lotes[j], mes: c[6], desc: c[7], aberto: null}; });
      }
      for (var i = 0; i < lotes.length; i++) {
        var f = await dp('/contratos/boletins_fechados.php?polo=' + lotes[i] + '&integrador=' + encodeURIComponent(ints[k]) + '&contrato=%25');
        Array.from(f.querySelectorAll('tr')).forEach(function (t) { var c = cel(t.cells); if (c.length > 7 && meses.indexOf(c[6]) >= 0 && !bol[c[0]]) bol[c[0]] = {num: c[0], lote: lotes[i], mes: c[6], desc: c[7], aberto: false}; });
      }
    }
    done({boletins: Object.keys(bol).map(function (k) { return bol[k]; })});
  } catch (e) { done({erro: String(e)}); }
})();
"""

JS_LER_CSV = r"""
var num = arguments[0], done = arguments[arguments.length - 1];
fetch('/contratos/boletim_itens.csv.php?num_boletim=' + num + '&filtro=TD&ordem=padrao&erros=0&completo&tipo=TD', {credentials: 'include'})
  .then(function (r) { return r.text(); }).then(function (t) { done({csv: t}); }).catch(function (e) { done({erro: String(e)}); });
"""

_RE_IDS_CSV = re.compile(r'GOS-\d{8}-\d+|AT\d+C\d+|INT-\d+|\b\d{6,10}\b', re.I)


def chaves_do_csv_boletim(texto_csv):
    """Do CSV completo do boletim, tira os números que identificam a atividade (contrato, GOS, AT…C…, INT-…)."""
    import csv
    from io import StringIO
    txt = texto_csv.lstrip('\ufeff')
    try:
        dial = csv.Sniffer().sniff(txt[:5000], delimiters=';,\t')
    except Exception:
        class dial(csv.excel):
            delimiter = ';'
    linhas = list(csv.reader(StringIO(txt), dial))
    out = []
    for l in linhas[1:]:
        ks = {chave_ativa(t) for c in l for t in _RE_IDS_CSV.findall(c or '')} - {''}
        if ks:
            out.append(ks)
    return linhas[:1], out


JS_LER_ITENS = r"""
var num = arguments[0], done = arguments[arguments.length - 1];
(async function () {
  try {
    var out = [];
    for (var p = 0; p < 400; p++) {
      var t = await fetch('/contratos/boletim_itens.php?num_boletim=' + num + '&page=' + p, {credentials: 'include'}).then(function (r) { return r.text(); });
      var d = new DOMParser().parseFromString(t, 'text/html');
      var rs = Array.from(d.querySelectorAll('tr')).slice(1).filter(function (r) { return r.cells.length > 4; });
      if (!rs.length) break;
      rs.forEach(function (r) {
        var c0 = r.cells[0].textContent.replace(/\s+/g, ' ').trim();
        var linha = Array.from(r.cells).map(function (c) { return c.textContent.replace(/\s+/g, ' ').trim(); });
        out.push([c0.split(' ')[0], r.cells[1].textContent.trim(), r.cells[2].textContent.trim(), c0, linha]);
      });
      if (rs.length < 50) break;
    }
    done({itens: out});
  } catch (e) { done({erro: String(e)}); }
})();
"""


class Ativa:
    def __init__(self, drv, cfg):
        self.drv, self.cfg, self.aba = drv, cfg, None
        self.nome = 'Ativa'
        self.limite_login = 20

    def _logado(self):
        try:
            u = self.drv.current_url
            if 'microsoftonline' in u or 'erro=' in u:
                return False
            return bool(self.drv.find_elements('id', 'navbarDropdownMenuLink')) or 'AtivaContratos' in self.drv.page_source[:20000]
        except Exception:
            return False

    def abrir(self):
        """Só abre a página do Ativa nesta janela, sem esperar o login."""
        if self.aba is None:
            self.aba = nova_aba(self.drv, self.cfg['url_ativa'] + 'contratos/index.php')
        else:
            self.drv.switch_to.window(self.aba)
            self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php')

    def recarregar(self):
        self.drv.switch_to.window(self.aba)
        self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php')

    def aba_viva(self):
        """14/12: a aba do Ativa às vezes morre depois da leitura pesada dos BMs ("web view not found")."""
        try:
            self.drv.switch_to.window(self.aba)
            self.drv.execute_script('return 1')
            return True
        except Exception:
            return False

    def reabrir_aba(self):
        """14/12: abre uma aba nova do Ativa no mesmo Chrome (o login continua valendo) no lugar da que morreu."""
        hs = self.drv.window_handles
        if hs:
            self.drv.switch_to.window(hs[0])
        self.drv.switch_to.new_window('tab')
        self.aba = self.drv.current_window_handle
        self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php')
        time.sleep(2)

    def _sessao_viva(self):
        """14/12 (Luiz): se o Atlas acabou de ler o Ativa, a sessão está boa — confere com uma chamada leve, sem recarregar a
        página nem mostrar "conferindo o login". -> True se a sessão responde normal."""
        try:
            self.drv.switch_to.window(self.aba)
            if 'contratos' not in (self.drv.current_url or ''):
                return False
            self.drv.set_script_timeout(40)   # volta para 900 no finally (a leitura dos BMs precisa de tempo)
            r = self.drv.execute_async_script(
                "var done=arguments[arguments.length-1];"
                "fetch('/contratos/index.php',{credentials:'include'}).then(function(x){return x.text().then(function(t){"
                "done({ok:x.ok, url:x.url, t:t.slice(0,4000)});});}).catch(function(e){done({ok:false,t:String(e)});});")
            t = (r or {}).get('t') or ''
            if not (r or {}).get('ok') or 'microsoftonline' in str(r.get('url', '')):
                return False
            if 'Could not connect' in t or 'mysqli_connect' in t or 'Usuario_expirado' in t or 'login.microsoftonline' in t:
                return False
            return True
        except Exception:
            return False
        finally:
            try:
                self.drv.set_script_timeout(900)
            except Exception:
                pass

    def entrar(self):
        if self.aba is not None and self._sessao_viva():   # 14/12: já logado — não recarrega nem "confere o login" de novo
            return
        if self.aba is None:
            self.aba = nova_aba(self.drv, self.cfg['url_ativa'] + 'contratos/index.php')
        else:
            self.drv.switch_to.window(self.aba)
            self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php')
        for tentativa in range(10):   # 14/12: página de erro do servidor do Ativa não é "deslogado"
            for _ in range(15):
                if self._logado():
                    log.info('Ativa: já estava logado.')
                    self._avisar_sessao()
                    return
                if self._fora_do_ar():
                    break
                time.sleep(1)
            if not self._fora_do_ar():
                break
            log.warning('⚠ Ativa FORA DO AR (erro no servidor deles: "Could not connect") — tento de novo em 1 minuto (%d de 10).', tentativa + 1)
            for _ in range(60):
                checar_parada()
                time.sleep(1)
            self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php')
        try:  # traz a janela para a frente, para a pessoa ver onde logar
            self.drv.minimize_window()
            self.drv.maximize_window()
        except Exception:
            pass
        esperar_login(self.nome, 'Faça o login da Microsoft (Ligga) NESSA janela do Chrome até aparecer o menu do AtivaContratos. Dica: marque "Manter conectado".',
                      self._logado, recarregar=lambda: self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php'), limite_min=self.limite_login,
                      drv=self.drv)
        self._avisar_sessao()

    def _fora_do_ar(self):
        """14/12: o servidor do Ativa devolve "mysqli_connect() ... Could not connect" quando o banco deles cai."""
        try:
            src = self.drv.page_source[:5000]
            return 'Could not connect' in src or 'mysqli_connect' in src
        except Exception:
            return False

    def _avisar_sessao(self):
        """11/12: o Ativa só aceita 1 login por usuário — avisa para ninguém entrar no Ativa em outra janela enquanto o Atlas usa."""
        log.warning('⚠ O Atlas está usando o Ativa agora — NÃO entre no Ativa em outra janela/PC até terminar (derruba a sessão do Atlas).')

    def ler(self, meses):
        """Devolve {chave: [(boletim, lote, status, desc)]} de todos os boletins da CIP dos meses pedidos (abertos e fechados)."""
        self.drv.switch_to.window(self.aba)
        lotes = sorted({p['lote_ativa'] for p in self.cfg['polos'].values()})
        for tentativa in range(3):
            try:
                r = self.drv.execute_async_script(JS_LER_BOLETINS, meses, integradores(self.cfg), lotes)
            except Exception as e:
                r = {'erro': str(e)[:200]}
            erro = str(r.get('erro') or '')
            # 19/11: "Failed to fetch" = a sessão do Ativa caiu (o Ativa derruba a sessão quando o mesmo usuário entra em
            # outra janela). Em vez de parar a rodada, volta para o Ativa, espera o login e tenta de novo.
            if r.get('erro') == 'login' or 'Failed to fetch' in erro or 'NetworkError' in erro:
                if tentativa < 2:
                    log.warning('Ativa: a sessão caiu na hora de conferir (%s) — vou entrar de novo e repetir.', erro[:60] or 'login')
                    try:
                        self.drv.get(self.cfg['url_ativa'] + 'contratos/index.php')
                        time.sleep(2)
                    except Exception:
                        pass
                    self.entrar()
                    continue
            if r.get('erro'):
                raise RuntimeError('Erro lendo a lista de boletins do Ativa: %s' % r['erro'])
            break
        bols = r['boletins']
        log.info('Ativa: %d boletins (%s) nos meses %s.', len(bols), ' + '.join(integradores(self.cfg)), ', '.join(meses))
        idx = defaultdict(list)
        bruto = []  # cópia do que foi lido, para conferir o formato (orquestrador_dados\\ativa_itens_ultima_leitura.json)
        for i, b in enumerate(bols, 1):
            ri = self.drv.execute_async_script(JS_LER_ITENS, b['num'])
            if ri.get('erro'):
                raise RuntimeError('Erro lendo o boletim %s: %s' % (b['num'], ri['erro']))
            for it in ri['itens']:
                ident, cidade, status = it[0], it[1], it[2]
                celula = it[3] if len(it) > 3 else ident
                item = (b['num'], b['lote'], status, b['desc'])
                chaves = {chave_ativa(ident)}
                # a coluna "Atividade" pode ter mais de um número (ex.: código + contrato): cada um vira chave também
                for tok in re.split(r'[\s/|;,]+', celula):
                    if tok and tok != ident:
                        chaves.add(chave_ativa(tok))
                for k in chaves - {''}:
                    idx[k].append(item)
                bruto.append({'boletim': b['num'], 'lote': b['lote'], 'desc': b['desc'], 'status': status,
                              'atividade': celula, 'linha': it[4] if len(it) > 4 else None})
            sem_id = sum(1 for it in ri['itens'] if not re.search(r'\d{4,}', it[3] if len(it) > 3 else it[0]))
            extra = ''
            if sem_id:
                # Na lista, esses itens (MESH, alguns Corporativo) não mostram o contrato: pega do CSV completo do boletim
                try:
                    rc = self.drv.execute_async_script(JS_LER_CSV, b['num'])
                    if rc.get('erro'):
                        raise RuntimeError(rc['erro'])
                    pasta_csv = os.path.join(PASTA_DADOS, 'ativa_csv')
                    os.makedirs(pasta_csv, exist_ok=True)
                    with open(os.path.join(pasta_csv, 'boletim_%s.csv' % b['num']), 'w', encoding='utf-8') as f:
                        f.write(rc['csv'])
                    _, grupos_ks = chaves_do_csv_boletim(rc['csv'])
                    novos = 0
                    for ks in grupos_ks:
                        for k in ks:
                            if not any(x[0] == b['num'] for x in idx.get(k, [])):
                                idx[k].append((b['num'], b['lote'], 'csv', b['desc']))
                                novos += 1
                    extra = ' — %d sem número na lista, %d identificados pelo CSV' % (sem_id, len(grupos_ks))
                except Exception as e:
                    extra = ' — %d sem número na lista (não consegui ler o CSV: %s)' % (sem_id, str(e)[:80])
            log.info('Ativa: boletim %s (%s, %s, %s) — %d itens%s  [%d/%d]', b['num'], b['lote'], b['desc'], b.get('mes', ''), len(ri['itens']), extra, i, len(bols))
        try:
            os.makedirs(PASTA_DADOS, exist_ok=True)
            with open(os.path.join(PASTA_DADOS, 'ativa_itens_ultima_leitura.json'), 'w', encoding='utf-8') as f:
                json.dump(bruto, f, ensure_ascii=False, indent=1)
        except Exception as e:
            log.warning('Não consegui salvar a cópia da leitura do Ativa: %s', e)
        return idx


# ═══════════════════════════════════════════ 5. Google Planilhas (copiar e colar) ═══════════════════════════════════════════
class Google:
    def __init__(self, drv, cfg):
        self.drv, self.cfg, self.aba = drv, cfg, None
        self.id = cfg['url_planilha_google'].split('/d/')[1].split('/')[0]

    def _pronto(self):
        try:
            return bool(self.drv.find_elements('id', 't-name-box')) and bool(self.drv.find_elements('css selector', '.docs-sheet-tab'))
        except Exception:
            return False

    def entrar(self):
        self.aba = nova_aba(self.drv, 'https://docs.google.com/spreadsheets/d/%s/edit' % self.id)
        ok = lambda: self._pronto() and not self._so_leitura()
        for _ in range(20):
            if ok():
                log.info('Google: planilha aberta para edição.')
                return
            time.sleep(1)
        esperar_login('Google', 'Entre na sua conta Google (a planilha precisa abrir com permissão de edição).', ok,
                      recarregar=lambda: self.drv.get('https://docs.google.com/spreadsheets/d/%s/edit' % self.id))

    def _so_leitura(self):
        try:
            return 'Somente visualização' in self.drv.page_source or 'View only' in self.drv.page_source
        except Exception:
            return False

    def cabecalho(self, aba):
        import requests
        r = requests.get('https://docs.google.com/spreadsheets/d/%s/gviz/tq' % self.id, params={'tqx': 'out:csv', 'sheet': aba, 'range': 'A1:EZ1', 'headers': '0'}, timeout=30)
        r.raise_for_status()
        return next(csv.reader([r.text.splitlines()[0]]))

    def linhas_na_aba(self, aba):
        import requests
        r = requests.get('https://docs.google.com/spreadsheets/d/%s/gviz/tq' % self.id, params={'tqx': 'out:csv', 'sheet': aba, 'range': 'A2:B'}, timeout=30)
        r.raise_for_status()
        return sum(1 for l in csv.reader(r.text.splitlines()) if any(c.strip() for c in l))

    BOTOES_DIALOGO = ('OK', 'Ok', 'Entendi', 'Fechar', 'Agora não', 'Dispensar', 'Continuar', 'Ignorar', 'Cancelar', 'Got it', 'Close', 'No thanks', 'Dismiss', 'Not now')

    def _fechar_dialogos(self):
        """Fecha janelinhas do Google Planilhas (boas-vindas, avisos) que ficam na frente da planilha."""
        from selenium.webdriver.common.action_chains import ActionChains
        from selenium.webdriver.common.keys import Keys
        for _ in range(6):
            dlg = [d for d in self.drv.find_elements('css selector', '.modal-dialog, [role="dialog"], [role="alertdialog"]') if d.is_displayed()]
            fundo = [b for b in self.drv.find_elements('css selector', '.modal-dialog-bg') if b.is_displayed()]
            if not dlg and not fundo:
                return
            for d in dlg:
                log.info('Google: fechando aviso na tela: %s', (d.text or '').replace('\n', ' ')[:200])
                clicou = False
                for b in d.find_elements('css selector', 'button, [role="button"], .modal-dialog-title-close'):
                    t = (b.text or b.get_attribute('aria-label') or '').strip()
                    if t in self.BOTOES_DIALOGO or 'close' in (b.get_attribute('class') or ''):
                        try:
                            self.drv.execute_script('arguments[0].click();', b)
                            clicou = True
                            break
                        except Exception:
                            pass
                if clicou:
                    break
            ActionChains(self.drv).send_keys(Keys.ESCAPE).perform()
            time.sleep(1)

    def _name_box(self, ref):
        from selenium.webdriver.common.keys import Keys
        self._fechar_dialogos()
        nb = self.drv.find_element('id', 't-name-box')
        try:
            nb.click()
        except Exception:
            self._fechar_dialogos()
            self.drv.execute_script('arguments[0].focus(); arguments[0].click();', nb)
        nb.send_keys(Keys.CONTROL, 'a')
        nb.send_keys(ref, Keys.ENTER)
        time.sleep(0.6)

    def _ir_para_aba(self, aba):
        self._fechar_dialogos()
        for t in self.drv.find_elements('css selector', '.docs-sheet-tab'):
            if t.text.strip().upper() == aba.upper():
                try:
                    t.click()
                except Exception:
                    self._fechar_dialogos()
                    self.drv.execute_script('arguments[0].click();', t)
                time.sleep(1.5)
                return
        raise RuntimeError('Não achei a aba %s na planilha do Google.' % aba)

    def _selecionar(self, ref):
        """Seleciona um intervalo pela caixa de nome (A2, A2:DN80…), por dentro da página."""
        self._fechar_dialogos()
        self.drv.execute_script(
            "var nb=document.getElementById('t-name-box'); nb.focus(); nb.value=arguments[0];"
            "nb.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',keyCode:13,which:13,bubbles:true}));", ref)
        time.sleep(0.8)

    def _colar_por_dentro(self, tsv):
        """Dispara um 'colar' na célula selecionada com o texto (o Google Planilhas trata como Ctrl+V)."""
        return self.drv.execute_script(
            "var alvo=document.querySelector('.cell-input')||document.activeElement; var dt=new DataTransfer(); dt.setData('text/plain', arguments[0]);"
            "var ev=new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true}); alvo.dispatchEvent(ev); return alvo.className;", tsv)

    @staticmethod
    def _coluna(n):
        s = ''
        while n:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        return s

    def _linhas_usadas(self, aba):
        import requests
        r = requests.get('https://docs.google.com/spreadsheets/d/%s/gviz/tq' % self.id, params={'tqx': 'out:csv', 'sheet': aba, 'range': 'A2:F'}, timeout=30)
        r.raise_for_status()
        return len([l for l in r.text.splitlines() if l.strip()])

    def colar(self, aba, registros):
        """Limpa a aba (menos o cabeçalho) e cola as linhas, na ordem das colunas do cabeçalho do Google."""
        from selenium.webdriver.common.action_chains import ActionChains
        from selenium.webdriver.common.keys import Keys
        self.drv.switch_to.window(self.aba)
        cab = self.cabecalho(aba)
        ultima_col = self._coluna(max(len(cab), 6))
        self._ir_para_aba(aba)
        usadas = self._linhas_usadas(aba)
        if usadas:
            self._selecionar('A2:%s%d' % (ultima_col, usadas + 1))
            ActionChains(self.drv).send_keys(Keys.DELETE).perform()
            time.sleep(2)
            self._fechar_dialogos()
        if registros:
            tsv = '\n'.join('\t'.join(texto(r.get(h)).replace('\t', ' ').replace('\n', ' ') for h in cab) for r in registros)
            self._selecionar('A2')
            self._colar_por_dentro(tsv)
            time.sleep(2)
            self._fechar_dialogos()
        esperado = len(registros)
        for _ in range(40):
            time.sleep(1.5)
            try:
                if self.linhas_na_aba(aba) == esperado:
                    log.info('Google: aba %s com %d linhas coladas e salvas.', aba, esperado)
                    return
            except Exception:
                pass
        raise RuntimeError('A aba %s do Google não ficou com %d linhas (confira a planilha).' % (aba, esperado))


# ═══════════════════════════════════════════ 6. automação da CIP ═══════════════════════════════════════════
def carregar_modulo_cip():
    sys.argv[0] = ARQ_CIP  # a automação da CIP acha a pasta dir_automacao_v7 ao lado do arquivo dela
    spec = importlib.util.spec_from_file_location('automacao_cip_v10', ARQ_CIP)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def rodar_cip(mod, drv, ativa, google, aba_google, mes_ref, registros_diretos=None, polo='', arq_historico=None, reprocessar=True, tipo_beta=None):
    """Faz o mesmo que 'Extrair Dados da Planilha' + 'Iniciar Automação Web' (Processar todas as pendentes), usando o Chrome já logado.
    Se registros_diretos vier preenchido (a colagem no Google falhou), entrega as linhas direto para a automação, com as mesmas colunas."""
    import pandas as pd
    import requests
    from io import StringIO
    from selenium.webdriver.support.ui import WebDriverWait
    cb = {}
    if UI is not None:
        cb = {'update_status': lambda m: UI.status_cip(polo, m), 'update_progress': lambda a, t: UI.progresso(polo, a, t)}
    aut = mod.AutomacaoLiggaRefatorada(gui_callbacks=cb)
    if tipo_beta:
        # 🧪 Beta: ensina à CIP (só na memória, o config_polos.json dela não é alterado) em qual BM este tipo entra
        aut.config_polos.setdefault(aba_google, {})[tipo_beta.lower()] = BETA_DESC_BM[tipo_beta.lower()]
        if registros_diretos is not None:
            registros_diretos = [dict(r, **{'Tipo de Atividade': tipo_beta}) for r in registros_diretos]
        log.info('🧪 BETA [%s]: lançando "%s" no BM com "%s" na Descrição Adicional.', aba_google, tipo_beta, BETA_DESC_BM[tipo_beta.lower()])
    if arq_historico:
        aut.caminho_arquivo_historico = arq_historico  # cada janela grava no seu arquivo; o orquestrador junta no fim
    if UI is not None:
        UI.auts.add(aut)
    aut._inicializar_ou_resetar_relatorio()
    if registros_diretos is not None:
        cab = list(mod.COLUNAS_PARA_EXTRAIR_PARA_EXCEL)
        def _val(r, h):
            return id_externo_para_ativa(r) if h == 'ID Sistema Externo' else texto(r.get(h))
        csv_txt = '\n'.join([','.join('"%s"' % h for h in cab)] + [','.join('"%s"' % _val(r, h).replace('"', "'") for h in cab) for r in registros_diretos])
        df = pd.read_csv(StringIO(csv_txt))
    else:
        url = 'https://docs.google.com/spreadsheets/d/%s/gviz/tq?tqx=out:csv&sheet=%s' % (google.id, aba_google)
        resp = requests.get(url, timeout=30)
        resp.raise_for_status()
        df = pd.read_csv(StringIO(resp.text))
    df[mod.NOME_COLUNA_ORIGEM_ABA] = aba_google
    aut.df_planilha_completa = df
    aut.aba_selecionada = aba_google
    aut.relatorio['aba'] = aba_google
    aut.relatorio['total_linhas_planilha'] = len(df)
    aut.data_ref_mm_aaaa = mes_ref
    conc = df[df[mod.NOME_COLUNA_STATUS_ATIVIDADE] == 'Concluída'].copy()
    aut.relatorio['total_linhas_concluidas_planilha'] = len(conc)
    conc['id_hist'] = conc.apply(aut._gerar_identificador_unico_linha, axis=1)
    if reprocessar:
        # Estas linhas foram conferidas no Ativa agora e NÃO estão lá. Se o histórico da CIP diz que já lançou, ele está errado
        # (item apagado/rejeitado ou lançamento que não salvou) — tira do histórico para a CIP tentar de novo.
        # O limite de tentativas do orquestrador (max_tentativas) evita repetir para sempre.
        presos = set(conc['id_hist'].dropna()) & aut.historico_processamento
        if presos:
            aut.historico_processamento -= presos
            log.info('CIP [%s]: %d linha(s) estavam no histórico da CIP mas não no Ativa — liberadas para lançar de novo.', aba_google, len(presos))
    pend = conc[~conc['id_hist'].isin(aut.historico_processamento)].dropna(subset=['id_hist']).copy()
    pulados_hist = len(conc) - len(pend)
    aut.relatorio['linhas_selecionadas_para_processar'] = len(pend)
    log.info('CIP [%s %s]: %d linhas na aba, %d pendentes (%d já no histórico da CIP).', aba_google, mes_ref, len(df), len(pend), pulados_hist)
    if pend.empty:
        return aut.relatorio, set(conc['id_hist'])
    drv.switch_to.window(ativa.aba)
    aut.driver = drv
    aut.wait = WebDriverWait(drv, aut.timeout_selenium)
    aut.stop_requested.clear()
    if not isinstance(aut.stop_requested, EventoComPausa):
        aut.stop_requested = EventoComPausa(aut.stop_requested)
    # A "navegação inicial" da CIP só sai da página raiz e entra no AtivaContratos. A raiz pede outro login (Login de Rede),
    # então começamos direto no AtivaContratos, que já está logado — é a mesma tela em que a CIP fica depois da navegação inicial.
    drv.get(ativa.cfg['url_ativa'] + 'contratos/index.php')
    time.sleep(2)
    if not ativa._logado():
        ativa.entrar()
    if not drv.find_elements('link text', 'AtivaContratos') and not ('AtivaContratos' in drv.page_source[:20000]):
        drv.get(mod.URL_SITE_LIGGA)
        time.sleep(2)
        if not aut._navegar_pre_loop():
            raise RuntimeError('A automação da CIP não conseguiu abrir o AtivaContratos (navegação inicial).')
    # A empreiteira escolhida fica na sessão do Ativa (cada janela tem a sua). A automação da CIP só clica no polo, então
    # deixamos a empreiteira certa selecionada antes: os links dos polos passam a levar para os BMs dela.
    integ = integrador_lancamento(ativa.cfg, mes_ref)
    drv.get(ativa.cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php?polo=&integrador=%s&contrato=' % quote(integ))
    time.sleep(1.5)
    log.info('CIP [%s %s]: empreiteira selecionada no Ativa: %s', aba_google, mes_ref, integ)
    aut._save_screenshot('tela_pos_navegacao.png')
    aut.executar_loop_automacao_web(pend)
    aut.gerar_relatorio_execucao()
    if UI is not None:
        UI.auts.discard(aut)
    aut.driver = None  # o Chrome é nosso, não deixar a CIP fechar
    return aut.relatorio, set(conc['id_hist'])




# ═══════════════════════════════════════════ tentativas (atividades travadas) ═══════════════════════════════════════════
PASTA_DADOS = os.path.join(AQUI, 'orquestrador_dados')
ARQ_TENTATIVAS = os.path.join(PASTA_DADOS, 'tentativas.json')


def ler_tentativas():
    try:
        with open(ARQ_TENTATIVAS, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def salvar_tentativas(t):
    os.makedirs(PASTA_DADOS, exist_ok=True)
    with open(ARQ_TENTATIVAS, 'w', encoding='utf-8') as f:
        json.dump(t, f, indent=1, ensure_ascii=False)


def liberar_travadas():
    salvar_tentativas({})


# ═══════════════════════════════════════════ 7. relatório ═══════════════════════════════════════════
COLS_REL = ['Polo', 'Aba Google', 'Tipo de Atividade', 'Data agendada', 'Recurso', 'ID Atividade', 'ID Sistema Externo', 'Contrato', 'Nome', 'Cidade', 'Tarefa', 'Situação', 'Detalhe']
CORES_SIT = {'Lançada': 'C6EFCE', 'Faltando — a automação tentou e não entrou': 'F8CBAD', 'Faltando — não suportado pela automação': 'FFE699',
             'Faltando — travada (tentativas esgotadas)': 'F4B084', 'Faltando — está no histórico da CIP': 'FCE4D6', 'Faltando (só conferência)': 'DDEBF7'}
SIT_MANUAL = ('Faltando — não suportado pela automação', 'Faltando — travada (tentativas esgotadas)', 'Faltando — está no histórico da CIP')


def salvar_relatorio(linhas, resumo, dias_baixados):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    os.makedirs(PASTA_RELATORIOS, exist_ok=True)
    nome = os.path.join(PASTA_RELATORIOS, 'relatorio_%s.xlsx' % dt.datetime.now().strftime('%Y%m%d_%H%M'))
    try:
        # 23/11: mesmo modelo do relatório da resolução (Resumo, Não lançadas com o porquê e o que fazer, Lançadas)
        import relatorio_resolucao
        return relatorio_resolucao.salvar_inserir(nome, [dict(l) for l in linhas], resumo, dias_baixados, COLS_REL)
    except Exception as e:
        log.warning('Relatório no modelo novo falhou (%s) — gerando no modelo antigo.', e)
    wb = Workbook()
    ws = wb.active
    ws.title = 'Resumo'
    ws.append(['Atlas — %s' % dt.datetime.now().strftime('%d/%m/%Y %H:%M')])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    for k, v in resumo:
        ws.append([k, v])
    ws.append([])
    ws.append(['Arquivos baixados do OFS'])
    for d in dias_baixados:
        ws.append([d])
    ws.column_dimensions['A'].width = 60
    ws.column_dimensions['B'].width = 14

    def aba_lista(titulo, itens):
        det = wb.create_sheet(titulo)
        det.append(COLS_REL)
        for c in det[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='1F4E78')
            c.alignment = Alignment(horizontal='center')
        for l in itens:
            det.append([l.get(c, '') for c in COLS_REL])
            cor = CORES_SIT.get(l.get('Situação'))
            if cor:
                for c in det[det.max_row]:
                    c.fill = PatternFill('solid', fgColor=cor)
        for col, w in zip('ABCDEFGHIJKLM', [10, 11, 22, 12, 30, 11, 26, 11, 28, 18, 14, 42, 60]):
            det.column_dimensions[col].width = w
        det.freeze_panes = 'A2'
        det.auto_filter.ref = det.dimensions

    aba_lista('Atividades', linhas)
    aba_lista('Lançar à mão', [l for l in linhas if l.get('Situação') in SIT_MANUAL or l.get('Situação') == 'Faltando — a automação tentou e não entrou'])
    pt = wb.create_sheet('Por polo e tipo')
    sits = sorted({l['Situação'] for l in linhas})
    pt.append(['Polo', 'Tipo'] + sits + ['Total'])
    for c in pt[1]:
        c.font = Font(bold=True)
    cont = Counter((l['Polo'], l['Tipo de Atividade'], l['Situação']) for l in linhas)
    for polo, tipo in sorted({(l['Polo'], l['Tipo de Atividade']) for l in linhas}):
        vals = [cont[(polo, tipo, s)] for s in sits]
        pt.append([polo, tipo] + vals + [sum(vals)])
    pt.column_dimensions['A'].width = 12
    pt.column_dimensions['B'].width = 24
    wb.save(nome)
    return nome


class _TelaLeitor:
    """Faz o papel da janela do app "Ler boletins" para o núcleo dele, mas mostrando tudo na tela do orquestrador."""
    def checar(self):
        checar_parada()

    def dizer(self, texto=''):
        if texto:
            log.info('Ler boletins: %s', texto)

    def etapa(self, texto):
        etapa(10, 'rodando', texto)

    def progresso(self, estado):
        if estado and estado.get('texto'):
            etapa(10, 'rodando', str(estado.get('texto'))[:100])

    def pausa(self, mensagem, botao='Continuar'):
        log.info('Ler boletins: %s', mensagem)
        d = getattr(self, 'drv', None)
        if d is not None:   # 15/12: Bitwarden — entra sozinho no CRM e o leitor tenta de novo
            def _crm_logado():
                try:
                    return not d.execute_script("var p=document.querySelector('input[type=password]');"
                                                "return !!(p && p.offsetParent!==null);")
                except Exception:
                    return False
            if login_bitwarden('CRM', d, _crm_logado):
                return
        if UI is None:
            input('\n>>> %s  (ENTER para continuar) ' % mensagem)
            return
        UI.pedir_login('CRM', mensagem + '  Depois clique em "OK — já estou logado".')
        try:
            UI.ja_loguei.wait()
            UI.ja_loguei.clear()
            checar_parada()
        finally:
            UI.login_ok()

    def resultado(self, *a):
        pass

    def diagnostico(self, *a):
        pass

    def copiar(self, texto):
        return False


def carregar_leitor_crm(cfg):
    """Tira do script_ativa_new_v1.py as peças do "Ler boletins" (o próprio script tem a opção --extrair) e carrega o núcleo dele. Não altera o script."""
    import subprocess
    bundle = os.path.join(PASTA_CIP, cfg.get('script_ler_boletins', 'script_ativa_new_v1.py'))
    if not os.path.isfile(bundle):
        raise RuntimeError('Não achei %s na pasta da CIP (%s).' % (os.path.basename(bundle), PASTA_CIP))
    pasta = os.path.join(PASTA_DADOS, 'ler_boletins')
    nucleo = os.path.join(pasta, 'ler_boletins_core.py')
    if not os.path.isfile(nucleo) or os.path.getmtime(nucleo) < os.path.getmtime(bundle):
        py = sys.executable
        if py.lower().endswith('pythonw.exe'):
            py = py[:-len('pythonw.exe')] + 'python.exe'
        r = subprocess.run([py, bundle, '--extrair', pasta], cwd=PASTA_CIP, capture_output=True, text=True, timeout=180,
                           creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if not os.path.isfile(nucleo):
            raise RuntimeError('Não consegui tirar o "Ler boletins" de dentro do %s: %s' % (os.path.basename(bundle), (r.stderr or r.stdout)[-300:]))
    if pasta not in sys.path:
        sys.path.insert(0, pasta)
    spec = importlib.util.spec_from_file_location('ler_boletins_core', nucleo)
    core = importlib.util.module_from_spec(spec)
    sys.modules['ler_boletins_core'] = core
    spec.loader.exec_module(core)
    return core, os.path.join(pasta, 'ativa_leitor.js')


# O leitor do CRM (ativa_leitor.js, da CIP) só lê a tela de boletins ABERTOS. Quando um BM do mês é fechado ele some da leitura e o CRM
# mostra menos itens do que o Ativa (divergência). Este JS completa a leitura com os FECHADOS dos mesmos meses, no mesmo formato.
JS_FECHADOS_CRM = r"""
var polos = arguments[0], ints = [].concat(arguments[1]), meses = arguments[2], ja = arguments[3], done = arguments[arguments.length - 1];
(async function () {
  try {
    var limpar = function (s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); };
    var parseItens = function (t) { var o = {}; t = limpar(t); if (!t || /boletim vazio/i.test(t)) return o; var re = /([^:]+?):\s*(\d+)/g, m;
      while ((m = re.exec(t)) !== null) { var k = limpar(m[1]); if (k) o[k] = (o[k] || 0) + parseInt(m[2], 10); } return o; };
    var numBR = function (s) { var t = limpar(s); if (!/^(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$/.test(t)) return null; return parseFloat(t.replace(/\./g, '').replace(',', '.')); };
    var csvLinhas = function (txt) { var L = [], row = [], cur = '', q = false, ini = true;
      for (var i = 0; i < txt.length; i++) { var ch = txt[i];
        if (q) { if (ch === '"') { if (txt[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; }
        if (ch === '"' && ini) { q = true; ini = false; continue; }
        if (ch === ';') { row.push(cur); cur = ''; ini = true; continue; }
        if (ch === '\n' || ch === '\r') { if (ch === '\r' && txt[i + 1] === '\n') i++; row.push(cur); L.push(row); row = []; cur = ''; ini = true; continue; }
        cur += ch; ini = false; }
      if (cur || row.length) { row.push(cur); L.push(row); } return L; };
    var out = [], avisos = [];
    for (var pk = 0; pk < polos.length * ints.length; pk++) {
      var p = pk % polos.length, integrador = ints[Math.floor(pk / polos.length)];
      var html = await fetch('/contratos/boletins_fechados.php?polo=' + encodeURIComponent(polos[p]) + '&integrador=' + encodeURIComponent(integrador) + '&contrato=', {credentials: 'include'}).then(function (r) { return r.text(); });
      var doc = new DOMParser().parseFromString(html.replace(/<br\s*\/?>/gi, ' '), 'text/html');
      var trs = Array.from(doc.querySelectorAll('tr')), cab = null;
      for (var i = 0; i < trs.length; i++) {
        var c = Array.from(trs[i].children).map(function (x) { return limpar(x.textContent); });
        if (c[0] === '#' && c.indexOf('Itens') > 0) { cab = c; continue; }
        if (!cab || !/^\d+$/.test(c[0] || '')) continue;
        var g = function (n) { return c[cab.indexOf(n)] || ''; };
        var num = parseInt(c[0], 10), mes = g('Mês/Ano');
        if (ja.indexOf(num) >= 0 || meses.indexOf(mes) < 0) continue;
        ja.push(num);
        var itens = parseItens(g('Itens')), tot = 0; for (var k in itens) tot += itens[k];
        var b = {numero: num, contrato: g('Contrato'), lote: g('Lote'), contratada: g('Contratada'), tipo: g('Tipo de Boletim') || g('Tipo'), mes_ano: mes,
                 descricao: g('Descrição'), itens: itens, itens_total: tot, valor_total: null, valor_unit: null, valor_ok: false};
        if (tot === 0) { b.valor_total = 0; b.valor_ok = true; }
        else {
          try {
            var csv = await fetch('/contratos/boletim_itens.csv.php?num_boletim=' + num + '&filtro=TD&ordem=padrao&erros=0&completo&tipo=TD', {credentials: 'include'})
              .then(function (r) { return r.arrayBuffer(); }).then(function (buf) { try { return new TextDecoder('utf-8', {fatal: true}).decode(buf); } catch (e) { return new TextDecoder('windows-1252').decode(buf); } });
            var L = csvLinhas(csv), h = -1;
            for (var j = 0; j < L.length; j++) { if (L[j].length >= 3 && limpar(L[j][0]).toLowerCase() === 'atividade' && limpar(L[j][L[j].length - 1]).toLowerCase() === 'valor') { h = j; break; } }
            if (h >= 0) {
              var n = L[h].length, iS = L[h].map(function (x) { return limpar(x).toLowerCase(); }).indexOf('status'), reg = 0, ruim = 0, soma = 0, uni = null, unif = true;
              for (var j2 = h + 1; j2 < L.length; j2++) { var r = L[j2]; if (r.length === 1 && !limpar(r[0])) continue; if (r.length !== n) { ruim++; continue; } reg++;
                if (iS >= 0 && limpar(r[iS]).toLowerCase() === 'rejeitado') continue; var v = numBR(r[n - 1]); if (v === null) { ruim++; continue; }
                soma += v; if (uni === null) uni = v; else if (Math.abs(uni - v) > 0.004) unif = false; }
              if (reg === tot && ruim === 0) { b.valor_total = Math.round(soma * 100) / 100; b.valor_unit = unif ? uni : null; b.valor_ok = true; }
              else avisos.push('Boletim ' + num + ' (fechado): conferência do CSV não bateu, valor ignorado.');
            } else avisos.push('Boletim ' + num + ' (fechado): CSV sem cabeçalho, valor ignorado.');
          } catch (e2) { avisos.push('Boletim ' + num + ' (fechado): não li o valor.'); }
        }
        out.push(b);
      }
    }
    done({boletins: out, avisos: avisos});
  } catch (e) { done({erro: String(e)}); }
})();
"""


def completar_com_fechados(drv, cfg, leitura):
    """Acrescenta à leitura do CRM os BMs FECHADOS dos meses que já aparecem nela (o leitor da CIP só lê os abertos)."""
    bols = leitura.get('boletins', [])
    # só o mês atual e o anterior (os mesmos em que o leitor soma valor) — fechados de meses antigos não entram
    hoje = dt.date.today()
    meses = [hoje.strftime('%m/%Y'), (hoje.replace(day=1) - dt.timedelta(days=1)).strftime('%m/%Y')]
    polos = [p.get('polo') for p in leitura.get('polos', []) if p.get('polo')] or ['CEL', 'CTA', 'MAT']
    ja = [b.get('numero') for b in bols]
    drv.set_script_timeout(600)
    r = drv.execute_async_script(JS_FECHADOS_CRM, polos, integradores(cfg), meses, ja)
    if r.get('erro'):
        log.warning('Ler boletins: não consegui ler os fechados (%s) — a leitura segue só com os abertos.', r['erro'])
        return 0
    leitura['boletins'] = bols + r['boletins']
    leitura.setdefault('avisos', []).extend(r.get('avisos', []))
    if r['boletins']:
        log.info('Ler boletins: +%d BM(s) FECHADO(S) incluídos: %s', len(r['boletins']),
                 ', '.join('%s %s (%d itens)' % (b['numero'], b['lote'], b['itens_total']) for b in r['boletins']))
    return len(r['boletins'])


def ler_boletins_crm(cfg, drv, ativa):
    """Lê os boletins no Ativa com o NOSSO leitor (leitor_boletins.py: abertos + fechados do mês, sem depender do script da CIP),
    salva o .json em orquestrador_relatorios\\leituras_crm e importa no CRM. Para importar, o CRM precisa estar logado como supervisor, administrador ou master.
    Se no config "leitor_crm" for "cip", usa o leitor antigo da CIP (script_ativa_new)."""
    if cfg.get('leitor_crm', 'proprio') == 'cip':
        return ler_boletins_crm_cip(cfg, drv, ativa)
    import leitor_boletins
    ui = _TelaLeitor()
    ui.drv = drv   # 15/12: para o login do CRM pelo Bitwarden
    crm = (cfg.get('crm_url') or 'http://212.85.22.151:5000').strip().rstrip('/')
    if not crm.lower().startswith('http'):
        crm = 'http://' + crm
    etapa(10, 'rodando', 'Abrindo o Ativa…')
    if ativa is None:
        ativa = Ativa(drv, cfg)
    ativa.entrar()
    drv.switch_to.window(ativa.aba)
    drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
    time.sleep(2)
    if 'ativaext' not in (drv.current_url or '') or 'erro=' in (drv.current_url or ''):
        ativa.entrar()
        drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
        time.sleep(2)
    polos = cfg.get('crm_polos') or leitor_boletins.POLOS_PADRAO
    leitor_boletins.MES_ANTERIOR_ATE_DIA = int(cfg.get('crm_mes_anterior_ate_dia', 0) or 0)
    def reabrir():
        # 23/11: a página do Ativa recarregou no meio da leitura — confere o login e volta pra lista de BMs
        try:
            drv.switch_to.window(ativa.aba)
        except Exception:
            pass
        drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
        time.sleep(2)
        if not ativa._logado():
            ativa.entrar()
            drv.switch_to.window(ativa.aba)
            drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
            time.sleep(2)
    ult = {'t': 0}

    def _prog(t):
        # 26/11: mostra o andamento no log também (antes ficava 4–5 min calado e parecia travado)
        etapa(10, 'rodando', t[:100])
        if t.startswith('Lendo') or time.time() - ult['t'] > 20:
            ult['t'] = time.time()
            log.info('Leitura: %s', t[:120])
    log.info('Leitura: começando (polos %s) — leva uns 5 minutos.', ', '.join(polos))
    leitura = leitor_boletins.ler(drv, polos, integradores(cfg),
                                  progresso=_prog, checar=checar_parada,
                                  reabrir=reabrir, log=log.warning)
    # 04/12 (Luiz): BMs de baixa de material da logística (ex. 16538, consumo não informado) não são atividade —
    # entravam no polo e derrubavam a %. Config "crm_ignorar_boletins_descricao" (trecho da descrição) e "crm_ignorar_boletins" (nº).
    ign_desc = [x.lower() for x in (cfg.get('crm_ignorar_boletins_descricao') or [])]
    ign_num = set(int(x) for x in (cfg.get('crm_ignorar_boletins') or []))
    fora = [b for b in leitura.get('boletins', [])
            if b.get('numero') in ign_num or any(t in (b.get('descricao') or '').lower() for t in ign_desc)]
    if fora:
        leitura['boletins'] = [b for b in leitura['boletins'] if b not in fora]
        for pl in leitura.get('polos', []):
            pl['boletins'] -= sum(1 for b in fora if b.get('lote') == pl.get('polo'))
        log.info('Ler boletins: fora do CRM (baixa de material/ignorados): %s', ', '.join(str(b['numero']) for b in fora))
    itens = sum(b.get('itens_total', 0) for b in leitura.get('boletins', []))
    log.info('Ler boletins: %d boletins, %d itens.', len(leitura.get('boletins', [])), itens)
    for pl in leitura.get('polos', []):
        log.info('  polo %-4s %s', pl['polo'], ('%d boletins' % pl['boletins']) if pl['ok'] else 'NÃO LIDO (%s)' % pl.get('motivo'))
    for pol, r in sorted(leitor_boletins.resumo_por_polo(leitura).items()):
        log.info('  %s: %d itens — %.1f%% aprovados, %.1f%% sem pendência', pol, r['itens'], r['pct_aprovado'], r['pct_enviado'])
    for a in leitura.get('avisos', []):
        log.info('  aviso: %s', a)
    # 26/11 (Luiz): o CRM só reconhece as contratadas BDX-LV e BDX-CIP; os BMs de nov/2026 estão como BDX-ELEVIE
    # (mesma empresa). Para o CRM contar, a leitura vai com o nome que ele conhece. Config "crm_contratada_como".
    troca = cfg.get('crm_contratada_como') or {'BDX-ELEVIE': 'BDX-LV'}
    n_troca = 0
    for b in leitura.get('boletins', []):
        if b.get('contratada') in troca:
            b['contratada'] = troca[b['contratada']]
            n_troca += 1
    if n_troca:
        log.info('Ler boletins: %d BM(s) BDX-ELEVIE vão para o CRM como %s (o CRM não conhece o nome novo).',
                 n_troca, ', '.join(sorted(set(troca.values()))))
    arquivo = leitor_boletins.salvar(leitura, os.path.join(PASTA_RELATORIOS, 'leituras_crm'))
    log.info('Ler boletins: leitura salva em %s', arquivo)
    texto_leitura = json.dumps(leitura, ensure_ascii=False)
    etapa(10, 'rodando', 'Importando no CRM…')
    resposta = leitor_boletins.importar_crm(drv, crm, texto_leitura, pedir_login=ui.pausa, checar=checar_parada)
    try:
        drv.switch_to.window(ativa.aba)
    except Exception:
        pass
    if resposta and 'importada' in resposta.lower():
        etapa(10, 'ok', 'CRM: %s' % resposta[:100])
        log.info('CRM: %s', resposta)
        return 'Importado (%d boletins, %d itens)' % (len(leitura.get('boletins', [])), itens)
    try:
        copiar_para_area_de_transferencia(texto_leitura)
    except Exception:
        pass
    import webbrowser
    webbrowser.open(crm + '/boletins/ativa/importar')
    msg = ('O CRM recusou: %s' % resposta) if resposta else 'Não confirmou a importação'
    log.warning('CRM: %s. A leitura foi copiada e a tela de importar do CRM foi aberta para colar à mão. Arquivo: %s', msg, arquivo)
    etapa(10, 'aviso', msg[:80] + ' — leitura copiada, cole no CRM')
    return msg + ' — leitura copiada (Ctrl+V na tela de importar do CRM)'


def ler_boletins_crm_cip(cfg, drv, ativa):
    """O mesmo que o "Ler boletins" do script_ativa_new_v1.py: lê os boletins na Ativa, salva o .json em leituras\\ e importa no CRM.
    Usa o Chrome do orquestrador (já logado no Ativa). Para importar, o CRM precisa estar logado como supervisor, administrador ou master."""
    etapa(10, 'rodando', 'Preparando o leitor…')
    core, js_arq = carregar_leitor_crm(cfg)
    ui = _TelaLeitor()
    ui.drv = drv   # 15/12: para o login do CRM pelo Bitwarden
    crm = core.normalizar_crm(cfg.get('crm_url') or core.CRM_PADRAO)
    js = core.achar_leitor_js(crm, js_arq if os.path.isfile(js_arq) else '')
    if ativa is None:
        ativa = Ativa(drv, cfg)
    ativa.entrar()
    drv.switch_to.window(ativa.aba)
    drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
    time.sleep(2)
    if not core.esta_na_ativa(drv):
        ativa.entrar()
        drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
        time.sleep(2)
    etapa(10, 'rodando', 'Lendo os boletins na Ativa…')
    leitura = core.ler_ativa(drv, js, None, None, ui)
    if cfg.get('crm_incluir_fechados', True):
        etapa(10, 'rodando', 'Incluindo os BMs fechados do mês…')
        try:
            completar_com_fechados(drv, cfg, leitura)
        except Exception as e:
            log.warning('Ler boletins: falhou ao incluir os fechados: %s', e)
    core.resumir(leitura, ui)
    arquivo = core.salvar_leitura(leitura, os.path.join(PASTA_CIP, 'leituras'))
    log.info('Ler boletins: leitura salva em %s', arquivo)
    texto_leitura = json.dumps(leitura, ensure_ascii=False)
    etapa(10, 'rodando', 'Importando no CRM…')
    resposta = core.importar_no_crm(drv, crm, texto_leitura, False, ui)
    try:
        drv.switch_to.window(ativa.aba)
    except Exception:
        pass
    itens = sum(b.get('itens_total', 0) for b in leitura.get('boletins', []))
    if resposta and 'importada' in resposta.lower():
        etapa(10, 'ok', 'CRM: %s' % resposta[:100])
        log.info('CRM: %s', resposta)
        return 'Importado (%d boletins, %d itens)' % (len(leitura.get('boletins', [])), itens)
    try:
        copiar_para_area_de_transferencia(texto_leitura)
    except Exception:
        pass
    import webbrowser
    webbrowser.open(crm + '/boletins/ativa/importar')
    msg = ('O CRM recusou: %s' % resposta) if resposta else 'Não confirmou a importação'
    log.warning('CRM: %s. A leitura foi copiada e a tela de importar do CRM foi aberta para colar à mão. Arquivo: %s', msg, arquivo)
    etapa(10, 'aviso', msg[:80] + ' — leitura copiada, cole no CRM')
    return msg + ' — leitura copiada (Ctrl+V na tela de importar do CRM)'


def registrar_historico_rodada(resumo):
    os.makedirs(PASTA_DADOS, exist_ok=True)
    arq = os.path.join(PASTA_DADOS, 'historico_rodadas.csv')
    novo = not os.path.exists(arq)
    with open(arq, 'a', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f, delimiter=';')
        if novo:
            w.writerow(['quando'] + [k for k, _ in resumo])
        w.writerow([dt.datetime.now().strftime('%d/%m/%Y %H:%M')] + [v for _, v in resumo])


# ═══════════════════════════════════════════ execução ═══════════════════════════════════════════
def configurar_log():
    try:
        arrumados = arrumar_pastas_antigas()
    except Exception:
        arrumados = []
    os.makedirs(PASTA_LOGS, exist_ok=True)
    arq = os.path.join(PASTA_LOGS, 'orquestrador_%s.log' % dt.datetime.now().strftime('%Y%m%d_%H%M%S'))
    fmt = logging.Formatter('%(asctime)s %(levelname)s %(message)s', '%H:%M:%S')
    log.setLevel(logging.INFO)
    for h in list(log.handlers):
        if isinstance(h, (logging.FileHandler, logging.StreamHandler)) and not getattr(h, '_ui', False):
            log.removeHandler(h)
    for h in (logging.FileHandler(arq, encoding='utf-8'), logging.StreamHandler(sys.stdout)):
        h.setFormatter(fmt)
        log.addHandler(h)
    if arrumados:
        log.info('Limpeza: %s.', ', '.join(arrumados))
    for velho in glob.glob(os.path.join(PASTA_LOGS, '*.log')):
        try:
            if time.time() - os.path.getmtime(velho) > 15 * 86400:
                os.remove(velho)
        except Exception:
            pass
    return arq


ARQ_TRAVA = os.path.join(AQUI, 'orquestrador_rodando.lock')


def pegar_trava():
    if os.path.exists(ARQ_TRAVA):
        try:
            with open(ARQ_TRAVA) as f:
                pid = int(f.read().strip() or 0)
            import ctypes
            h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid) if pid and pid != os.getpid() else 0   # a própria janela não se trava
            if h:
                # o Windows reaproveita o número do processo: só vale se o processo for mesmo um Python
                nome = ctypes.create_unicode_buffer(1024)
                tam = ctypes.c_ulong(1024)
                ok = ctypes.windll.kernel32.QueryFullProcessImageNameW(h, 0, nome, ctypes.byref(tam))
                ctypes.windll.kernel32.CloseHandle(h)
                if ok and 'python' not in os.path.basename(nome.value).lower():
                    h = 0
            if h:
                raise RuntimeError('O orquestrador já está aberto em outra janela (processo %d). Feche as outras janelas do orquestrador '
                                   '(se não achar, no Gerenciador de Tarefas finalize "pythonw" / "Python") e clique de novo.' % pid)
        except RuntimeError:
            raise
        except Exception:
            pass
    with open(ARQ_TRAVA, 'w') as f:
        f.write(str(os.getpid()))


def soltar_trava():
    """Só apaga a trava se ela for desta janela."""
    try:
        with open(ARQ_TRAVA) as f:
            pid = int(f.read().strip() or 0)
        if pid in (0, os.getpid()):
            os.remove(ARQ_TRAVA)
    except Exception:
        pass


def etapa(n, estado, detalhe=''):
    if UI is not None:
        UI.etapa(n, estado, detalhe)


def contador(nome, valor):
    if UI is not None:
        UI.contador(nome, valor)


_CARREGADO_EM = {}


def _abrir_olt_antes(olt, quem):
    """01/12 (Luiz): abre o OLT Cloud (e pede o login, se precisar) ANTES de começar a resolver — assim o login
    vem junto com os outros, no começo, e não no meio da rodada."""
    try:
        if olt.aba is None or not olt._logado():
            log.info('OLT Cloud (%s): abrindo antes de começar…', quem)
            olt.entrar()
        log.info('OLT Cloud (%s): pronto.', quem)
    except Exception as e:
        olt.indisponivel = 'OLT Cloud não abriu (%s)' % str(e)[:80]
        log.warning('OLT Cloud (%s): não abriu no começo (%s) — os itens que precisarem dele ficam para a próxima rodada.', quem, str(e)[:120])


def recarregar_modulos():
    """30/11: o Atlas fica aberto o dia todo e o Python guarda o código na memória — uma correção feita no
    arquivo só valia depois de fechar e abrir. Agora, antes de cada rodada, recarrega o que mudou no disco."""
    import importlib
    import sys as _sys
    feitos = []
    for nome in ('cofre_bitwarden', 'login_auto', 'vpn_forti', 'inventario_site', 'olt_cloud', 'ativacao_ativa', 'manutencao_ativa', 'lancador_direto', 'relatorio_resolucao', 'leitor_boletins', 'exportar_ksystem'):
        mod = _sys.modules.get(nome)
        arq = getattr(mod, '__file__', None) if mod else None
        if not arq or not os.path.exists(arq):
            continue
        mt = os.path.getmtime(arq)
        if nome not in _CARREGADO_EM:
            _CARREGADO_EM[nome] = getattr(mod, '_ATLAS_MTIME', None) or mt
            if getattr(mod, '_ATLAS_MTIME', None) is None:
                try:
                    mod._ATLAS_MTIME = mt
                except Exception:
                    pass
            # módulo carregado antes desta função existir: compara com a hora em que o Atlas abriu
            if mt <= _ATLAS_ABERTO_EM:
                continue
        elif mt <= _CARREGADO_EM[nome]:
            continue
        try:
            importlib.reload(mod)
            mod._ATLAS_MTIME = mt
            _CARREGADO_EM[nome] = mt
            feitos.append(nome)
        except Exception as e:
            log.warning('Não consegui recarregar %s: %s', nome, e)
    if feitos:
        log.info('Código atualizado recarregado sem fechar o Atlas: %s', ', '.join(feitos))


def verificar_pastas(cfg):
    """11/12: confere as pastas do config no começo da rodada e avisa no log a que não existir (antes parava no meio)."""
    faltando = []
    for chave, nome in (('pasta_consolidado', 'Consolidado'), ('pasta_csv', 'CSV do OFS (downloads)')):
        p = cfg.get(chave) or ''
        if p and not os.path.isdir(p):
            faltando.append('%s: %s' % (nome, p))
    for f in faltando:
        log.warning('⚠ Pasta do config não encontrada — %s. Confira o config_orquestrador.json.', f)
    return faltando


def executar(op):
    """Roda a rodada com o consolidado numa pasta local (fora do OneDrive) e devolve o resultado para o OneDrive no fim."""
    global PASTA_LOCAL_ATIVA
    cfg0 = carregar_config()
    if not cfg0.get('consolidado_fora_onedrive', True):
        return _executar_com_segunda_passada(op, cfg0)
    destino = cfg0['pasta_consolidado']
    local0 = cfg0.get('pasta_consolidado_local') or PASTA_LOCAL_PADRAO
    if os.path.normcase(os.path.abspath(destino)) == os.path.normcase(os.path.abspath(local0)):
        # 24/11: o consolidado já mora fora do OneDrive (C:\CIP\Consolidado) — não precisa de cópia de ida e volta
        return _executar_com_segunda_passada(op, cfg0)
    try:
        local = consolidado_para_local(cfg0)
    except Exception as e:
        log.warning('Consolidado: não consegui preparar a pasta local (%s) — sigo direto no OneDrive.', e)
        return _executar(op)
    PASTA_LOCAL_ATIVA = local
    try:
        return _executar_com_segunda_passada(op, cfg0)
    finally:
        PASTA_LOCAL_ATIVA = None
        try:
            fechar_excel_orfaos()
        except Exception:
            pass
        consolidado_para_onedrive(local, destino)


def _executar_com_segunda_passada(op, cfg0):
    """19/11: a sessão do Ativa cai depois de ~1 hora e as janelas da CIP passam o resto da fila em erro.
    Se no fim ainda sobrar atividade que a automação TENTOU e não entrou, faz UMA segunda passada só com elas
    (pede o login de novo; as que já entraram não são repetidas)."""
    nome, resumo = _executar(op)
    if op.get('so_conferir') or op.get('so_ativacao') or op.get('_segunda') or not cfg0.get('segunda_passada', True):
        return nome, resumo
    tentou = dict(resumo or []).get('Faltando — a automação tentou e não entrou', 0) or 0
    if tentou < int(cfg0.get('segunda_passada_minimo', 5)):
        return nome, resumo
    log.info('Segunda passada: %d atividade(s) a automação tentou e não entraram (provável sessão do Ativa que caiu). '
             'Vou rodar de novo só para elas — faça o login quando pedir.', tentou)
    op2 = dict(op, confirmar=False, _segunda=True, ler_crm=False)
    try:
        nome2, resumo2 = _executar(op2)
    except Parado:
        raise
    except Exception as e:
        log.error('Segunda passada falhou: %s', e)
        return nome, list(resumo) + [('Segunda passada', 'Falhou: %s' % str(e)[:150])]
    return nome2, [('Segunda passada', 'feita (%d tentavam e não tinham entrado)' % tentou)] + list(resumo2)


def _executar(op):
    """op: dict com so_conferir, sem_ofs, sem_consolidado, ate (date), confirmar (bool). Devolve (caminho_relatorio, resumo)."""
    arq_log = configurar_log()
    cfg = carregar_config()
    verificar_pastas(cfg)   # 11/12: avisa logo no começo se alguma pasta do config sumiu
    ate = op['ate']
    if not cfg.get('usar_automacao_cip', False):   # 14/12 (Luiz): a ferramenta da CIP não é mais usada — nada vai para ela
        op['so_direto'] = True
    if op.get('com_rem'):   # 14/12: opção "Remanejamentos e RDM (novo)" — resolve Rem. Externo/Interno e RDM, e lança o RDM
        cfg.update({'resolver_remanejamentos': True, 'resolver_rdm': True, 'lancar_rdm': True})
        log.info('Novo: Remanejamento Externo, Remanejamento Interno e RDM ligados nesta rodada.')
    if op.get('so_ativacao'):
        op.update({'so_conferir': True, 'sem_ofs': True, 'sem_consolidado': True, 'ler_crm': False, 'ativacao': True})
    if AQUI not in sys.path:
        sys.path.insert(0, AQUI)
    so_conferir, sem_ofs, sem_cons = op.get('so_conferir'), op.get('sem_ofs'), op.get('sem_consolidado')
    log.info('=== Atlas — trabalhando até %s %s===', ate.strftime('%d/%m/%Y'), '(só conferência) ' if so_conferir else '')
    recarregar_modulos()
    os.makedirs(cfg['pasta_csv'], exist_ok=True)
    pegar_trava()
    global BETA_ATIVO
    BETA_ATIVO = bool(op.get('beta_manuais', True)) and carregar_config().get('lancador_direto', True)
    if BETA_ATIVO:
        log.info('Lançamento pelo Atlas (todos os tipos vão direto pro Ativa).')
    fechar_excel_orfaos()
    drv = None
    ofs = None
    linhas_rel, baixados = [], []
    try:
        # ── 1. dias que faltam + OFS ──
        etapa(1, 'rodando', 'Conferindo quais dias faltam no consolidado…')
        ant = ate.replace(day=1) - dt.timedelta(days=1)
        # só o mês do dia escolhido. Para também conferir o mês anterior nos primeiros dias, ponha no config "incluir_mes_anterior_ate_dia": 5
        dia_lim = int(cfg.get('incluir_mes_anterior_ate_dia', 0) or 0)
        meses_trabalho = sorted({(ate.year, ate.month)} | ({(ant.year, ant.month)} if ate.day <= dia_lim else set()))
        for (y, m) in meses_trabalho:   # planilha corrompida: restaura o backup ou recria o mês
            garantir_consolidado(cfg, dt.date(y, m, 1))
        if not sem_cons:
            criar_mes_novo(cfg, ate)
        faltam = defaultdict(list)
        if not sem_cons:
            presentes = {}
            for (y, m) in meses_trabalho:
                arq = arquivo_consolidado(cfg, dt.date(y, m, 1))
                if not os.path.exists(arq):
                    continue
                c = Consolidado(arq)
                try:
                    for polo, p in cfg['polos'].items():
                        presentes.setdefault(polo, set()).update(c.dias_presentes(p['aba_consolidado']))
                finally:
                    c.fechar()
            for polo in cfg['polos']:
                ult = max((d for d in presentes.get(polo, set()) if d <= ate), default=None)
                # mês ainda sem nenhum dia (mês novo ou recriado): insere desde o dia 1, sem o limite de dias para trás
                limite = cfg['max_dias_para_tras'] if (ult and ult >= ate.replace(day=1)) else 31
                faltam[polo] = dias_faltando(ult, ate, limite)
                log.info('Consolidado %s: último dia = %s; dias para inserir: %s', polo, ult, ', '.join(d.strftime('%d/%m') for d in faltam[polo]) or 'nenhum')
        checar_parada()
        precisa_baixar = [(polo, d) for polo, ds in faltam.items() for d in ds
                          if not os.path.exists(os.path.join(cfg['pasta_csv'], nome_csv(cfg['polos'][polo]['fila_ofs'], d)))]
        if precisa_baixar and not sem_ofs:
            etapa(1, 'rodando', 'Baixando %d arquivo(s) do OFS…' % len(precisa_baixar))
            drv = abrir_chrome(cfg, cfg['pasta_csv'])   # o Chrome só abre se tiver dia para baixar
            ofs = OFS(drv, cfg)
            ofs.entrar()
            etapa(2, 'rodando', 'Abrindo o "Ver" do OFS e conferindo as opções…')
            ok_visao, msg_visao = ofs._garantir_visao()
            if not ok_visao:  # segunda tentativa (às vezes o menu demora para abrir)
                time.sleep(3)
                ok_visao, msg_visao = ofs._garantir_visao()
            if not ok_visao:
                etapa(2, 'erro', msg_visao)
                raise RuntimeError('Não consegui deixar a visão do OFS certa (%s). Nada foi baixado. Na janela do Chrome do orquestrador, '
                                   'abra "Ver" no OFS, marque Aplicar hierarquia, Exibir plantão, Exibir ausências e Exibir rota do recurso, '
                                   'clique em Aplicar e rode de novo.' % msg_visao)
            etapa(2, 'ok', msg_visao)
            for polo, d in sorted(precisa_baixar, key=lambda x: (x[1], x[0])):
                checar_parada()
                p = cfg['polos'][polo]
                baixados.append(os.path.basename(ofs.exportar(p['fila_ofs'], p['fila_ofs_id'], d, cfg['pasta_csv'])))
                etapa(1, 'rodando', 'Baixados %d de %d' % (len(baixados), len(precisa_baixar)))
        etapa(1, 'ok', '%d arquivo(s) baixado(s)' % len(baixados) if baixados else 'Nada para baixar (consolidado em dia)')
        if not baixados:
            etapa(2, 'pulado', 'Não precisou abrir o OFS')

        # ── 2. consolidado ──
        etapa(3, 'rodando', 'Inserindo no consolidado…')
        inseridas = 0
        # 24/11: conferência completa do mês (uma vez por mês) + filas da CIP que não estão no config (todo dia)
        marca_mes = os.path.join(PASTA_DADOS, 'consolidado_completo_%04d%02d.ok' % (ate.year, ate.month))
        mes_completo = os.path.exists(marca_mes) or not cfg.get('completar_consolidado', True)
        if not sem_cons and not sem_ofs and ofs is None and not mes_completo:
            drv = drv or abrir_chrome(cfg, cfg['pasta_csv'])
            ofs = OFS(drv, cfg)
            ofs.entrar()
            ofs._garantir_visao()
        filas_todas = []
        if ofs is not None:
            conf = {p['fila_ofs']: p['fila_ofs_id'] for p in cfg['polos'].values()}
            extras = [(n, i) for n, i in ofs.filas_cip() if n not in conf]
            for x in cfg.get('filas_ofs_extras') or []:
                if x[0] not in conf and x[0] not in {n for n, _ in extras}:
                    extras.append((x[0], str(x[1])))
            if extras:
                log.info('OFS: filas da CIP fora do config (entram pelo "completar"): %s', ', '.join(n for n, _ in extras))
            filas_todas = list(conf.items()) + extras

        def _completar(c, dias_inseridos):
            """mês ainda não conferido: todos os dias até 'ate', todas as filas. Senão: só as filas extras dos dias novos."""
            if not filas_todas:
                return 0
            if not os.path.exists(marca_mes) and cfg.get('completar_consolidado', True):
                dias = [ate.replace(day=k) for k in range(1, ate.day + 1)]
                etapa(3, 'rodando', 'Conferindo o mês inteiro no OFS (%d dias × %d filas)…' % (len(dias), len(filas_todas)))
                n, sem = completar_mes_com_filas(cfg, ofs, c, dias, filas_todas, checar_parada)
                log.info('Completar consolidado: mês de %s conferido — %d atividade(s) que faltavam entraram.', ate.strftime('%m/%Y'), n)
                try:
                    os.makedirs(PASTA_DADOS, exist_ok=True)
                    with open(marca_mes, 'w', encoding='utf-8') as f:
                        f.write('%s | %d inseridas | %d sem polo\n' % (dt.datetime.now().isoformat(), n, len(sem)))
                except Exception:
                    pass
                return n
            extras_f = [f for f in filas_todas if f[0] not in {p['fila_ofs'] for p in cfg['polos'].values()}]
            if extras_f and dias_inseridos:
                return completar_mes_com_filas(cfg, ofs, c, sorted(set(dias_inseridos)), extras_f, checar_parada)[0]
            return 0

        if not sem_cons and any(faltam.values()):
            por_mes = defaultdict(list)
            for polo, ds in faltam.items():
                for d in ds:
                    csvp = os.path.join(cfg['pasta_csv'], nome_csv(cfg['polos'][polo]['fila_ofs'], d))
                    if os.path.exists(csvp):
                        por_mes[(d.year, d.month)].append((d, polo, csvp))
                    else:
                        log.warning('Sem CSV para %s %s — dia não inserido.', polo, d)
            # Confere TODOS os arquivos antes de abrir o Excel: se um estiver errado, nada entra no consolidado.
            for itens in por_mes.values():
                for d, polo, csvp in itens:
                    problema = problema_csv_ofs(csvp, d)
                    if problema:
                        raise erro_csv_invalido(csvp, problema)
            for (y, m), itens in sorted(por_mes.items()):
                # confere de novo antes de gravar: o OneDrive pode ter trocado o arquivo durante o download do OFS
                garantir_consolidado(cfg, dt.date(y, m, 1))
                if not os.path.isfile(arquivo_consolidado(cfg, dt.date(y, m, 1))):
                    criar_mes_novo(cfg, dt.date(y, m, 1))
                c = Consolidado(arquivo_consolidado(cfg, dt.date(y, m, 1)))
                try:
                    for d, polo, csvp in sorted(itens):
                        if d in c.dias_presentes(cfg['polos'][polo]['aba_consolidado']):
                            log.info('%s %s já está no consolidado — pulando.', polo, d)
                            continue
                        inseridas += c.inserir_csv(cfg['polos'][polo]['aba_consolidado'], csvp, d)
                    limpar_mes_anterior(cfg, c)
                    if ofs is not None and (y, m) == (ate.year, ate.month):
                        inseridas += _completar(c, [d for d, _, _ in itens])
                    inseridas_realoc = realocar_por_cidade(cfg, c)
                    if inseridas_realoc:
                        log.info('Consolidado: %d linha(s) mudaram de aba pela cidade.', inseridas_realoc)
                    c.atualizar_e_salvar()
                finally:
                    c.fechar()
        else:
            # nada para inserir: mesmo assim confere se tem atividade na aba do polo errado (cidade de outro polo)
            try:
                arq_mes = arquivo_consolidado(cfg, ate)
                if not sem_cons and os.path.exists(arq_mes):
                    c = Consolidado(arq_mes)
                    try:
                        if ofs is not None and not os.path.exists(marca_mes):
                            inseridas += _completar(c, [])
                        movidas = realocar_por_cidade(cfg, c)
                        if inseridas and not movidas:
                            c.atualizar_e_salvar()
                        if movidas:
                            log.info('Consolidado: %d linha(s) mudaram de aba pela cidade.', movidas)
                            c.atualizar_e_salvar()
                    finally:
                        c.fechar()
            except Exception as e:
                log.warning('Não consegui conferir as cidades no consolidado (%s).', str(e)[:120])
        etapa(3, 'ok', '%d linha(s) inserida(s) e tabelas atualizadas' % inseridas if inseridas else 'Nada para inserir')
        checar_parada()
        if op.get('so_consolidado'):
            for n in range(4, 11):
                etapa(n, 'pulado', 'Só consolidado')
            resumo = [('Trabalhado até', ate.strftime('%d/%m/%Y')), ('Arquivos baixados do OFS', len(baixados)),
                      ('Linhas inseridas no consolidado', inseridas), ('Consolidado', arquivo_consolidado(cfg, ate))]
            log.info('Só consolidado: pronto (%d linha(s) inseridas). O Ativa não foi aberto.', inseridas)
            return None, resumo

        # ── 3. executadas ──
        etapa(4, 'rodando', 'Lendo o consolidado…')
        executadas = []
        for (y, m) in meses_trabalho:
            arq = arquivo_consolidado(cfg, dt.date(y, m, 1))
            if not os.path.exists(arq):
                continue
            c = abrir_consolidado_para_ler(arq)
            try:
                for polo, p in cfg['polos'].items():
                    # só as linhas do mês do arquivo (se sobrar linha do mês anterior na cópia, não conta duas vezes)
                    regs = [r for r in c.registros(p['aba_consolidado'])
                            if (para_data(r.get('Data agendada')) or dt.date.max) <= ate
                            and (para_data(r.get('Data agendada')) or dt.date.max).replace(day=1) == dt.date(y, m, 1)]
                    executadas += [(polo, r) for r in filtrar_executadas(regs, cfg, polo)]
            finally:
                c.fechar()
        log.info('Executadas (filtro da tabela dinâmica) até %s: %d', ate.strftime('%d/%m'), len(executadas))
        contador('Executadas', len(executadas))
        etapa(4, 'ok', '%d executadas até %s' % (len(executadas), ate.strftime('%d/%m')))
        checar_parada()

        # ── 4. Ativa ──
        etapa(5, 'rodando', 'Entrando no Ativa…')
        if drv is None:
            drv = abrir_chrome(cfg, cfg['pasta_csv'])
        ativa = Ativa(drv, cfg)
        ativa.entrar()
        etapa(5, 'rodando', 'Lendo os boletins da CIP…')
        meses_ativa = set()
        # Lê o boletim do mês anterior só nos primeiros dias do mês (padrão: até o dia 5). Depois disso ele só deixa tudo
        # mais lento (os BMs fechados do mês passado têm 800–1000 itens cada) e não muda nada na comparação.
        lim_ant = int(cfg.get('ativa_mes_anterior_ate_dia', 5) or 0)
        for _, r in executadas:
            dd = para_data(r.get('Data agendada'))
            if dd:
                meses_ativa.add('%02d/%04d' % (dd.month, dd.year))
                if ate.day <= lim_ant:
                    ant = dd.replace(day=1) - dt.timedelta(days=1)  # o Ativa às vezes tem a atividade no boletim do mês anterior
                    meses_ativa.add('%02d/%04d' % (ant.month, ant.year))
        meses_ativa = sorted(meses_ativa, key=lambda m: (m[3:], m[:2]))
        if op.get('so_ativacao'):
            meses_ativa = []  # só ativação: não lê nem compara os 58 boletins (demora); vai direto para a etapa das ativações
            log.info('Modo só ativação: pulando a comparação com o Ativa.')
        idx = ativa.ler(meses_ativa) if meses_ativa else {}
        cfg_polos_cip = os.path.join(PASTA_CIP, 'dir_automacao_v7', 'data', 'config_polos.json')
        hist_cip = set()
        try:
            if not cfg.get('usar_automacao_cip', False):
                raise StopIteration   # 14/12: sem a ferramenta da CIP não há histórico dela para ler
            with open(os.path.join(PASTA_CIP, 'dir_automacao_v7', 'data', 'historico_processamento_v7.json'), encoding='utf-8') as f:
                hist_cip = set(json.load(f))
        except StopIteration:
            pass
        except Exception as e:   # 11/12: sem o histórico da CIP o Atlas pode tentar lançar de novo o que ela já lançou — avisa
            log.warning('Não consegui ler o histórico da automação da CIP (%s) — confira duplicidade no Ativa.', str(e)[:120])
        tentativas = ler_tentativas()
        max_tent = int(cfg.get('max_tentativas', 2))
        faltantes = defaultdict(list)
        ja_estavam = 0
        for polo, r in ([] if op.get('so_ativacao') else executadas):
            if no_ativa(r, idx, cfg):
                ja_estavam += 1
                continue
            mes = para_data(r['Data agendada'])
            tipo = 'Ativação MESH' if eh_mesh(r, cfg) else texto(r.get('Tipo de Atividade'))
            r['_idh'] = '|'.join([texto(r.get('ID Atividade')), id_externo_para_ativa(r), tipo])
            faltantes[(polo, tipo, '%02d/%04d' % (mes.month, mes.year))].append(r)
        n_falt = sum(len(v) for v in faltantes.values())
        log.info('Comparação com o Ativa: %d já estavam lançadas, %d faltando.', ja_estavam, n_falt)
        if meses_ativa and not op.get('so_ativacao'):
            conferir_leitura_ativa(ja_estavam, len(executadas), meses_ativa)   # 14/12: trava contra duplicar
        contador('Já no Ativa', ja_estavam)
        contador('Faltando', n_falt)
        etapa(5, 'ok', '%d já lançadas, %d faltando' % (ja_estavam, n_falt))
        checar_parada()

        # ── plano de lançamento ──
        ordem = {t.lower(): i for i, t in enumerate(cfg['ordem_tipos'])}
        grupos = sorted(faltantes.items(), key=lambda kv: (ordem.get(kv[0][1].lower(), 99), kv[0][2], kv[0][0]))
        plano = []  # (polo, tipo, mes, regs_para_lancar) → automação da CIP
        plano_direto = []  # MESH, Corporativo e Rem. Interno → lançador direto (lancador_direto.py)
        import lancador_direto
        contingencia = set(cidades_contingencia(cfg))
        grupos2 = []
        for (polo, tipo, mes), regs in grupos:
            cont = [r for r in regs if _sem_acento(r.get('Cidade')) in contingencia]
            normais = [r for r in regs if _sem_acento(r.get('Cidade')) not in contingencia]
            if normais:
                grupos2.append(((polo, tipo, mes), normais))
            if cont:
                for r in cont:
                    # igual o Luiz lança à mão no BM de contingência (serviço OUTROS):
                    #   Identificador = GOS completo (reparo) ou contrato; Cidade = CURITIBA;
                    #   Observação = "MARINGA - Reparo - SAMUEL SANTOS - 09/11/2026 - Contrato 2257849"
                    ctt = texto(r.get('Contrato'))
                    ctt = ctt[:-2] if ctt.endswith('.0') else ctt
                    r['_valor_ativa'] = texto(r.get('ID Sistema Externo')) if tipo.lower() == 'reparo' else ctt
                    r['_cidade_ativa'] = cfg.get('cidade_contingencia_ativa') or 'CURITIBA'
                    tec = re.sub(r'^\s*CIP\s*_\s*', '', texto(r.get('Recurso'))).strip().upper()
                    dia = para_data(r.get('Data agendada'))
                    r['_obs_ativa'] = '%s - %s - %s - %s - Contrato %s' % (
                        _sem_acento(r.get('Cidade')), 'Reparo' if tipo.lower() == 'reparo' else tipo, tec,
                        dia.strftime('%d/%m/%Y') if dia else texto(r.get('Data agendada')), ctt)
                # o BM de contingência fica no polo CTA, seja qual for a fila do técnico
                grupos2.append(((cfg.get('polo_contingencia') or 'CURITIBA', 'Contingência', mes), cont))
        grupos = grupos2
        for (polo, tipo, mes), regs in grupos:
            aba_g = cfg['polos'][polo]['aba_google']
            direto = lancador_direto.eh_direto(tipo, cfg)
            if not direto and tipo.lower() not in tipos_suportados_cip(cfg_polos_cip, aba_g):
                continue
            lancar = [r for r in regs if tentativas.get(r['_idh'], 0) < max_tent]
            if lancar:
                if direto and tipo != 'Contingência':
                    for r in lancar:
                        r['_valor_ativa'] = (id_externo_para_ativa(r) if tipo.lower() == 'reparo'
                                             else re.sub(r'\.0$', '', texto(r.get('ID Atividade'))) if tipo.upper() == 'RDM'   # 14/12
                                             else texto(r.get('Contrato')))
                (plano_direto if direto else plano).append((polo, tipo, mes, lancar))
        if op.get('so_direto'):
            if plano:
                log.info('%d grupo(s) sem lançador do Atlas ficam de fora desta rodada.', len(plano))
            plano = []
        if not so_conferir and (plano or plano_direto) and op.get('confirmar', True):
            linhas_plano = '\n'.join('  %s — %s (%s): %d' % (p, t, m, len(rr)) for p, t, m, rr in plano + plano_direto)
            total = sum(len(rr) for _, _, _, rr in plano + plano_direto)
            if cfg.get('paralelo_por_tipo', True) and len(plano) > 1:
                n_j = min(len(plano), max(1, int(cfg.get('max_janelas', 12))))
                maior = max(len(rr) for _, _, _, rr in plano)
                tempo = '%d janela(s) de Chrome ao mesmo tempo, uma por polo e tipo. Leva uns %d minutos (o grupo maior tem %d).' % (n_j, max(1, max(maior, total // n_j) * 35 // 60), maior)
            else:
                tempo = 'Uma de cada vez. Leva uns %d minutos.' % max(1, total * 35 // 60)
            if not pergunta('Confirmar lançamento', 'Vou lançar %d atividade(s) pela automação da CIP:\n\n%s\n\n%s Continuar?' % (total, linhas_plano, tempo)):
                so_conferir = True
                log.info('Lançamento cancelado pela pessoa — seguindo só com a conferência.')

        # ── 5/6. CIP: uma janela de Chrome para cada polo + tipo, todas ao mesmo tempo ──
        import queue
        import threading
        resultados_cip = {}
        tentados = set()
        trava_dados = threading.Lock()
        chromes_extra = []
        # ── 5b. lançador direto (antes da CIP, na janela principal já logada): MESH, Corporativo e Rem. Interno ──
        if not so_conferir and plano_direto:
            n_dir = sum(len(g[3]) for g in plano_direto)
            etapa(7, 'rodando', 'Lançando %d atividade(s) pelo Atlas…' % n_dir)
            log.info('Lançador direto: %d atividade(s) em %d grupo(s).', n_dir, len(plano_direto))
            try:
                if UI is not None:   # 14/12: mostra a linha do lançador já na conferência do login
                    UI.preparar_janelas(['Direto'])
                    UI.grupo('Direto', 'Preparando o lançamento…')
                if not chrome_vivo(drv):
                    log.warning('A janela principal do Chrome foi fechada — reabrindo para o lançador direto.')
                    drv = abrir_chrome(cfg, cfg['pasta_csv'])
                    ativa = Ativa(drv, cfg)
                elif not ativa.aba_viva():   # 14/12: a aba do Ativa morreu depois da leitura — abre outra no mesmo Chrome
                    log.warning('A aba do Ativa caiu (o Chrome fechou a aba) — abrindo outra; o login continua valendo.')
                    ativa.reabrir_aba()
                ativa.entrar()
                if UI is not None:
                    UI.grupo('Direto', 'Lançando %d atividade(s) no Ativa' % n_dir)

                def _prog(a, t, msg):
                    if UI is not None:
                        UI.progresso('Direto', a, t)
                        UI.status_cip('Direto', msg)
                for _tent_aba in range(2):   # 14/12: se a aba morrer no meio, abre outra e continua (o que já entrou vira "já estava")
                    try:
                        res_dir = lancador_direto.lancar_grupos(
                            drv, cfg, plano_direto, lambda m: integrador_lancamento(cfg, m), log, checar_parada=checar_parada, progresso=_prog)
                        break
                    except Exception as e_aba:
                        if _tent_aba or 'no such window' not in str(e_aba).lower():
                            raise
                        log.warning('A aba do Ativa caiu no meio do lançamento — abrindo outra e continuando.')
                        ativa.reabrir_aba()
                        ativa.entrar()
                if UI is not None:
                    UI.grupo('Direto', 'Lançador direto — terminou')
                with trava_dados:
                    resultados_cip.update(res_dir)
                    for g in plano_direto:
                        for r in g[3]:
                            tentados.add(r['_idh'])
                # 24/11: Ativação / Reparo / Rem. Externo que deram erro no direto voltam para a automação da CIP
                if not op.get('so_direto'):
                    for polo_g, tipo_g, mes_g, regs_g in plano_direto:
                        if not lancador_direto.eh_novo(tipo_g) or tipo_g.lower() == 'remanejamento externo' \
                                or tipo_g.lower() not in tipos_suportados_cip(cfg_polos_cip, cfg['polos'][polo_g]['aba_google']):
                            # 25/11: Rem. Externo não volta para a CIP (a CIP lançaria como FTTHTK; o certo é REMFTTHTK)
                            continue
                        volta = [r for r in regs_g if res_dir.get(r['_idh'], {}).get('volta_cip')]
                        if volta:
                            log.info('Lançador direto: %d %s de %s com erro — vão pela automação da CIP.', len(volta), tipo_g, polo_g)
                            plano.append((polo_g, tipo_g, mes_g, volta))
                            for r in volta:
                                resultados_cip.pop(r['_idh'], None)
                                tentados.discard(r['_idh'])
                n_ok = sum(1 for v in res_dir.values() if v['status'] in ('processado', 'aviso_contrato_ja_inserido'))
                contador('Lançadas direto', n_ok)
                etapa(7, 'ok' if n_ok == n_dir else 'aviso', 'Direto: %d de %d lançadas' % (n_ok, n_dir))
            except Parado:
                raise
            except Exception as e:
                log.error('Lançador direto parou: %s\n%s', e, traceback.format_exc())
                etapa(7, 'aviso', 'Lançador direto parou: %s' % str(e)[:80])

        if not so_conferir and plano:
            mod = carregar_modulo_cip()
            paralelo = bool(cfg.get('paralelo_por_tipo', True)) and len(plano) > 1
            usar_google = not paralelo  # em paralelo, vários tipos do mesmo polo rodam juntos e a aba do Google só cabe um — as linhas vão direto
            google = None
            if usar_google:
                google = Google(drv, cfg)
                google.entrar()
            else:
                etapa(6, 'pulado', 'Modo paralelo: as linhas vão direto para a automação da CIP')
            fila_grupos = queue.Queue()
            for g in sorted(plano, key=lambda g: -len(g[3])):  # os maiores começam primeiro
                fila_grupos.put(g)
            n_jan = min(len(plano), max(1, int(cfg.get('max_janelas', 12)))) if paralelo else 1
            if UI is not None:
                UI.preparar_janelas(['J%d' % j for j in range(1, n_jan + 1)])
                UI.fila.put(('plano', sum(len(g[3]) for g in plano), n_jan))
            janelas = []
            if paralelo:
                # 1) abre TODAS as janelas de uma vez, já na página do Ativa (sem esperar login em cada uma)
                if not chrome_vivo(drv):
                    log.warning('A janela principal do Chrome foi fechada — reabrindo (ela é usada no fim para conferir e para o CRM).')
                    drv = abrir_chrome(cfg, cfg['pasta_csv'])
                    ativa = Ativa(drv, cfg)
                    ativa.entrar()
                abertas = []
                for j in range(1, n_jan + 1):
                    checar_parada()
                    etapa(7, 'rodando', 'Abrindo a janela %d de %d…' % (j, n_jan))
                    if UI is not None:
                        UI.grupo('J%d' % j, 'Abrindo o Chrome e o Ativa…')
                    try:
                        d = abrir_chrome(cfg, cfg['pasta_csv'], perfil='%s_j%d' % (PERFIL_CHROME, j))
                    except Exception as e:
                        log.warning('Janela %d: não consegui abrir o Chrome (%s).', j, str(e)[:150])
                        if UI is not None:
                            UI.grupo('J%d' % j, 'Não abriu')
                        continue
                    chromes_extra.append(d)
                    try:
                        n_ck = copiar_login_microsoft(drv, d)
                        log.info('Janela %d: %d cookie(s) do login da Microsoft copiados da janela principal.', j, n_ck)
                    except Exception as e:
                        log.warning('Janela %d: não consegui copiar o login da Microsoft (%s) — se pedir, faça o login nela.', j, str(e)[:120])
                    a = Ativa(d, cfg)
                    a.nome = 'Ativa (janela %d)' % j
                    try:
                        a.abrir()
                    except Exception as e:
                        log.warning('Janela %d: erro abrindo o Ativa (%s).', j, str(e)[:150])
                    abertas.append((j, d, a))

                # 2) dá um tempo para as que já entram sozinhas (login lembrado) e vê quais pedem login
                fim_espera = time.time() + 15
                while time.time() < fim_espera and not all(a._logado() for _, _, a in abertas):
                    checar_parada()
                    time.sleep(1.5)
                pendentes = [(j, d, a) for j, d, a in abertas if not a._logado()]
                for j, d, a in abertas:
                    if UI is not None:
                        UI.grupo('J%d' % j, 'Esperando o seu login…' if (j, d, a) in pendentes else 'Logada')
                if pendentes:
                    nums = ', '.join(str(j) for j, _, _ in pendentes)
                    etapa(7, 'rodando', 'Esperando o login nas janelas %s…' % nums)
                    log.info('Ativa: %d janela(s) pedindo login: %s', len(pendentes), nums)

                    def _todas_logadas():
                        return all(a._logado() for _, _, a in pendentes)

                    def _recarregar_pendentes():
                        for _, _, a in pendentes:
                            if not a._logado():
                                try:
                                    a.recarregar()
                                except Exception:
                                    pass

                    for _, _d, _a in pendentes:   # 15/12: Bitwarden em cada janela antes de pedir
                        if not _a._logado():
                            login_bitwarden('Ativa', _d, _a._logado)
                    esperar_login('Ativa (janelas %s)' % nums,
                                  'Já abri as %d janelas: faça o login da Microsoft em TODAS (e-mail, senha e o autenticador). '
                                  'Marque "Manter conectado". Quando terminar todas, clique em OK uma vez só.' % len(pendentes),
                                  _todas_logadas, recarregar=_recarregar_pendentes, limite_min=20)
                # 3) usa as que logaram; a que não logou fica de fora (as outras seguem)
                for j, d, a in abertas:
                    if a._logado():
                        janelas.append((d, a))
                        if UI is not None:
                            UI.grupo('J%d' % j, 'Pronta, esperando a vez…')
                    else:
                        log.warning('Janela %d não entrou no Ativa — fica de fora; as outras seguem.', j)
                        try:
                            d.quit()
                        except Exception:
                            pass
                        if d in chromes_extra:
                            chromes_extra.remove(d)
                        if UI is not None:
                            UI.grupo('J%d' % j, 'Sem login — não usada')
                if not janelas:
                    log.warning('Nenhuma janela extra logou — lançando tudo pela janela principal, uma de cada vez.')
                    janelas.append((drv, ativa))
                n_jan = len(janelas)
            else:
                janelas.append((drv, ativa))
            dir_hist = os.path.join(PASTA_CIP, 'dir_automacao_v7', 'data')
            hist_oficial = os.path.join(dir_hist, 'historico_processamento_v7.json')
            erros_threads = {}
            feitos = [0]

            def trabalhar(j):
                d, a = janelas[j - 1]
                chave = 'J%d' % j
                arq_h = None
                if paralelo:
                    arq_h = os.path.join(dir_hist, 'historico_orquestrador_j%d.json' % j)
                    if os.path.exists(hist_oficial):
                        shutil.copy2(hist_oficial, arq_h)
                while True:
                    try:
                        polo, tipo, mes, regs = fila_grupos.get_nowait()
                    except queue.Empty:
                        break
                    aba_g = cfg['polos'][polo]['aba_google']
                    titulo = '%s / %s / %s — %d atividade(s)' % (polo, tipo, mes, len(regs))
                    try:
                        checar_parada()
                        log.info('── [janela %d] %s ──', j, titulo)
                        if UI is not None:
                            UI.grupo(chave, titulo)
                        diretos = regs
                        beta = tipo if (BETA_ATIVO and tipo.lower() in BETA_DESC_BM and tipo.lower() not in
                                        _tipos_config_cip(cfg_polos_cip, aba_g) - {t.lower() for t in cfg.get('tipos_lancar_a_mao', [])}) else None
                        if usar_google and not beta:
                            try:
                                google.colar(aba_g, regs)
                                etapa(6, 'ok', 'Última: aba %s com %d linha(s)' % (aba_g, len(regs)))
                                diretos = None
                            except Exception as e:
                                log.warning('Google: a colagem na aba %s falhou (%s). Entregando as %d linhas direto para a automação da CIP.', aba_g, e, len(regs))
                                etapa(6, 'aviso', 'Colagem falhou em %s — linhas entregues direto para a CIP' % aba_g)
                        rel, _ = rodar_cip(mod, d, a, google, aba_g, mes, registros_diretos=diretos, polo=chave, arq_historico=arq_h, tipo_beta=beta)
                        ok = rel.get('linhas_processadas_com_sucesso_nesta_execucao') or 0
                        er = rel.get('linhas_com_erro_nesta_execucao') or 0
                        log.info('CIP [%s/%s]: a CIP contou sucesso %s, erro %s (o que vale é a conferência no Ativa, no fim).', polo, tipo, ok, er)
                    except Parado:
                        return
                    except Exception as e:
                        erros_threads['%s/%s' % (polo, tipo)] = e
                        log.error('Janela %d parou em %s: %s\n%s', j, titulo, e, traceback.format_exc())
                        if UI is not None:
                            UI.grupo(chave, '%s — parou com erro: %s' % (titulo, str(e)[:100]))
                        rel = {}
                    with trava_dados:
                        for x in rel.get('detalhes', []):
                            resultados_cip[x.get('id')] = x
                        for r in regs:
                            tentados.add(r['_idh'])
                        feitos[0] += 1
                        contador('Lançadas pela CIP', sum(1 for x in resultados_cip.values() if x.get('status') == 'processado'))
                        contador('Erros da CIP', sum(1 for x in resultados_cip.values() if x.get('status') == 'erro'))
                        etapa(7, 'rodando', '%d de %d grupo(s) terminados · %d janela(s)' % (feitos[0], len(plano), n_jan))
                # terminou os grupos desta janela: fecha o Chrome dela na hora (a janela principal fica para o fim)
                fechou = False
                if paralelo and d is not drv:
                    try:
                        d.quit()
                        fechou = True
                    except Exception:
                        pass
                    with trava_dados:
                        if d in chromes_extra:
                            chromes_extra.remove(d)
                    log.info('Janela %d terminou e foi fechada.', j)
                if UI is not None:
                    UI.grupo(chave, 'Janela %d — terminou%s' % (j, ' (fechada)' if fechou else ''))

            etapa(7, 'rodando', ('%d janelas em paralelo' % n_jan) if paralelo else 'Lançando')
            ths = []
            for j in range(1, n_jan + 1):
                t = threading.Thread(target=trabalhar, args=(j,), daemon=True)
                t.start()
                ths.append(t)
                if j < n_jan:
                    time.sleep(8)  # escalonar a partida das janelas
            for t in ths:
                t.join()
            if paralelo:
                todos = set()
                try:
                    with open(hist_oficial, encoding='utf-8') as f:
                        todos = set(json.load(f))
                except Exception as e:   # 11/12: registra no log
                    log.warning('Não consegui ler o histórico oficial da CIP (%s).', str(e)[:120])
                antes = len(todos)
                for j in range(1, n_jan + 1):
                    arq_h = os.path.join(dir_hist, 'historico_orquestrador_j%d.json' % j)
                    try:
                        with open(arq_h, encoding='utf-8') as f:
                            todos |= set(json.load(f))
                        os.remove(arq_h)
                    except Exception:
                        pass
                with open(hist_oficial, 'w', encoding='utf-8') as f:
                    json.dump(sorted(todos), f, indent=4)
                log.info('Histórico da CIP: %d registros novos juntados das janelas.', len(todos) - antes)
            checar_parada()
            etapa(7, 'aviso' if erros_threads else 'ok', ('Com erro em: %s' % ', '.join(erros_threads)) if erros_threads else '%d grupo(s) processado(s)' % len(plano))
            if usar_google:
                for p in cfg['polos'].values():
                    try:
                        google.colar(p['aba_google'], [])
                    except Exception as e:
                        log.warning('Não consegui limpar a aba %s do Google: %s', p['aba_google'], e)
        else:
            etapa(6, 'pulado', 'Só conferência' if so_conferir else 'Nada para lançar')
            etapa(7, 'pulado', 'Só conferência' if so_conferir else 'Nada para lançar')
        for d in chromes_extra:
            try:
                d.quit()
            except Exception:
                pass

        # ── 7. conferência final ──
        if UI is not None:
            UI.fila.put(('plano_fim',))
        etapa(8, 'rodando', 'Conferindo no Ativa o que entrou…')
        if tentados and not chrome_vivo(drv):
            log.warning('A janela principal do Chrome foi fechada — reabrindo para conferir no Ativa.')
            etapa(8, 'rodando', 'A janela principal foi fechada — reabrindo o Chrome…')
            drv = abrir_chrome(cfg, cfg['pasta_csv'])
            ativa = Ativa(drv, cfg)
            ativa.entrar()
            etapa(8, 'rodando', 'Conferindo no Ativa o que entrou…')
        idx2 = ativa.ler(meses_ativa) if tentados else idx
        cont = Counter()
        for (polo, tipo, mes), regs in grupos:
            aba_g = cfg['polos'][polo]['aba_google']
            suportado = tipo.lower() in tipos_suportados_cip(cfg_polos_cip, aba_g) or lancador_direto.eh_direto(tipo, cfg)
            for r in regs:
                k = chave_atividade(r)
                d = resultados_cip.get(r['_idh'])
                if no_ativa(r, idx2, cfg):
                    sit, det = 'Lançada', 'Boletim %s' % ', '.join(sorted({b[0] for b in idx2[k]}))
                    tentativas.pop(r['_idh'], None)
                elif not suportado:
                    sit, det = 'Faltando — não suportado pela automação', ('Lançar à mão (%s fica de fora da automação)' % tipo) if tipo.lower() in {t.lower() for t in cfg.get('tipos_lancar_a_mao', [])} else 'A automação da CIP não tem "%s" para %s' % (tipo, aba_g)
                elif r['_idh'] in tentados:
                    tentativas[r['_idh']] = tentativas.get(r['_idh'], 0) + 1
                    if r['_idh'] in hist_cip and not d:
                        sit, det = 'Faltando — está no histórico da CIP', 'A automação acha que já lançou e pula esta linha'
                    else:
                        sit, det = 'Faltando — a automação tentou e não entrou', '%s (tentativa %d de %d)' % ((d or {}).get('mensagem', 'sem retorno da automação'), tentativas[r['_idh']], max_tent)
                elif tentativas.get(r['_idh'], 0) >= max_tent:
                    sit, det = 'Faltando — travada (tentativas esgotadas)', 'Já tentou %d vezes. Lançar à mão ou liberar as travadas.' % tentativas[r['_idh']]
                else:
                    sit, det = 'Faltando (só conferência)', ''
                cont[sit] += 1
                linhas_rel.append({'Polo': polo, 'Aba Google': aba_g, 'Tipo de Atividade': tipo, 'Data agendada': texto(r.get('Data agendada'))[:10],
                                   'Recurso': texto(r.get('Recurso')), 'ID Atividade': texto(r.get('ID Atividade')), 'ID Sistema Externo': texto(r.get('ID Sistema Externo')),
                                   'Contrato': texto(r.get('Contrato')), 'Nome': texto(r.get('Nome')), 'Cidade': texto(r.get('Cidade')), 'Tarefa': texto(r.get('Tarefa')),
                                   'Situação': sit, 'Detalhe': det})
        salvar_tentativas(tentativas)
        contador('Lançadas (conferido)', cont['Lançada'])
        resumo = [('Trabalhado até', ate.strftime('%d/%m/%Y')), ('Arquivos baixados do OFS', len(baixados)), ('Linhas inseridas no consolidado', inseridas),
                  ('Executadas (filtro da tabela dinâmica)', len(executadas)), ('Já estavam no Ativa antes', ja_estavam), ('Faltavam no Ativa', n_falt)] + sorted(cont.items())
        nome = salvar_relatorio(linhas_rel, resumo, baixados) if not op.get('so_ativacao') else None   # 23/11: no Resolver ele saía vazio
        registrar_historico_rodada(resumo)
        log.info('Relatório: %s', nome)
        etapa(8, 'ok', 'Relatório gerado')

        # ── 8a. (10/12) Exportar para o K.System: lê todos os BMs do mês e grava o JSON — não mexe em nada ──
        if op.get('exportar_ksystem'):
            import exportar_ksystem
            etapa(11, 'rodando', 'K.System: lendo os BMs do mês…')
            if not chrome_vivo(drv):
                drv = abrir_chrome(cfg, cfg['pasta_csv'])
                ativa = Ativa(drv, cfg)
                ativa.entrar()
            arq_ks, res_ks = exportar_ksystem.exportar(cfg, drv, ativa, dt.date.today(), PASTA_RELATORIOS, checar_parada,   # mês vigente
                                                       etapa_cb=lambda st, txt: etapa(11, st, txt),
                                                       arq_consolidado=arquivo_consolidado(cfg, dt.date.today()))   # 11/12: técnico pelo consolidado
            resumo.append(('K.System (JSON)', '%d itens de %d BMs' % (res_ks['itens'], res_ks['bms'])))
            resumo.append(('Arquivo do K.System', os.path.basename(arq_ks)))
            etapa(11, 'ok', '%d itens de %d BMs — %s' % (res_ks['itens'], res_ks['bms'], os.path.basename(arq_ks)))
            op['ativacao'] = False   # só exporta: não resolve nada

        # ── 8b. Preencher os Em Preenchimento das ativações ──
        cfg['resolver_conferir_tudo'] = bool(op.get('conferir_tudo'))
        if op.get('ativacao', cfg.get('preencher_ativacoes', True)):
            try:
                import ativacao_ativa
                if op.get('ativacao_modo'):
                    cfg['ativacao_modo'] = op['ativacao_modo']
                etapa(9, 'rodando', 'Abrindo o WFM…')
                if not chrome_vivo(drv):
                    drv = abrir_chrome(cfg, cfg['pasta_csv'])
                    ativa = Ativa(drv, cfg)
                    ativa.entrar()
                ofs_atv = OFS(drv, cfg)
                ofs_atv.entrar()
                entrar_cob(drv, cfg)   # o COB é a 2ª fonte da NAP: pede o login já no começo, junto com o Ativa e o WFM
                drv.switch_to.window(ofs_atv.aba)
                # 19/11: reparos (Beta) numa SEGUNDA janela do Chrome, ao mesmo tempo que as ativações (ganha tempo)
                res_m = {}
                th_m = None

                def _janela_prog(chave):
                    # 23/11: mostra no painel "Janelas" o andamento de cada janela do Resolver ("12 de 309 — item ...")
                    def cb(st, txt):
                        try:
                            m = re.search(r'(\d+) de (\d+)', txt or '')
                            if m:
                                UI.progresso(chave, int(m.group(1)), int(m.group(2)))
                            UI.status_cip(chave, (txt or '')[:90])
                        except Exception:
                            pass
                    return cb
                if UI is not None:
                    UI.preparar_janelas(['Ativações'] * (not op.get('so_reparos')) + ['Reparos'] * bool(op.get('manut_beta')))

                def rodar_reparos(d_m, ativa_m, ofs_m, modo_base):
                    import manutencao_ativa
                    try:
                        modo_m = modo_base if modo_base in ('teste', 'salvar', 'submeter') else 'salvar'   # 19/11: reparos também submetem
                        olt = None
                        if cfg.get('reparos_sem_troca', True):
                            # 23/11: reparos sem troca de ONT — o serial da ONT do cliente vem do OLT Cloud (precisa da VPN)
                            import olt_cloud
                            olt = olt_cloud.OLTCloud(d_m, cfg, esperar_login, checar_parada)
                            _abrir_olt_antes(olt, 'reparos')
                        rel_m, modo_m, _ = manutencao_ativa.preencher_manutencoes(cfg, d_m, ativa_m, ofs_m, executadas, ate, modo=modo_m, olt=olt,
                                                                                  etapa_cb=lambda st, txt: (etapa(9, st, '[reparos] ' + txt), _janela_prog('Reparos')(st, txt)), checar_parada=checar_parada)
                        nome_m = manutencao_ativa.salvar_relatorio_manutencao(PASTA_RELATORIOS, rel_m, modo_m,
                                                                               os.path.basename(ativacao_ativa.achar_iq09(cfg) or ''))
                        cont_m = Counter(l['Resultado'].split(' (')[0].split(' —')[0] for l in rel_m)
                        res_m['txt'] = ', '.join('%s: %d' % kv for kv in sorted(cont_m.items())) or 'nenhum reparo com troca de ONT Em Preenchimento'
                        res_m['modo'], res_m['nome'] = modo_m, nome_m
                        res_m['rel'] = res_m.get('rel_antes', []) + rel_m
                        log.info('Reparos troca de ONT (Beta): %s — %s', res_m['txt'], nome_m)
                    except Parado:
                        res_m['parado'] = True
                    except Exception as e:
                        log.error('Reparos troca de ONT (Beta) falhou: %s\n%s', e, traceback.format_exc())
                        res_m['erro'] = str(e)[:150]

                # 14/12 (Luiz): inventário do Oracle pelo site CIP Platform — trava ONT repetida em contratos diferentes
                try:
                    import inventario_site
                    etapa(9, 'rodando', 'Lendo o inventário do site (seriais repetidos)…')
                    inventario_site.iniciar(cfg, drv, esperar_login)
                except Parado:
                    raise
                except Exception as e:
                    log.warning('Inventário do site: %s — sigo só com o registro local de seriais.', str(e)[:120])
                d_rep = None
                if op.get('manut_beta') and not op.get('so_reparos') and cfg.get('resolver_reparos_em_paralelo', True):
                    try:
                        etapa(9, 'rodando', 'Abrindo a 2ª janela (reparos)…')
                        d_rep = abrir_chrome(cfg, cfg['pasta_csv'], perfil=PERFIL_CHROME + '_reparos')
                        try:
                            copiar_login_microsoft(drv, d_rep)
                        except Exception:
                            pass
                        ativa_rep = Ativa(d_rep, cfg)
                        ativa_rep.entrar()
                        ofs_rep = OFS(d_rep, cfg)
                        ofs_rep.entrar()
                        import threading
                        th_m = threading.Thread(target=rodar_reparos, args=(d_rep, ativa_rep, ofs_rep, (cfg.get('ativacao_modo') or 'teste').lower()), daemon=True)
                        th_m.start()
                        log.info('Resolver: reparos rodando na 2ª janela, ao mesmo tempo que as ativações.')
                    except Parado:
                        raise
                    except Exception as e:
                        log.warning('Não consegui abrir a 2ª janela para os reparos (%s) — eles rodam depois das ativações, na mesma janela.', str(e)[:120])
                        th_m = None
                if op.get('so_reparos'):
                    # 18/11: "Só os reparos" — pula as ativações e vai direto para o Beta dos reparos
                    modo_atv = (cfg.get('ativacao_modo') or 'teste').lower()
                    arq_iq = os.path.basename(ativacao_ativa.achar_iq09(cfg) or '')
                    txt_atv = 'puladas (só os reparos)'
                    log.info('Resolver: só os reparos — ativações puladas.')
                else:
                    olt_atv = None
                    try:   # 01/12: a Ativação MESH sem troca de ONT pega o serial da ONT do cliente no OLT Cloud
                        import olt_cloud
                        olt_atv = olt_cloud.OLTCloud(drv, cfg, esperar_login, checar_parada)
                        _abrir_olt_antes(olt_atv, 'ativações/MESH')
                    except Exception as e:
                        log.warning('OLT Cloud para a MESH não disponível: %s', e)
                    cfg['_so_mesh'] = bool(op.get('so_mesh'))
                    if cfg['_so_mesh']:
                        log.info('Resolver: só as Ativações MESH.')
                    rel_atv, modo_atv, arq_iq = ativacao_ativa.preencher_ativacoes(cfg, drv, ativa, ofs_atv, executadas, ate,
                                                                                   etapa_cb=lambda st, txt: (etapa(9, st, txt), _janela_prog('Ativações')(st, txt)), checar_parada=checar_parada,
                                                                                   olt=olt_atv)
                    nome_atv = ativacao_ativa.salvar_relatorio_ativacao(PASTA_RELATORIOS, rel_atv, modo_atv, arq_iq)
                    cont_atv = Counter(l['Resultado'].split(' (')[0].split(' —')[0] for l in rel_atv)
                    txt_atv = ', '.join('%s: %d' % kv for kv in sorted(cont_atv.items())) or 'nenhum item Em Preenchimento'
                    resumo.append(('Ativações (%s)' % modo_atv, txt_atv))
                    resumo.append(('Relatório das ativações', nome_atv))
                    log.info('Ativações: %s — %s', txt_atv, nome_atv)
                    etapa(9, 'ok', '%s · modo %s' % (txt_atv, modo_atv))
                # ── BETA (18/11): reparos com troca de ONT nos BMs de Manutenção GPON — só salva, nunca submete ──
                if op.get('manut_beta'):
                    if th_m is None:                      # sem 2ª janela: roda aqui, depois das ativações
                        rodar_reparos(drv, ativa, ofs_atv, modo_atv)
                    else:
                        etapa(9, 'rodando', 'Ativações prontas — esperando a 2ª janela terminar os reparos…')
                        while th_m.is_alive():
                            th_m.join(2)
                            checar_parada()
                        try:
                            d_rep.quit()
                        except Exception:
                            pass
                    if res_m.get('parado'):
                        raise Parado()
                    import relatorio_resolucao
                    if th_m is not None and relatorio_resolucao.janela_caiu(res_m.get('rel')):
                        # 23/11: a 2ª janela do Chrome caiu no meio dos reparos — termina o que faltou aqui, na janela das ativações
                        log.warning('Reparos: a 2ª janela do Chrome caiu — terminando os reparos que faltaram na janela principal.')
                        etapa(9, 'rodando', 'A 2ª janela caiu — terminando os reparos aqui…')
                        bons = [l for l in res_m.get('rel', []) if not relatorio_resolucao.janela_caiu([l, l, l])]
                        res_m.clear()
                        res_m['rel_antes'] = bons
                        rodar_reparos(drv, ativa, ofs_atv, modo_atv)
                        if res_m.get('parado'):
                            raise Parado()
                        feitos = {str(l.get('Item')) for l in res_m.get('rel', [])[len(bons):]}
                        res_m['rel'] = [l for l in bons if str(l.get('Item')) not in feitos] + res_m.get('rel', [])[len(bons):]
                    if res_m.get('erro'):
                        resumo.append(('Reparos troca de ONT — Beta', 'Falhou: %s' % res_m['erro']))
                    elif res_m.get('txt'):
                        resumo.append(('Reparos troca de ONT — Beta (%s)' % res_m['modo'], res_m['txt']))
                        resumo.append(('Relatório dos reparos', res_m['nome']))
                        etapa(9, 'ok', 'Ativações: %s · Reparos (Beta): %s' % (txt_atv, res_m['txt']))
                # 23/11: relatório único da resolução (ativações + reparos) com o motivo de cada item não resolvido — é este que abre no fim
                try:
                    import relatorio_resolucao
                    nome_res = relatorio_resolucao.salvar(PASTA_RELATORIOS, rel_atv if not op.get('so_reparos') else [],
                                                          res_m.get('rel') if op.get('manut_beta') else [], modo_atv)
                    nome = nome_res
                    resumo.append(('Relatório da resolução', os.path.basename(nome_res)))
                    log.info('Relatório da resolução: %s', nome_res)
                except Exception as e:
                    log.warning('Não consegui montar o relatório da resolução: %s', e)
                # 27/11: rodada "só estes itens" é de uma vez só — guarda a lista para a próxima rodada voltar ao normal
                arq_so = os.path.join(r'C:\CIP', 'dados', 'resolver_so_itens.json')
                if os.path.exists(arq_so):
                    try:
                        os.replace(arq_so, arq_so.replace('.json', '_usado_%s.json' % dt.datetime.now().strftime('%Y%m%d_%H%M')))
                        log.info('Resolver: lista "só estes itens" usada — a próxima rodada volta ao normal.')
                    except Exception as e:
                        log.warning('Não consegui guardar a lista resolver_so_itens.json: %s', e)
            except Parado:
                raise
            except Exception as e:
                log.error('Preencher ativações falhou: %s\n%s', e, traceback.format_exc())
                etapa(9, 'erro', str(e)[:120])
                resumo.append(('Ativações', 'Falhou: %s' % str(e)[:150]))
        else:
            etapa(9, 'pulado', 'Desligado')

        # ── 8. Ler boletins → CRM ──
        if op.get('ler_crm', cfg.get('ler_boletins_no_fim', True)):
            try:
                msg = ler_boletins_crm(cfg, drv, ativa)
                resumo.append(('CRM', msg))
            except Parado:
                raise
            except Exception as e:
                log.error('Ler boletins / CRM falhou: %s\n%s', e, traceback.format_exc())
                etapa(10, 'erro', str(e)[:120])
                resumo.append(('CRM', 'Falhou: %s' % str(e)[:150]))
        else:
            etapa(10, 'pulado', 'Desligado')
        return nome, resumo
    finally:
        soltar_trava()
        if drv is not None:
            try:
                drv.quit()
            except Exception:
                pass


# ═══════════════════════════════════════════ tela ═══════════════════════════════════════════
ETAPAS = ['Baixar do OFS os dias que faltam', 'Conferir a visão do OFS (hierarquia, plantão, ausências, rota)', 'Inserir no consolidado e atualizar as tabelas dinâmicas',
          'Pegar as executadas (filtro da tabela dinâmica)', 'Comparar com o Ativa', 'Separar os grupos por polo e tipo',
          'Lançar no Ativa pelo Atlas (lançador próprio)', 'Conferir o que entrou e gerar o relatório',
          'Resolver as ativações e os reparos Em Preenchimento', 'Ler os boletins e entregar a leitura no CRM',
          'Gerar o JSON dos materiais para o K.System']
ETAPAS_CURTAS = ['Baixar do OFS', 'Conferir a visão do OFS', 'Inserir no consolidado', 'Pegar as executadas', 'Comparar com o Ativa',
                 'Separar os grupos', 'Lançar no Ativa', 'Conferir e gerar relatório', 'Resolver atividades', 'Leitura → CRM',
                 'JSON → K.System']
ETAPAS_ESCONDIDAS = {6}   # 14/12: "Separar os grupos" era da ferramenta da CIP
ICONES = {'pendente': '○', 'rodando': '▶', 'ok': '✔', 'aviso': '⚠', 'erro': '✖', 'pulado': '–'}
COR = {'fundo': '#0B1628', 'cartao': '#12233D', 'cartao2': '#172B4A', 'borda': '#23406B', 'texto': '#E8EFF9', 'fraco': '#8FA6C4',
       'azul': '#1E88E5', 'azul2': '#1565C0', 'roxo': '#7C3AED', 'roxo2': '#5B21B6', 'verde': '#16A34A', 'verde2': '#15803D',
       'vermelho': '#DC2626', 'amarelo': '#F59E0B', 'ciano': '#22D3EE'}
CORES_ICONE = {'pendente': COR['fraco'], 'rodando': COR['ciano'], 'ok': '#4ADE80', 'aviso': COR['amarelo'], 'erro': '#F87171', 'pulado': '#5B6E8C'}
# qual botão mexe em quais etapas (as outras ficam "–")
# 14/12: o Atlas lança numa janela só do Chrome; o Resolver usa 2 (ativações e reparos)
NOMES_JANELA = {'Direto': '1. Lançando no Ativa', 'Ativações': '2. Resolvendo ativações', 'Reparos': '2. Resolvendo reparos',
                'CRM': '3. Leitura no CRM', 'KSystem': '4. JSON do K.System'}


def janelas_do_botao(acao):
    """14/12 (Luiz): o quadro "Progresso" mostra as fases que o botão vai rodar, na ordem."""
    return {'resolver': ['Ativações', 'Reparos'], 'ler': ['CRM'], 'inserir': ['Direto'],
            'tudo': ['Direto', 'Ativações', 'Reparos', 'CRM', 'KSystem']}.get(acao, ['Direto'])


ETAPAS_DO_BOTAO = {'inserir': [1, 2, 3, 4, 5, 7, 8], 'ler': [10], 'resolver': [9, 11], 'tudo': [1, 2, 3, 4, 5, 7, 8, 9, 10, 11]}   # 14/12: 'tudo' = botão principal
MODOS_RESOLVER = [('Só testar (não grava)', 'teste'), ('Salvar (eu submeto)', 'salvar'), ('Submeter direto', 'submeter')]


class _HandlerTela(logging.Handler):
    _ui = True

    def __init__(self, fila):
        super().__init__()
        self.fila = fila
        self.setFormatter(logging.Formatter('%(asctime)s  %(message)s', '%H:%M:%S'))

    def emit(self, record):
        try:
            self.fila.put(('log', self.format(record), record.levelno))
        except Exception:
            pass


class App:
    def __init__(self):
        import queue
        import threading
        import tkinter as tk
        from tkinter import ttk, scrolledtext
        self.tk, self.ttk = tk, ttk
        self.fila = queue.Queue()
        self.parar = threading.Event()
        self.pausa = threading.Event()
        self.t_pausa = None
        self.ja_loguei = threading.Event()
        self.cliques_login = 0
        self.auts = set()
        self.ultimo_relatorio = None
        self.rodando = False
        self.raiz = r = tk.Tk()
        r.title('Atlas')
        r.geometry('1280x900')
        r.minsize(1000, 620)
        try:
            r.state('zoomed')   # abre maximizada (Windows)
        except tk.TclError:
            pass
        r.configure(bg=COR['fundo'])
        st = ttk.Style(r)
        try:
            st.theme_use('clam')
        except tk.TclError:
            pass
        st.configure('Orq.Horizontal.TProgressbar', troughcolor=COR['cartao2'], background=COR['ciano'], bordercolor=COR['cartao2'],
                     lightcolor=COR['ciano'], darkcolor=COR['ciano'], thickness=10)
        st.configure('Orq.TCombobox', fieldbackground=COR['cartao2'], background=COR['cartao2'], foreground=COR['texto'], arrowcolor=COR['texto'],
                     bordercolor=COR['borda'], selectbackground=COR['cartao2'], selectforeground=COR['texto'])
        st.map('Orq.TCombobox', fieldbackground=[('readonly', COR['cartao2'])], foreground=[('readonly', COR['texto'])])
        r.option_add('*TCombobox*Listbox.background', COR['cartao2'])
        r.option_add('*TCombobox*Listbox.foreground', COR['texto'])
        r.option_add('*TCombobox*Listbox.selectBackground', COR['azul'])
        F = lambda t, n=10, w='normal': ('Segoe UI', n, w)
        self.F = F
        _cfg_ui = carregar_config()

        def cartao(pai, **kw):
            return tk.Frame(pai, bg=COR['cartao'], highlightbackground=COR['borda'], highlightthickness=1, **kw)

        def lbl(pai, txt, n=10, w='normal', cor=None, bg=None, **kw):
            return tk.Label(pai, text=txt, font=F('', n, w), fg=cor or COR['texto'], bg=bg or pai.cget('bg'), **kw)
        self._lbl = lbl

        # ── topo ──
        topo = tk.Frame(r, bg=COR['fundo'])
        topo.pack(fill=tk.X, padx=18, pady=(8, 2))
        lbl(topo, '🚀', 20).pack(side=tk.LEFT)
        lbl(topo, 'Atlas', 18, 'bold').pack(side=tk.LEFT, padx=(8, 14))
        lbl(topo, 'OFS → Consolidado → Ativa → Automação da CIP (em paralelo) → CRM', 10, cor=COR['fraco']).pack(side=tk.LEFT, pady=(10, 0))
        # ⏱ cronômetro da rodada
        crono = tk.Frame(topo, bg=COR['cartao'], highlightbackground=COR['borda'], highlightthickness=1)
        crono.pack(side=tk.RIGHT)
        lbl(crono, '⏱', 14, bg=COR['cartao']).pack(side=tk.LEFT, padx=(10, 4), pady=2)
        self.lbl_tempo = tk.Label(crono, text='00:00:00', font=('Consolas', 18, 'bold'), fg=COR['texto'], bg=COR['cartao'])
        self.lbl_tempo.pack(side=tk.LEFT, pady=2)
        self.lbl_tempo_info = tk.Label(crono, text='parado', font=F('', 8), fg=COR['fraco'], bg=COR['cartao'], width=16, anchor='w')
        self.lbl_tempo_info.pack(side=tk.LEFT, padx=(8, 4))
        self.lbl_eta = tk.Label(crono, text='', font=F('', 10, 'bold'), fg=COR['amarelo'], bg=COR['cartao'], anchor='w')
        self.lbl_eta.pack(side=tk.LEFT, padx=(4, 10))
        self.t0 = None
        self.eta = None   # {'total', 'n_jan', 't0', 'base', 'atual': {janela: feitos no grupo}, 'tam': {janela: tamanho do grupo}}

        # ── configurações ──
        cf = cartao(r)
        cf.pack(fill=tk.X, padx=18, pady=4)
        tk.Frame(cf, bg=COR['azul'], width=4).pack(side=tk.LEFT, fill=tk.Y)
        cin = tk.Frame(cf, bg=COR['cartao'])
        cin.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=14, pady=6)
        lbl(cin, 'Trabalhar até o dia:', 10).grid(row=1, column=0, sticky='w')
        self.var_dia = tk.StringVar(value=(dt.date.today() - dt.timedelta(days=1)).strftime('%d/%m/%Y'))
        tk.Entry(cin, textvariable=self.var_dia, width=12, font=F('', 11), bg=COR['cartao2'], fg=COR['texto'], insertbackground=COR['texto'],
                 relief=tk.FLAT, highlightthickness=1, highlightbackground=COR['borda'], highlightcolor=COR['azul']).grid(row=1, column=1, sticky='w', padx=(8, 24), ipady=4)
        self.var_conferir = tk.BooleanVar(value=False)
        self.var_ofs = tk.BooleanVar(value=True)
        self.var_cons = tk.BooleanVar(value=True)
        self.var_crm = tk.BooleanVar(value=False)   # o CRM agora é o botão "Ler Atividades"
        self.var_atv = tk.BooleanVar(value=False)   # as ativações agora são o botão "Resolver Atividades"

        def caixa(txt, var, col):
            tk.Checkbutton(cin, text=txt, variable=var, font=F('', 10), fg=COR['texto'], bg=COR['cartao'], selectcolor=COR['cartao2'],
                           activebackground=COR['cartao'], activeforeground=COR['texto'], highlightthickness=0, bd=0).grid(row=1, column=col, sticky='w', padx=8)
        caixa('Só conferir (não lança)', self.var_conferir, 2)
        self.var_so_cons = tk.BooleanVar(value=False)
        caixa('Só montar o consolidado (não entra no Ativa)', self.var_so_cons, 3)
        # 19/11: o lançador direto (Corporativo, MESH e Rem. Interno) virou padrão — a caixinha Beta saiu
        self.var_beta = tk.BooleanVar(value=True)
        self.var_beta_manut = tk.BooleanVar(value=False)
        tk.Checkbutton(cin, text='🧪 Beta: no Resolver, preencher também os reparos com troca de ONT (só salva, não submete)', variable=self.var_beta_manut,
                       font=F('', 10, 'bold'), fg=COR['amarelo'], bg=COR['cartao'], selectcolor=COR['cartao2'], activebackground=COR['cartao'],
                       activeforeground=COR['amarelo'], highlightthickness=0, bd=0).grid(row=3, column=0, columnspan=4, sticky='w', pady=(2, 0))
        self.var_so_reparos = tk.BooleanVar(value=False)
        tk.Checkbutton(cin, text='Só os reparos (pula as ativações)', variable=self.var_so_reparos, font=F('', 10),
                       fg=COR['texto'], bg=COR['cartao'], selectcolor=COR['cartao2'], activebackground=COR['cartao'],
                       activeforeground=COR['texto'], highlightthickness=0, bd=0).grid(row=3, column=4, sticky='w', padx=8, pady=(2, 0))

        # ── os 3 botões ──
        bts = tk.Frame(r, bg=COR['fundo'])
        bts.pack(fill=tk.X, padx=18, pady=6)
        self.botoes = []

        def botao(ic, titulo, sub, cor, cor2, cmd):
            b = tk.Frame(bts, bg=cor, cursor='hand2', highlightthickness=1, highlightbackground=cor2)
            b.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10), ipady=4)
            a1 = tk.Label(b, text=ic, font=F('', 26, 'bold'), fg='white', bg=cor)
            a1.pack(side=tk.LEFT, padx=(18, 10), pady=4)
            tx = tk.Frame(b, bg=cor)
            tx.pack(side=tk.LEFT, pady=4)
            a2 = tk.Label(tx, text=titulo, font=F('', 14, 'bold'), fg='white', bg=cor, anchor='w')
            a2.pack(anchor='w')
            a3 = tk.Label(tx, text=sub, font=F('', 9), fg='#E5EDFF', bg=cor, anchor='w')
            a3.pack(anchor='w')
            partes = [b, a1, tx, a2, a3]
            info = {'partes': partes, 'cor': cor, 'cor2': cor2, 'cmd': cmd, 'ativo': True}

            def pinta(c):
                for w in partes:
                    w.configure(bg=c)

            def entrar(_e):
                if info['ativo']:
                    pinta(cor2)

            def sair(_e):
                pinta(cor if info['ativo'] else '#3A4A63')

            def clicar(_e):
                if info['ativo']:
                    cmd()
            for w in partes:
                w.bind('<Enter>', entrar)
                w.bind('<Leave>', sair)
                w.bind('<Button-1>', clicar)
            info['pinta'] = pinta
            self.botoes.append(info)
            return info
        botao('▶', 'Inserir Atividades', 'OFS → consolidado → lança pela CIP → confere', COR['azul'], COR['azul2'], lambda: self.iniciar('inserir'))
        botao('✔', 'Resolver Atividades', 'Preenche as ativações Em Preenchimento', COR['verde'], COR['verde2'], lambda: self.iniciar('resolver'))
        botao('📖', 'Ler Atividades', 'Lê os boletins do Ativa e envia ao CRM', COR['roxo'], COR['roxo2'], lambda: self.iniciar('ler'))
        lado = tk.Frame(cf, bg=COR['cartao'])
        lado.pack(side=tk.RIGHT, padx=12, pady=6)

        def bt_peq(txt, cmd, cor=None):
            b = tk.Button(lado, text=txt, command=cmd, font=F('', 10, 'bold'), fg='white', bg=cor or COR['cartao2'], activebackground=COR['borda'],
                          activeforeground='white', relief=tk.FLAT, bd=0, padx=12, pady=5, cursor='hand2', disabledforeground='#6B7C96')
            b.pack(side=tk.LEFT, padx=4)
            return b
        self.bt_pausa = bt_peq('⏸  Pausar', self.alternar_pausa, COR['amarelo'])
        self.bt_pausa.configure(state=tk.DISABLED, bg='#3A4A63', fg='white')
        self.bt_parar = bt_peq('■  Parar', self.pedir_parada, COR['vermelho'])
        self.bt_parar.configure(state=tk.DISABLED, bg='#3A4A63')
        self.bt_iq09 = bt_peq('📦  IQ09', self.atualizar_iq09)
        bt_peq('📂  Relatórios', lambda: os.startfile(PASTA_RELATORIOS) if os.path.isdir(PASTA_RELATORIOS) else None)
        bt_peq('🔓  Destravar', self.liberar)
        self.raiz.after(500, self._mostrar_iq09)
        # erro dentro de um botão não some calado: vai para o log
        self.raiz.report_callback_exception = lambda et, ev, tb: log.error('Erro na tela: %s\n%s', ev, ''.join(traceback.format_exception(et, ev, tb)))

        # ── faixa de login ──
        self.banner = tk.Frame(r, bg='#3D2E05', highlightbackground=COR['amarelo'], highlightthickness=1)
        self.banner_txt = tk.Label(self.banner, bg='#3D2E05', fg='#FDE68A', font=F('', 11, 'bold'), justify=tk.LEFT, wraplength=900, anchor='w')
        self.banner_txt.pack(side=tk.LEFT, padx=12, pady=8, fill=tk.X, expand=True)
        self.bt_loguei = tk.Button(self.banner, text='OK — já estou logado', command=self._clicou_login, font=F('', 10, 'bold'), fg='#1F1600',
                                   bg=COR['amarelo'], activebackground='#D97706', relief=tk.FLAT, padx=12, pady=4, cursor='hand2')
        self.bt_loguei.pack(side=tk.RIGHT, padx=12)
        self._depois_banner = bts

        # ── números: faixa fina embaixo dos botões ──
        numf = tk.Frame(r, bg=COR['fundo'])
        numf.pack(fill=tk.X, padx=18, pady=(2, 4))
        self.nums = {}
        cartoes = [('Executadas', '✔', '#60A5FA'), ('Já no Ativa', '☑', '#4ADE80'), ('Faltando', '⚠', '#C084FC'),
                   ('Lançadas pela CIP', '▲', COR['amarelo']), ('Erros da CIP', '✖', '#F87171'), ('Lançadas (conferido)', '🔗', COR['ciano'])]
        for i, (nome, ic, cor) in enumerate(cartoes):
            numf.grid_columnconfigure(i, weight=1, uniform='num')
            c = tk.Frame(numf, bg=COR['cartao'], highlightbackground=COR['borda'], highlightthickness=1)
            c.grid(row=0, column=i, padx=(0 if i == 0 else 8, 0), sticky='nsew')
            tk.Label(c, text=ic, font=F('', 15, 'bold'), fg=cor, bg=COR['cartao'], width=2).pack(side=tk.LEFT, padx=(8, 4), pady=4)
            t = tk.Frame(c, bg=COR['cartao'])
            t.pack(side=tk.LEFT, padx=(0, 8), pady=2)
            tk.Label(t, text='Conferidas no Ativa' if nome == 'Lançadas (conferido)' else nome, font=F('', 8), fg=COR['fraco'], bg=COR['cartao'], anchor='w').pack(anchor='w')
            v = tk.Label(t, text='—', font=F('', 14, 'bold'), fg=COR['texto'], bg=COR['cartao'], anchor='w')
            v.pack(anchor='w')
            self.nums[nome] = v

        # ── meio: etapas (esquerda) + janelas da CIP (direita) ──
        meio = tk.Frame(r, bg=COR['fundo'])
        meio.pack(fill=tk.BOTH, expand=True, padx=18, pady=4)
        self._meio = meio
        meio.grid_columnconfigure(0, weight=5, uniform='meio')
        meio.grid_columnconfigure(1, weight=6, uniform='meio')
        meio.grid_rowconfigure(0, weight=1)
        etf = cartao(meio)
        etf.grid(row=0, column=0, sticky='nsew', padx=(0, 10))
        lbl(etf, '  Etapas', 12, 'bold').grid(row=0, column=0, columnspan=3, sticky='w', padx=8, pady=(6, 2))
        self.lbl_et = []
        for i, nome in enumerate(ETAPAS, 1):
            ic = tk.Label(etf, text=ICONES['pendente'], fg=CORES_ICONE['pendente'], bg=COR['cartao'], font=F('', 11, 'bold'), width=2)
            ic.grid(row=i, column=0, sticky='w', padx=(10, 2), pady=1)
            nm = lbl(etf, '%d. %s' % (i, ETAPAS_CURTAS[i - 1]), 9, anchor='w')
            nm.grid(row=i, column=1, sticky='w')
            dl = lbl(etf, '', 8, cor=COR['fraco'], anchor='w')
            dl.grid(row=i, column=2, sticky='w', padx=(8, 6))
            self.lbl_et.append((ic, dl))
        etf.grid_columnconfigure(2, weight=1)

        self.cipf = cartao(meio)
        self.cipf.grid(row=0, column=1, sticky='nsew')
        cab = tk.Frame(self.cipf, bg=COR['cartao'])
        cab.pack(fill=tk.X, padx=12, pady=(6, 2))
        lbl(cab, 'Automação da CIP', 12, 'bold').pack(side=tk.LEFT)
        lbl(cab, '  o Chrome que o Atlas está usando', 9, cor=COR['ciano']).pack(side=tk.LEFT)
        self.lbl_exec = lbl(cab, '', 10, 'bold', cor='#4ADE80')
        self.lbl_exec.pack(side=tk.RIGHT)
        # lista com rolagem (com 9 janelas não corta)
        wrap = tk.Frame(self.cipf, bg=COR['cartao'])
        wrap.pack(fill=tk.BOTH, expand=True, padx=6, pady=(2, 6))
        cv = tk.Canvas(wrap, bg=COR['cartao'], highlightthickness=0, bd=0)
        sb = tk.Scrollbar(wrap, orient=tk.VERTICAL, command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.grade_cip = tk.Frame(cv, bg=COR['cartao'])
        jan = cv.create_window((0, 0), window=self.grade_cip, anchor='nw')
        self.grade_cip.bind('<Configure>', lambda e: cv.configure(scrollregion=cv.bbox('all')))
        cv.bind('<Configure>', lambda e: cv.itemconfigure(jan, width=e.width))
        cv.bind_all('<MouseWheel>', lambda e: cv.yview_scroll(int(-e.delta / 120), 'units') if str(e.widget).startswith(str(cv)) else None)
        self.linhas_cip = {}
        self._montar_janelas(janelas_do_botao('tudo'))   # 14/12: não mostra mais as 3 janelas da CIP

        # ── log ──
        logf = cartao(r)
        logf.pack(fill=tk.X, padx=18, pady=(4, 2), side=tk.BOTTOM, before=self._meio)
        lbl(logf, '  Log de execução', 10, 'bold', cor=COR['fraco']).pack(anchor='w', padx=6, pady=(4, 0))
        self.txt = scrolledtext.ScrolledText(logf, height=4, font=('Consolas', 9), bg='#08101E', fg='#C7D4E8', insertbackground='white',
                                             relief=tk.FLAT, bd=0, state=tk.DISABLED)
        self.txt.pack(fill=tk.BOTH, expand=True, padx=6, pady=(2, 6))
        self.txt.tag_config('warn', foreground='#FBBF24')
        self.txt.tag_config('err', foreground='#F87171')
        self.status = tk.Label(r, text='Pronto. Escolha o que fazer: Inserir, Resolver ou Ler.', font=F('', 9), fg=COR['fraco'], bg=COR['fundo'], anchor='w')
        self.status.pack(fill=tk.X, padx=18, pady=(0, 6), side=tk.BOTTOM, before=logf)

        h = _HandlerTela(self.fila)
        log.addHandler(h)
        log.setLevel(logging.INFO)
        r.protocol('WM_DELETE_WINDOW', self.fechar)
        r.after(150, self._bombear)

    def _montar_janelas(self, chaves):
        tk = self.tk
        for w in self.grade_cip.winfo_children():
            w.destroy()
        self.linhas_cip = {}
        self.grade_cip.grid_columnconfigure(0, weight=1)
        for i, ch in enumerate(chaves):
            c = tk.Frame(self.grade_cip, bg=COR['cartao2'], highlightbackground=COR['borda'], highlightthickness=1)
            c.grid(row=i, column=0, padx=4, pady=3, sticky='ew')
            c.grid_columnconfigure(2, weight=1)
            bolinha = tk.Label(c, text='●', font=self.F('', 12, 'bold'), fg='#5B6E8C', bg=COR['cartao2'])
            bolinha.grid(row=0, column=0, rowspan=2, padx=(8, 4))
            tk.Label(c, text=('Janela %s' % ch[1:]) if re.match(r'J\d+$', ch) else NOMES_JANELA.get(ch, ch), font=self.F('', 10, 'bold'), fg=COR['texto'], bg=COR['cartao2']).grid(row=0, column=1, sticky='w')
            g = tk.Label(c, text='Aguardando…', font=self.F('', 10), fg=COR['fraco'], bg=COR['cartao2'], anchor='w')
            g.grid(row=0, column=2, sticky='ew', padx=(10, 6))
            pct = tk.Label(c, text='0%', font=self.F('', 11, 'bold'), fg=COR['texto'], bg=COR['cartao2'], width=5, anchor='e')
            pct.grid(row=0, column=3, padx=(0, 10))
            pb = self.ttk.Progressbar(c, mode='determinate', style='Orq.Horizontal.TProgressbar')
            pb.grid(row=1, column=1, columnspan=3, sticky='ew', padx=(0, 10), pady=(2, 1))
            cl = tk.Label(c, text='', font=self.F('', 8), fg=COR['fraco'], bg=COR['cartao2'], anchor='w')
            cl.grid(row=2, column=1, columnspan=3, sticky='ew', padx=(0, 10), pady=(0, 4))
            self.linhas_cip[ch] = {'grupo': g, 'pb': pb, 'cip': cl, 'titulo': '', 'pct': pct, 'bola': bolinha}

    # ── chamadas vindas da thread de trabalho (só colocam na fila) ──
    def preparar_janelas(self, chaves):
        self.fila.put(('janelas', list(chaves)))

    def etapa(self, n, estado, detalhe=''):
        self.fila.put(('etapa', n, estado, detalhe))

    def contador(self, nome, valor):
        self.fila.put(('num', nome, valor))

    def grupo(self, polo, txt):
        self.fila.put(('grupo', polo, txt))

    def status_cip(self, polo, msg):
        self.fila.put(('cip', polo, msg))

    def progresso(self, polo, a, t):
        self.fila.put(('pb', polo, a, t))

    def _clicou_login(self):
        self.cliques_login += 1
        self.ja_loguei.set()

    def pedir_login(self, sistema, instrucao):
        self.ja_loguei.clear()
        self.fila.put(('banner', '🔑  Faça o login no %s na janela do Chrome do orquestrador. %s\nQuando estiver logado, clique em "OK — já estou logado" (se eu perceber antes, sigo sozinho).' % (sistema, instrucao)))

    def login_ok(self):
        self.fila.put(('banner', None))

    def mensagem(self, titulo, msg):
        import threading
        ev = threading.Event()
        self.fila.put(('msg', titulo, msg, ev))
        ev.wait()

    def confirmar(self, titulo, msg):
        import threading
        ev, res = threading.Event(), {}
        self.fila.put(('ask', titulo, msg, ev, res))
        ev.wait()
        return res.get('r', False)

    def pedir_senha(self, titulo, msg):
        """15/12: janelinha com campo de senha (●●●). Devolve o texto ou '' se cancelar."""
        import threading
        ev, res = threading.Event(), {}
        self.fila.put(('senha', titulo, msg, ev, res))
        ev.wait()
        return res.get('r') or ''

    # ── laço da tela ──
    def _bombear(self):
        import queue
        from tkinter import messagebox
        tk = self.tk
        try:
            while True:
                it = self.fila.get_nowait()
                tipo = it[0]
                if tipo == 'log':
                    self.txt.configure(state=tk.NORMAL)
                    tag = 'err' if it[2] >= logging.ERROR else ('warn' if it[2] >= logging.WARNING else None)
                    self.txt.insert(tk.END, it[1] + '\n', tag)
                    self.txt.see(tk.END)
                    self.txt.configure(state=tk.DISABLED)
                    self.status.configure(text=it[1][10:160])
                elif tipo == 'etapa':
                    ic, dl = self.lbl_et[it[1] - 1]
                    ic.configure(text=ICONES.get(it[2], '?'), fg=CORES_ICONE.get(it[2], COR['texto']))
                    dl.configure(text=str(it[3])[:60], fg=CORES_ICONE.get(it[2], COR['fraco']) if it[2] in ('erro', 'aviso') else COR['fraco'])
                elif tipo == 'num':
                    if it[1] in self.nums:
                        self.nums[it[1]].configure(text=str(it[2]))
                elif tipo == 'janelas':
                    if not set(it[1]) <= set(self.linhas_cip):   # 14/12: fase que já está no quadro não é redesenhada
                        self._montar_janelas(it[1])
                elif tipo == 'plano':
                    self.eta = {'total': it[1], 'n_jan': max(1, it[2]), 't0': time.time(), 'base': 0, 'atual': {}, 'tam': {}, 'ini': {}}
                elif tipo == 'plano_fim':
                    if self.eta:
                        self.lbl_eta.configure(text='lançamento: %s' % self._fmt_tempo(time.time() - self.eta['t0']), fg='#4ADE80')
                    self.eta = None
                elif tipo in ('grupo', 'cip', 'pb'):
                    if self.eta is not None and tipo == 'grupo':
                        e = self.eta   # janela pegou outro grupo: o anterior conta como feito
                        e['base'] += e['tam'].pop(it[1], 0) if 'terminou' not in it[2].lower() else e['tam'].pop(it[1], 0)
                        e['atual'][it[1]] = 0
                        e['ini'][it[1]] = time.time()
                        m = re.search(r'—\s*(\d+) atividade', it[2])
                        if m:
                            e['tam'][it[1]] = int(m.group(1))
                    elif self.eta is not None and tipo == 'pb':
                        self.eta['atual'][it[1]] = it[2]
                        if it[3]:
                            self.eta['tam'][it[1]] = it[3]
                    ln = self.linhas_cip.get(it[1])
                    if ln is None:
                        pass
                    elif tipo == 'grupo':
                        ln['titulo'] = it[2].replace(it[1] + ' / ', '', 1)
                        ln['grupo'].configure(text=ln['titulo'], fg=COR['texto'])
                        ln['pb'].configure(value=0, maximum=1)
                        terminou = 'terminou' in ln['titulo'].lower()
                        ln['bola'].configure(fg='#4ADE80' if terminou else COR['ciano'])
                        if terminou:
                            ln['pct'].configure(text='100%')
                            ln['pb'].configure(value=1, maximum=1)
                    elif tipo == 'cip':
                        ln['cip'].configure(text=str(it[2])[:80])
                    else:
                        ln['pb'].configure(maximum=max(1, it[3]), value=it[2])
                        ln['pct'].configure(text='%d%%' % (100 * it[2] // max(1, it[3])))
                        ln['grupo'].configure(text='%s  ·  %d de %d' % (ln['titulo'], it[2], it[3]))
                elif tipo == 'banner':
                    if it[1]:
                        self.banner_txt.configure(text=it[1])
                        self.banner.pack(fill=tk.X, padx=18, pady=4, after=self._depois_banner)
                        self.raiz.deiconify()
                        self.raiz.lift()
                    else:
                        self.banner.pack_forget()
                elif tipo == 'msg':
                    messagebox.showinfo(it[1], it[2], parent=self.raiz)
                    it[3].set()
                elif tipo == 'ask':
                    it[4]['r'] = messagebox.askyesno(it[1], it[2], parent=self.raiz)
                    it[3].set()
                elif tipo == 'senha':
                    try:
                        from tkinter import simpledialog
                        try:
                            self.raiz.deiconify()
                            self.raiz.lift()
                        except Exception:
                            pass
                        it[4]['r'] = simpledialog.askstring(it[1], it[2], show='●', parent=self.raiz)
                    finally:
                        it[3].set()
                elif tipo == 'fim':
                    self._terminou(*it[1:])
        except queue.Empty:
            pass
        self.raiz.after(150, self._bombear)

    @staticmethod
    def _fmt_tempo(seg):
        seg = int(max(0, seg))
        return '%02d:%02d:%02d' % (seg // 3600, seg % 3600 // 60, seg % 60)

    def _tick(self):
        if self.rodando and self.t0:
            self.lbl_tempo.configure(text=self._fmt_tempo(time.time() - self.t0), fg='#4ADE80')
            e = self.eta
            if self.pausa.is_set():
                self.lbl_eta.configure(text='⏸ PAUSADO há %s' % self._fmt_tempo(time.time() - (self.t_pausa or time.time())), fg=COR['amarelo'])
                e = None
            if e:
                feitos = min(e['total'], e['base'] + sum(e['atual'].values()))
                passou = time.time() - e['t0']
                if feitos >= 3 and passou > 20:
                    # ritmo real: cada janela no seu ritmo; vale a que terminar por último (e o que ainda está na fila)
                    agora = time.time()
                    ritmo_total = feitos / passou
                    fila = max(0, e['total'] - e['base'] - sum(e['tam'].values()))
                    por_janela = []
                    for jn, tam in e['tam'].items():
                        f = e['atual'].get(jn, 0)
                        dt_j = agora - e['ini'].get(jn, e['t0'])
                        r = f / dt_j if f and dt_j > 5 else ritmo_total / e['n_jan']
                        por_janela.append((tam - f) / r if r > 0 else 0)
                    falta = max(por_janela + [0])
                    if fila and ritmo_total > 0:
                        falta = max(falta, (e['total'] - feitos) / ritmo_total)
                    txt = 'faltam ~%s' % self._fmt_tempo(falta)
                else:
                    falta = e['total'] * 35 / e['n_jan'] - passou         # chute inicial: ~35 s por atividade por janela
                    txt = 'faltam ~%s (estimativa)' % self._fmt_tempo(max(0, falta))
                fim = time.strftime('%H:%M', time.localtime(time.time() + max(0, falta)))
                self.lbl_eta.configure(text='%s · %d de %d · fim %s' % (txt, feitos, e['total'], fim), fg=COR['amarelo'])
            self.raiz.after(1000, self._tick)

    def _travar_botoes(self, rodando):
        tk = self.tk
        for b in self.botoes:
            b['ativo'] = not rodando
            b['pinta'](b['cor'] if not rodando else '#3A4A63')
        self.bt_parar.configure(state=tk.NORMAL if rodando else tk.DISABLED, bg=COR['vermelho'] if rodando else '#3A4A63')
        self.pausa.clear()
        self.bt_pausa.configure(text='⏸  Pausar', state=tk.NORMAL if rodando else tk.DISABLED,
                                bg=COR['amarelo'] if rodando else '#3A4A63', fg='#1F1600' if rodando else 'white')
        self.lbl_exec.configure(text='●  Em execução…' if rodando else '')

    # ── botões ──
    def iniciar(self, acao='inserir'):
        from tkinter import messagebox
        import threading
        if self.rodando:
            return
        try:
            ate = dt.datetime.strptime(self.var_dia.get().strip(), '%d/%m/%Y').date()
        except ValueError:
            messagebox.showerror('Data', 'Use o formato DD/MM/AAAA.', parent=self.raiz)
            return
        modo = None
        if acao in ('resolver', 'tudo'):
            if not self._conferir_iq09_antes():
                return
            modo = self._perguntar_modo()
            if not modo:
                return
        self.parar.clear()
        self.rodando = True
        self._travar_botoes(True)
        self.t0 = time.time()
        self.lbl_tempo_info.configure(text='começou %s' % time.strftime('%H:%M'))
        self.eta = None
        self.lbl_eta.configure(text='')
        self._tick()
        usadas = set(ETAPAS_DO_BOTAO[acao])
        for i, (ic, dl) in enumerate(self.lbl_et, 1):
            est = 'pendente' if i in usadas else 'pulado'
            ic.configure(text=ICONES[est], fg=CORES_ICONE[est])
            dl.configure(text='')
        if acao != 'ler':
            for v in self.nums.values():
                v.configure(text='—')
        self._montar_janelas(janelas_do_botao(acao))   # 14/12
        for ln in self.linhas_cip.values():
            ln['grupo'].configure(text='Aguardando…', fg=COR['fraco'])
            ln['cip'].configure(text='')
            ln['pb'].configure(value=0)
            ln['pct'].configure(text='0%')
        if acao == 'inserir':
            op = {'ate': ate, 'so_conferir': self.var_conferir.get(), 'sem_ofs': False, 'sem_consolidado': False,
                  'confirmar': True, 'ler_crm': False, 'ativacao': False, 'so_consolidado': self.var_so_cons.get(),
                  'beta_manuais': True, 'com_rem': self._com_rem()}
            if self.var_so_cons.get():
                usadas = {1, 2, 3}
                for i, (ic, dl) in enumerate(self.lbl_et, 1):
                    est = 'pendente' if i in usadas else 'pulado'
                    ic.configure(text=ICONES[est], fg=CORES_ICONE[est])
        elif acao == 'resolver':
            op = {'ate': ate, 'so_ativacao': True, 'ativacao_modo': modo, 'confirmar': False,
                  'manut_beta': not (getattr(self, 'var_so_mesh', None) is not None and self.var_so_mesh.get()),
                  'so_mesh': getattr(self, 'var_so_mesh', None) is not None and self.var_so_mesh.get(),   # 01/12: só as Ativações MESH
                  'so_reparos': self.var_so_reparos.get() and not (getattr(self, 'var_so_mesh', None) is not None and self.var_so_mesh.get()),
                  'conferir_tudo': getattr(self, 'var_conferir_tudo', None) is not None and self.var_conferir_tudo.get(),
                  'exportar_ksystem': getattr(self, 'var_exp_ks', None) is not None and self.var_exp_ks.get(), 'com_rem': self._com_rem()}   # 10/12: só exporta o JSON do K.System   # 23/11: o Resolver sempre faz ativações E reparos
        elif acao == 'tudo':
            # 14/12 (Luiz): botão principal — insere, resolve, entrega a leitura no CRM e gera o JSON do K.System, nessa ordem
            so_mesh = getattr(self, 'var_so_mesh', None) is not None and self.var_so_mesh.get()
            op = {'tudo': True,
                  'inserir': {'ate': ate, 'so_conferir': self.var_conferir.get(), 'sem_ofs': False, 'sem_consolidado': False,
                              'confirmar': True, 'ler_crm': False, 'ativacao': False, 'so_consolidado': self.var_so_cons.get(),
                              'beta_manuais': True, 'com_rem': self._com_rem()},
                  'resolver': {'ate': ate, 'so_ativacao': True, 'ativacao_modo': modo, 'confirmar': False,
                               'manut_beta': not so_mesh, 'so_mesh': so_mesh,
                               'so_reparos': self.var_so_reparos.get() and not so_mesh,
                               'conferir_tudo': getattr(self, 'var_conferir_tudo', None) is not None and self.var_conferir_tudo.get(),
                               'exportar_ksystem': False, 'com_rem': self._com_rem()},
                  'ksystem': {'ate': ate, 'so_ativacao': True, 'confirmar': False, 'exportar_ksystem': True}}
        else:
            op = {'so_crm': True}
        threading.Thread(target=self._trabalho, args=(op,), daemon=True).start()

    # ── IQ09 (chega toda semana) ──
    def _mostrar_iq09(self):
        """Mostra no botão a data da IQ09 em uso; fica vermelho se tiver mais de 7 dias (ou se não tiver nenhuma)."""
        try:
            import ativacao_ativa
            p, d, dias = ativacao_ativa.info_iq09(carregar_config())
        except Exception:
            p, d, dias = None, None, None
        if not p:
            self.bt_iq09.configure(text='📦  IQ09: nenhuma', bg=COR['vermelho'])
        else:
            velha = dias > ativacao_ativa.DIAS_IQ09_VELHA
            self.bt_iq09.configure(text='📦  IQ09 de %s' % d.strftime('%d/%m') + (' (%d dias)' % dias if velha else ''),
                                   bg=COR['vermelho'] if velha else COR['cartao2'])
        return p, d, dias

    def atualizar_iq09(self):
        """Escolhe a IQ09 nova (Downloads, e-mail salvo etc.) e copia para a pasta IQ09 do orquestrador."""
        from tkinter import filedialog, messagebox
        import ativacao_ativa
        arq = filedialog.askopenfilename(parent=self.raiz, title='Escolha a IQ09 desta semana',
                                         initialdir=os.path.join(os.path.expanduser('~'), 'Downloads'),
                                         filetypes=[('Excel', '*.xlsx'), ('Todos', '*.*')])
        if not arq:
            return False
        try:
            dest = ativacao_ativa.instalar_iq09(arq)
        except Exception as e:
            messagebox.showerror('IQ09', str(e), parent=self.raiz)
            return False
        self._mostrar_iq09()
        messagebox.showinfo('IQ09', 'IQ09 atualizada!\n\n%s\n\nO Resolver Atividades vai usar esta a partir de agora.' % os.path.basename(dest), parent=self.raiz)
        return True

    def _conferir_iq09_antes(self):
        """Antes do Resolver: sem IQ09 ou IQ09 com mais de 7 dias → pergunta se quer atualizar. -> False se for para cancelar."""
        from tkinter import messagebox
        import ativacao_ativa
        p, d, dias = self._mostrar_iq09()
        if not p:
            if messagebox.askyesno('IQ09', 'Não achei nenhuma IQ09.\n\nQuer escolher o arquivo agora?', parent=self.raiz):
                return self.atualizar_iq09()
            return False
        if dias > ativacao_ativa.DIAS_IQ09_VELHA:
            r = messagebox.askyesnocancel('IQ09 antiga', 'A IQ09 em uso é de %s (%d dias).\n\nSim = escolher a IQ09 nova agora\nNão = seguir com esta mesmo\nCancelar = não rodar'
                                          % (d.strftime('%d/%m/%Y'), dias), parent=self.raiz)
            if r is None:
                return False
            if r:
                return self.atualizar_iq09()
        return True

    def _menu_relatorios(self):
        """11/12: lista o ÚLTIMO arquivo de cada tipo (K.System, resolução, ativações, reparos, inserir) para abrir ou baixar."""
        ctk, FT = self.ctk, self.FT
        try:
            limpar_relatorios()
        except Exception:
            pass
        d = ctk.CTkToplevel(self.raiz, fg_color=PAL['cartao'])
        d.title('Relatórios')
        d.resizable(False, False)
        d.transient(self.raiz)
        self._lbl(d, 'Últimos relatórios do Atlas', 15, 'bold').pack(padx=22, pady=(18, 2), anchor='w')
        self._lbl(d, 'Fica guardado só o último de cada tipo. "Baixar" copia para a pasta Downloads e mostra o arquivo.', 12,
                  cor=PAL['fraco']).pack(padx=22, pady=(0, 8), anchor='w')
        downloads = os.path.join(os.path.expanduser('~'), 'Downloads')

        def baixar(p):
            try:
                os.makedirs(downloads, exist_ok=True)
                dest = os.path.join(downloads, os.path.basename(p))
                shutil.copy2(p, dest)
                import subprocess
                subprocess.Popen(['explorer', '/select,', dest])
                log.info('Relatório copiado para Downloads: %s', dest)
            except Exception as e:
                log.warning('Não consegui copiar %s para Downloads: %s', p, e)

        for titulo, pref, exts in TIPOS_RELATORIO:
            p = ultimo_relatorio(pref, exts)
            linha = ctk.CTkFrame(d, fg_color='transparent')
            linha.pack(fill='x', padx=22, pady=3)
            if p:
                quando = dt.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%d/%m %H:%M')
                sub = '%s  ·  %s' % (os.path.basename(p), quando)
            else:
                sub = 'ainda não tem'
            caixa = ctk.CTkFrame(linha, fg_color='transparent')
            caixa.pack(side='left', fill='x', expand=True)
            self._lbl(caixa, titulo, 13, 'bold').pack(anchor='w')
            self._lbl(caixa, sub, 11, cor=PAL['fraco']).pack(anchor='w')
            est = 'normal' if p else 'disabled'
            ctk.CTkButton(linha, text='Baixar', width=80, height=30, font=FT(12), state=est, fg_color=PAL['azul'],
                          hover_color=PAL['azul2'], command=lambda p=p: baixar(p)).pack(side='right', padx=(6, 0))
            ctk.CTkButton(linha, text='Abrir', width=70, height=30, font=FT(12), state=est, fg_color=PAL['cartao'],
                          hover_color=PAL['neutro'], text_color=PAL['texto'], border_width=1, border_color=PAL['borda'],
                          command=lambda p=p: os.startfile(p)).pack(side='right')
        rod = ctk.CTkFrame(d, fg_color='transparent')
        rod.pack(fill='x', padx=22, pady=(12, 16))
        ctk.CTkButton(rod, text='Abrir a pasta', width=120, height=30, font=FT(12), fg_color='transparent', hover_color=PAL['neutro'],
                      text_color=PAL['fraco'], command=lambda: os.startfile(PASTA_RELATORIOS) if os.path.isdir(PASTA_RELATORIOS) else None).pack(side='left')
        ctk.CTkButton(rod, text='Fechar', width=100, height=30, font=FT(12), fg_color=PAL['azul'], hover_color=PAL['azul2'],
                      command=d.destroy).pack(side='right')
        d.update_idletasks()
        x = self.raiz.winfo_rootx() + (self.raiz.winfo_width() - d.winfo_width()) // 2
        d.geometry('+%d+%d' % (max(0, x), max(0, self.raiz.winfo_rooty() + 120)))
        _trazer_para_frente(d)

    def _perguntar_modo(self):
        """Janelinha do botão Resolver: escolhe como preencher as ativações. Devolve 'teste' / 'salvar' / 'submeter' ou None."""
        tk = self.tk
        res = {'v': None}
        d = tk.Toplevel(self.raiz)
        d.title('Resolver Atividades')
        d.configure(bg=COR['cartao'])
        d.resizable(False, False)
        d.transient(self.raiz)
        tk.Label(d, text='Como quer resolver as ativações Em Preenchimento?', font=self.F('', 12, 'bold'), fg=COR['texto'], bg=COR['cartao']).pack(padx=22, pady=(18, 4), anchor='w')
        tk.Label(d, text='O orquestrador confere no WFM e na IQ09 e preenche materiais, serial e o resto.', font=self.F('', 9), fg=COR['fraco'], bg=COR['cartao']).pack(padx=22, anchor='w')
        opcoes = [('teste', '🔍  Só testar', 'Não grava nada. Só gera o relatório do que faria.', COR['cartao2']),
                  ('salvar', '💾  Salvar — eu submeto', 'Preenche e clica em Apenas Salvar. Você confere e submete no Ativa.', COR['azul']),
                  ('submeter', '🚀  Submeter direto', 'Preenche e já submete. Serial fora da IQ09 não é submetido (vai pro relatório).', COR['verde'])]
        for v, tit, sub, cor in opcoes:
            def escolher(v=v):
                res['v'] = v
                d.destroy()
            b = tk.Button(d, text='%s\n%s' % (tit, sub), command=escolher, justify=tk.LEFT, anchor='w', font=self.F('', 10, 'bold'), fg='white', bg=cor,
                          activebackground=COR['borda'], activeforeground='white', relief=tk.FLAT, bd=0, padx=14, pady=8, cursor='hand2', wraplength=460)
            b.pack(fill=tk.X, padx=22, pady=4)
        tk.Button(d, text='Cancelar', command=d.destroy, font=self.F('', 9), fg=COR['fraco'], bg=COR['cartao'], activebackground=COR['cartao'],
                  relief=tk.FLAT, bd=0, cursor='hand2').pack(pady=(4, 14))
        d.update_idletasks()
        x = self.raiz.winfo_rootx() + (self.raiz.winfo_width() - d.winfo_width()) // 2
        y = self.raiz.winfo_rooty() + 160
        d.geometry('+%d+%d' % (max(0, x), max(0, y)))
        d.grab_set()
        self.raiz.wait_window(d)
        return res['v']

    def _com_rem(self):
        """14/12: opção "NOVO: Remanejamentos e RDM" ligada?"""
        v = getattr(self, 'var_rem', None)
        return bool(v is not None and v.get())

    def _ler_crm_sozinho(self):
        configurar_log()
        cfg = carregar_config()
        drv = abrir_chrome(cfg, cfg['pasta_csv'])
        try:
            return ler_boletins_crm(cfg, drv, None)
        finally:
            try:
                drv.quit()
            except Exception:
                pass

    def _fazer_tudo(self, op):
        """14/12: Inserir → Resolver → leitura no CRM → JSON do K.System. Uma etapa que falha não impede as seguintes
        (a leitura do CRM sempre tenta sair); 'Parar' interrompe tudo."""
        resumo, nome, nome_ins = [], None, None
        passos = [('1. Inserir', lambda: executar(op['inserir'])),
                  ('2. Resolver', lambda: executar(op['resolver'])),
                  ('3. CRM', lambda: (None, [('CRM', self._ler_crm_sozinho())])),
                  ('4. K.System', lambda: executar(op['ksystem']))]
        chaves = {'1.': ['Direto'], '2.': ['Ativações', 'Reparos'], '3.': ['CRM'], '4.': ['KSystem']}
        for titulo, fazer in passos:
            log.info('══════ Fazer tudo — %s ══════', titulo)
            fase = chaves[titulo[:2]]
            if titulo[:2] in ('3.', '4.'):
                for k in fase:
                    self.fila.put(('grupo', k, 'Rodando…'))
                    self.fila.put(('pb', k, 0, 1))
            try:
                n, r = fazer()
                if titulo[:2] in ('3.', '4.'):
                    txt = str(dict(r or []).get('CRM') or dict(r or []).get('Arquivo do K.System') or 'Pronto')
                    for k in fase:
                        self.fila.put(('grupo', k, txt[:90]))
                        self.fila.put(('pb', k, 1, 1))
                if n and titulo.startswith('2.'):
                    nome = n   # o relatório que abre no fim é o da resolução
                if n and titulo.startswith('1.'):
                    nome_ins = n
                crm_txt = dict(r or []).get('CRM')
                resumo.append((titulo, '⚠ leitura NÃO entregue' if (crm_txt is not None and not str(crm_txt).startswith('Importado')) else 'ok'))
                resumo.extend(r or [])
            except Parado:
                raise
            except Exception as e:
                log.error('Fazer tudo — %s falhou: %s\n%s', titulo, e, traceback.format_exc())
                resumo.append((titulo, 'Falhou: %s' % str(e)[:150]))
                if titulo.startswith('3.'):
                    resumo.append(('CRM', 'Falhou: %s' % str(e)[:150]))
        # 14/12 (Luiz): um Excel só com as abas da inserção e da resolução
        try:
            dest = os.path.join(PASTA_RELATORIOS, 'completo_%s.xlsx' % dt.datetime.now().strftime('%Y%m%d_%H%M'))
            if juntar_relatorios([('Inserção', nome_ins), ('Resolução', nome)], dest):
                resumo.append(('Relatório completo', os.path.basename(dest)))
                log.info('Relatório completo (inserção + resolução): %s', dest)
                nome = dest
        except Exception as e:
            log.warning('Não consegui juntar os relatórios (%s) — eles continuam separados no botão Relatórios.', str(e)[:150])
        return nome, resumo

    def _trabalho(self, op):
        try:
            if op.get('tudo'):
                nome, resumo = self._fazer_tudo(op)
                self.fila.put(('fim', 'ok', nome, resumo))
                return
            if op.get('so_crm'):
                configurar_log()
                cfg = carregar_config()
                drv = abrir_chrome(cfg, cfg['pasta_csv'])
                try:
                    msg = ler_boletins_crm(cfg, drv, None)
                finally:
                    try:
                        drv.quit()
                    except Exception:
                        pass
                self.fila.put(('fim', 'ok', None, [('CRM', msg)]))
                return
            nome, resumo = executar(op)
            self.fila.put(('fim', 'ok', nome, resumo))
        except Parado:
            log.warning('Parado pelo usuário.')
            self.fila.put(('fim', 'parado', None, None))
        except Exception as e:
            log.error('ERRO: %s\n%s', e, traceback.format_exc())
            self.fila.put(('fim', 'erro', str(e), None))

    def _terminou(self, como, a, resumo):
        from tkinter import messagebox
        self.rodando = False
        bitwarden_trancar()   # 15/12: o cofre só fica aberto durante a rodada
        if self.t0:
            dur = self._fmt_tempo(time.time() - self.t0)
            self.lbl_tempo.configure(text=dur, fg=COR['texto'])
            self.lbl_tempo_info.configure(text='%s às %s' % ('terminou' if como == 'ok' else ('parado' if como == 'parado' else 'erro'), time.strftime('%H:%M')))
            log.info('⏱ Tempo da rodada: %s', dur)
        self._travar_botoes(False)
        self.banner.pack_forget()
        if como == 'ok':
            crm = [v for k, v in (resumo or []) if k == 'CRM']
            if crm and not str(crm[-1]).startswith('Importado'):   # 14/12: alerta grande se a leitura não foi entregue
                log.warning('⚠ A LEITURA NÃO FOI ENTREGUE NO CRM: %s', crm[-1])
                messagebox.showwarning('Leitura NÃO entregue no CRM',
                                       'A leitura do Ativa não chegou no CRM.\n\n%s\n\nA leitura ficou copiada: abra o CRM em '
                                       'Boletins → Importar leitura e cole (Ctrl+V), ou rode "Ler atividades" de novo.' % str(crm[-1])[:400],
                                       parent=self.raiz)
            if a:
                self.ultimo_relatorio = a
                self.status.configure(text='Terminou. Relatório: %s' % a)
                if messagebox.askyesno('Terminou', '\n'.join('%s: %s' % kv for kv in resumo) + '\n\nAbrir o relatório?', parent=self.raiz):
                    os.startfile(a)
            else:
                self.status.configure(text='Terminou.')
                messagebox.showinfo('Terminou', '\n'.join('%s: %s' % kv for kv in resumo), parent=self.raiz)
        elif como == 'parado':
            self.status.configure(text='Parado.')
            for ic, dl in self.lbl_et:
                if ic.cget('text') == ICONES['rodando']:
                    ic.configure(text=ICONES['aviso'], fg=CORES_ICONE['aviso'])
                    dl.configure(text='parado')
        else:
            for ic, dl in self.lbl_et:
                if ic.cget('text') == ICONES['rodando']:
                    ic.configure(text=ICONES['erro'], fg=CORES_ICONE['erro'])
            self.status.configure(text='Parou com erro: %s' % a)
            messagebox.showerror('Parou com erro', '%s\n\nVeja o log na janela ou na pasta orquestrador_logs.' % a, parent=self.raiz)

    def alternar_pausa(self):
        if not self.rodando:
            return
        if not self.pausa.is_set():
            self.pausa.set()
            self.t_pausa = time.time()
            self.bt_pausa.configure(text='▶  Continuar', bg=COR['verde'], fg='white')
            self.lbl_exec.configure(text='⏸  Pausado', fg=COR['amarelo'])
            log.warning('⏸ Pausa pedida — termina o passo atual e espera (as janelas da CIP param no próximo passo).')
        else:
            parado = time.time() - (self.t_pausa or time.time())
            if self.eta:   # o tempo parado não conta no ritmo da previsão
                self.eta['t0'] += parado
                for k in self.eta['ini']:
                    self.eta['ini'][k] += parado
            self.pausa.clear()
            self.bt_pausa.configure(text='⏸  Pausar', bg=COR['amarelo'], fg='#1F1600')
            self.lbl_exec.configure(text='●  Em execução…', fg='#4ADE80')
            log.info('▶ Continuando (ficou %s em pausa).', self._fmt_tempo(parado))

    def pedir_parada(self):
        from tkinter import messagebox
        if messagebox.askyesno('Parar', 'Parar o orquestrador? Se a automação da CIP estiver lançando, ela termina a atividade atual e para.', parent=self.raiz):
            self.parar.set()
            self.ja_loguei.set()
            for aut in list(self.auts):
                try:
                    aut.request_stop()
                except Exception:
                    pass
            log.warning('Parada pedida…')

    def abrir_relatorio(self):
        from tkinter import messagebox
        arq = self.ultimo_relatorio or max(glob.glob(os.path.join(PASTA_RELATORIOS, '*.xlsx')), key=os.path.getmtime, default=None)
        if arq:
            os.startfile(arq)
        else:
            messagebox.showinfo('Relatório', 'Ainda não há relatório.', parent=self.raiz)

    def liberar(self):
        from tkinter import messagebox
        n = len(ler_tentativas())
        if messagebox.askyesno('Liberar travadas', 'Zerar as tentativas de %d atividade(s)? Elas voltam a ser tentadas na próxima rodada.' % n, parent=self.raiz):
            liberar_travadas()
            log.info('Tentativas zeradas (%d atividades liberadas).', n)

    def fechar(self):
        from tkinter import messagebox
        if self.rodando and not messagebox.askyesno('Sair', 'O orquestrador está rodando. Fechar mesmo assim?', parent=self.raiz):
            return
        self.parar.set()
        bitwarden_trancar()
        for aut in list(self.auts):
            try:
                aut.request_stop()
            except Exception:
                pass
        soltar_trava()
        if self.rodando:
            fechar_excel_orfaos()   # fechou no meio: não deixa Excel escondido segurando a planilha
        try:
            self.raiz.destroy()
        finally:
            os._exit(0)   # encerra tudo de verdade (senão as tarefas em segundo plano seguram o programa aberto e a trava fica presa)

    def rodar(self):
        self.raiz.mainloop()
        soltar_trava()
        os._exit(0)


# ═══════════════════════════════════ tela nova (CustomTkinter) ═══════════════
# 19/11: mesma lógica da App acima; só muda a aparência. Se o customtkinter não
# estiver no PC (nem em sistema\_libs), abre a tela antiga sozinho.
PAL = {'fundo': '#F3F4F6', 'cartao': '#FFFFFF', 'borda': '#E2E5EA', 'texto': '#1F2328', 'fraco': '#6B7280', 'neutro': '#EEF0F3',
       'neutro2': '#E2E5EA', 'azul': '#2563EB', 'azul2': '#1D4ED8', 'verde': '#15803D', 'verde_f': '#16A34A', 'roxo': '#7C3AED',
       'amarelo': '#B45309', 'amarelo_f': '#F59E0B', 'vermelho': '#B91C1C', 'vermelho_f': '#DC2626', 'desligado': '#C4C9D1',
       'log': '#FAFAFB', 'banner': '#FEF3C7', 'banner_borda': '#F59E0B', 'banner_txt': '#78350F'}
# 23/11: tema escuro — cada cor vira (clara, escura) e o CustomTkinter troca sozinho com set_appearance_mode
# 11/12: escuro em azul-marinho com bordas azuis (combina com o emblema do globo)
PAL_ESCURO = {'fundo': '#07101F', 'cartao': '#0C1A33', 'borda': '#1E4F9A', 'texto': '#E6EEF9', 'fraco': '#8FA6C4', 'neutro': '#10223F',
              'neutro2': '#16305A', 'azul': '#3B82F6', 'azul2': '#2563EB', 'verde': '#4ADE80', 'verde_f': '#16A34A', 'roxo': '#A78BFA',
              'amarelo': '#FBBF24', 'amarelo_f': '#F59E0B', 'vermelho': '#F87171', 'vermelho_f': '#DC2626', 'desligado': '#4B5563',
              'log': '#081428', 'banner': '#3A2E10', 'banner_borda': '#F59E0B', 'banner_txt': '#FDE68A'}
PAL_CLARO = dict(PAL)
PAL = {k: (PAL_CLARO[k], PAL_ESCURO[k]) for k in PAL_CLARO}
ARQ_TEMA = os.path.join(r'C:\CIP', 'tema.txt')


def _tema_salvo():
    try:
        with open(ARQ_TEMA, encoding='utf-8') as f:
            return 'dark' if f.read().strip().lower() == 'dark' else 'light'
    except Exception:
        return 'light'


def _salvar_tema(modo):
    try:
        os.makedirs(os.path.dirname(ARQ_TEMA), exist_ok=True)
        with open(ARQ_TEMA, 'w', encoding='utf-8') as f:
            f.write(modo)
    except Exception:
        pass
# a lógica da App ainda manda as cores do tema escuro: aqui elas viram as do tema claro
_TR_TEXTO = {COR['texto']: PAL['texto'], COR['fraco']: PAL['fraco'], COR['ciano']: PAL['azul'], '#4ADE80': PAL['verde'],
             COR['amarelo']: PAL['amarelo'], '#F87171': PAL['vermelho'], '#5B6E8C': PAL['desligado'], '#1F1600': PAL['texto']}
_TR_FUNDO = {COR['cartao2']: PAL['neutro'], '#3A4A63': PAL['neutro2'], COR['vermelho']: PAL['vermelho_f'], COR['amarelo']: PAL['amarelo_f'],
             COR['verde']: PAL['verde_f'], COR['azul']: PAL['azul'], COR['cartao']: PAL['cartao']}
_FUNDO_CLARO = {PAL['neutro'], PAL['neutro2'], PAL['amarelo_f'], PAL['cartao']}
_CTK = {}


def _carregar_ctk():
    """Importa o customtkinter (do Python do PC ou da pasta sistema\\_libs) e monta os widgets adaptados. -> dict ou None."""
    if _CTK:
        return _CTK
    libs = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_libs')
    if os.path.isdir(libs) and libs not in sys.path:
        sys.path.append(libs)
    try:
        import customtkinter as ctk
    except Exception as e:
        log.warning('Tela nova indisponível (%s) — abrindo a tela antiga.', e)
        return None

    def _txt(c):
        return _TR_TEXTO.get(c, c)

    def _fun(c):
        return _TR_FUNDO.get(c, c)

    class L(ctk.CTkLabel):
        def configure(self, require_redraw=False, **kw):
            if 'fg' in kw:
                kw['text_color'] = _txt(kw.pop('fg'))
            if 'bg' in kw:
                kw['fg_color'] = _fun(kw.pop('bg'))
            super().configure(require_redraw=require_redraw, **kw)

    class B(ctk.CTkButton):
        def configure(self, require_redraw=False, **kw):
            fg = kw.pop('fg', None)
            if 'bg' in kw:
                c = _fun(kw.pop('bg'))
                kw['fg_color'] = c
                kw['hover_color'] = c
                kw['text_color'] = PAL['texto'] if c in _FUNDO_CLARO else '#FFFFFF'
            if fg is not None and 'text_color' not in kw:
                kw['text_color'] = _txt(fg)
            super().configure(require_redraw=require_redraw, **kw)

    class PB(ctk.CTkProgressBar):
        _max = 1

        def configure(self, require_redraw=False, **kw):
            v = kw.pop('value', None)
            m = kw.pop('maximum', None)
            if m is not None:
                self._max = max(1, m)
            if kw:
                super().configure(require_redraw=require_redraw, **kw)
            if v is not None:
                self.set(min(1.0, v / float(self._max)))

    _CTK.update(ctk=ctk, L=L, B=B, PB=PB)
    return _CTK


def _trazer_para_frente(d):
    """CTkToplevel no Windows às vezes abre atrás da janela principal: força ficar na frente."""
    def _f():
        try:
            d.lift()
            d.attributes('-topmost', True)
            d.focus_force()
            d.grab_set()
        except Exception:
            pass
    d.after(200, _f)


class AppNova(App):
    """Tela clara com cartões. Reaproveita da App: fila, botões, IQ09, pausa, parada, fim da rodada."""

    def __init__(self):
        import queue
        import threading
        import tkinter as tk
        from tkinter import ttk
        k = _CTK
        ctk, L, B, PB = k['ctk'], k['L'], k['B'], k['PB']
        self.tk, self.ttk, self.ctk = tk, ttk, ctk
        self._L, self._PB = L, PB
        self.fila = queue.Queue()
        self.parar = threading.Event()
        self.pausa = threading.Event()
        self.t_pausa = None
        self.ja_loguei = threading.Event()
        self.cliques_login = 0
        self.auts = set()
        self.ultimo_relatorio = None
        self.rodando = False
        self.tema = _tema_salvo()
        ctk.set_appearance_mode(self.tema)
        ctk.set_default_color_theme('blue')
        self.raiz = r = ctk.CTk(fg_color=PAL['fundo'])
        r.title('Atlas')
        r.geometry('1280x900')
        r.minsize(1000, 640)
        def _maximizar():
            try:
                r.state('zoomed')
            except tk.TclError:
                pass
        r.after(0, _maximizar)
        FT = lambda n=13, w='normal', fam='Segoe UI': ctk.CTkFont(family=fam, size=n, weight=w)
        self.F = lambda t, n=10, w='normal': ('Segoe UI', n, w)
        self.FT = FT

        def cartao(pai, **kw):
            return ctk.CTkFrame(pai, fg_color=PAL['cartao'], corner_radius=10, border_width=1, border_color=PAL['borda'], **kw)

        def lbl(pai, txt, n=13, w='normal', cor=None, **kw):
            return L(pai, text=txt, font=FT(n, w), text_color=cor or PAL['texto'], fg_color='transparent', **kw)
        self._lbl = lbl
        self._cartao = cartao

        def bt(pai, txt, cmd, primario=False, **kw):
            o = dict(text=txt, command=cmd, height=32, corner_radius=8, font=FT(12, 'bold' if primario else 'normal'))
            if primario:
                o.update(fg_color=PAL['azul'], hover_color=PAL['azul2'], text_color='#FFFFFF')
            else:
                o.update(fg_color=PAL['cartao'], hover_color=PAL['neutro'], text_color=PAL['texto'], border_width=1, border_color=PAL['borda'])
            o.update(kw)
            return B(pai, **o)

        # ── topo: nome, cronômetro, pausar/parar ──
        topo = ctk.CTkFrame(r, fg_color='transparent')
        topo.pack(fill=tk.X, padx=20, pady=(14, 4))
        try:   # 14/12: emblema do globo em PNG prontos — sem precisar do Pillow (o Python do PC não tem)
            png64 = os.path.join(AQUI, 'atlas_emblema_64.png')
            png32 = os.path.join(AQUI, 'atlas_emblema_32.png')
            self._emblema = tk.PhotoImage(file=png64)
            L(topo, text='', image=self._emblema, fg_color='transparent', width=64, height=64).pack(side=tk.LEFT)
            self._icone_janela = [tk.PhotoImage(file=png64), tk.PhotoImage(file=png32)]
            r.iconphoto(True, *self._icone_janela)
            ico = os.path.join(AQUI, 'atlas_globo.ico')
            if os.path.exists(ico):
                try:
                    r.iconbitmap(ico)   # ícone da barra de tarefas do Windows
                except Exception:
                    pass
        except Exception as e:
            self._erro_emblema = 'Emblema do Atlas não carregou (%s: %s) — usando o simples.' % (type(e).__name__, e)
            marca = ctk.CTkFrame(topo, fg_color=PAL['azul'], corner_radius=8, width=36, height=36)
            marca.pack(side=tk.LEFT)
            marca.pack_propagate(False)
            L(marca, text='A', font=FT(15, 'bold'), text_color='#FFFFFF', fg_color='transparent').pack(expand=True)
        nome = ctk.CTkFrame(topo, fg_color='transparent')
        nome.pack(side=tk.LEFT, padx=(10, 0))
        lbl(nome, 'Atlas', 26, 'bold').pack(anchor='w')
        lbl(nome, 'WFM → consolidado → Ativa (lançador do Atlas) → resolve → CRM → K.System', 11, cor=PAL['fraco']).pack(anchor='w')
        self.bt_parar = bt(topo, '■  Parar', self.pedir_parada, width=96)
        self.bt_parar.pack(side=tk.RIGHT, padx=(6, 0))
        self.bt_pausa = bt(topo, '⏸  Pausar', self.alternar_pausa, width=110)
        self.bt_pausa.pack(side=tk.RIGHT, padx=(6, 0))
        crono = cartao(topo)   # 14/12 (Luiz): cronômetro tirado da tela — fica escondido
        self.lbl_tempo = L(crono, text='00:00:00', font=FT(18, 'bold', 'Consolas'), text_color=PAL['texto'], fg_color='transparent')
        self.lbl_tempo.pack(side=tk.LEFT, padx=(12, 6), pady=4)
        info = ctk.CTkFrame(crono, fg_color='transparent')
        info.pack(side=tk.LEFT, padx=(0, 12), pady=4)
        self.lbl_tempo_info = L(info, text='parado', font=FT(11), text_color=PAL['fraco'], fg_color='transparent', anchor='w')
        self.lbl_tempo_info.pack(anchor='w')
        self.lbl_eta = L(info, text='', font=FT(11, 'bold'), text_color=PAL['amarelo'], fg_color='transparent', anchor='w')
        self.lbl_eta.pack(anchor='w')
        self.lbl_exec = L(topo, text='', font=FT(12, 'bold'), text_color=PAL['verde'], fg_color='transparent')
        self.lbl_exec.pack(side=tk.RIGHT, padx=10)
        self.t0 = None
        self.eta = None

        # ── barra: data, opções ligadas, IQ09, relatórios, destravar, opções ──
        barra = ctk.CTkFrame(r, fg_color='transparent')
        barra.pack(fill=tk.X, padx=20, pady=(6, 4))
        lbl(barra, 'Trabalhar até o dia', 12, cor=PAL['fraco']).pack(side=tk.LEFT)
        self.var_dia = tk.StringVar(value=(dt.date.today() - dt.timedelta(days=1)).strftime('%d/%m/%Y'))
        ctk.CTkEntry(barra, textvariable=self.var_dia, width=110, height=32, corner_radius=8, font=FT(13), border_width=1,
                     border_color=PAL['borda'], fg_color=PAL['cartao'], text_color=PAL['texto']).pack(side=tk.LEFT, padx=(8, 14))
        self.lbl_opts = lbl(barra, '', 12, 'bold', cor=PAL['amarelo'])
        self.lbl_opts.pack(side=tk.LEFT)
        bt(barra, '⚙  Opções', self._abrir_opcoes, width=100).pack(side=tk.RIGHT, padx=(6, 0))
        self.bt_tema = bt(barra, '', self._trocar_tema, width=120)
        self.bt_tema.pack(side=tk.RIGHT, padx=(6, 0))
        bt(barra, 'Destravar', self.liberar, width=90).pack(side=tk.RIGHT, padx=(6, 0))
        bt(barra, 'Relatórios', self._menu_relatorios, width=96).pack(side=tk.RIGHT, padx=(6, 0))   # 11/12: abre o menu dos últimos relatórios
        self.bt_iq09 = bt(barra, 'IQ09', self.atualizar_iq09, width=150)
        self.bt_iq09.pack(side=tk.RIGHT, padx=(6, 0))

        self.var_conferir = tk.BooleanVar(value=False)
        self.var_ofs = tk.BooleanVar(value=True)
        self.var_cons = tk.BooleanVar(value=True)
        self.var_crm = tk.BooleanVar(value=False)
        self.var_atv = tk.BooleanVar(value=False)
        self.var_so_cons = tk.BooleanVar(value=False)
        self.var_beta = tk.BooleanVar(value=True)
        self.var_beta_manut = tk.BooleanVar(value=False)
        self.var_so_reparos = tk.BooleanVar(value=False)
        self.var_so_mesh = tk.BooleanVar(value=False)
        self.var_exp_ks = tk.BooleanVar(value=False)   # 10/12: Resolver só exporta o JSON do K.System
        self.var_rem = tk.BooleanVar(value=False)   # 14/12: Remanejamentos e RDM (novo — testar no "Só testar")
        self.var_bw = tk.BooleanVar(value=bool(carregar_config().get('usar_bitwarden', False)))   # 15/12: logins pelo Bitwarden
        self.var_bw.trace_add('write', lambda *_: salvar_opcao_config('usar_bitwarden', bool(self.var_bw.get())))
        self.var_conferir_tudo = tk.BooleanVar(value=False)
        for v in (self.var_conferir, self.var_so_cons, self.var_beta_manut, self.var_so_reparos, self.var_so_mesh, self.var_conferir_tudo, self.var_exp_ks, self.var_rem):
            v.trace_add('write', lambda *_: self._resumo_opcoes())

        # ── os 3 botões ──
        bts = ctk.CTkFrame(r, fg_color='transparent')
        bts.pack(fill=tk.X, padx=20, pady=(6, 4))
        self.botoes = []

        def botao(col, ic, cor_ic, titulo, sub, cmd):
            bts.grid_columnconfigure(col, weight=1, uniform='bt')
            f = cartao(bts, height=74, cursor='hand2')
            f.grid(row=0, column=col, sticky='nsew', padx=(0 if col == 0 else 10, 0))
            f.grid_propagate(False)
            f.grid_rowconfigure((0, 1), weight=1)
            a1 = L(f, text=ic, font=FT(24, 'bold'), text_color=cor_ic, fg_color='transparent', width=40)
            a1.grid(row=0, column=0, rowspan=2, padx=(16, 8))
            a2 = L(f, text=titulo, font=FT(15, 'bold'), text_color=PAL['texto'], fg_color='transparent', anchor='w')
            a2.grid(row=0, column=1, sticky='sw')
            a3 = L(f, text=sub, font=FT(11), text_color=PAL['fraco'], fg_color='transparent', anchor='w')
            a3.grid(row=1, column=1, sticky='nw')
            info = {'cor': PAL['cartao'], 'cmd': cmd, 'ativo': True}

            def pinta(_c=None, quente=False):
                ativo = info['ativo']
                f.configure(fg_color=PAL['neutro'] if (quente and ativo) else PAL['cartao'],
                            border_color=cor_ic if (quente and ativo) else PAL['borda'])
                a1.configure(text_color=cor_ic if ativo else PAL['desligado'])
                a2.configure(text_color=PAL['texto'] if ativo else PAL['desligado'])
                a3.configure(text_color=PAL['fraco'] if ativo else PAL['desligado'])

            def clicar(_e):
                if info['ativo']:
                    cmd()
            for w in (f, a1, a2, a3):
                w.bind('<Enter>', lambda _e: pinta(quente=True))
                w.bind('<Leave>', lambda _e: pinta())
                w.bind('<Button-1>', clicar)
            info['pinta'] = pinta
            self.botoes.append(info)
        # 14/12 (Luiz): 2 botões — o principal faz tudo; o outro abre as etapas avulsas
        botao(0, '▶', PAL['azul'], 'Fazer tudo', 'Insere → resolve → entrega a leitura no CRM → JSON do K.System', lambda: self.iniciar('tudo'))
        botao(1, '☰', PAL['roxo'], 'Etapas avulsas  ▾', 'Inserir, Resolver ou Ler — uma de cada vez', self._menu_etapas)

        # ── faixa de login ──
        self.banner = ctk.CTkFrame(r, fg_color=PAL['banner'], corner_radius=10, border_width=1, border_color=PAL['banner_borda'])
        self.banner_txt = L(self.banner, text='', font=FT(13, 'bold'), text_color=PAL['banner_txt'], fg_color='transparent',
                            justify=tk.LEFT, wraplength=900, anchor='w')
        self.banner_txt.pack(side=tk.LEFT, padx=14, pady=10, fill=tk.X, expand=True)
        self.bt_loguei = B(self.banner, text='OK — já estou logado', command=self._clicou_login, font=FT(12, 'bold'), height=32,
                           fg_color=PAL['amarelo_f'], hover_color='#D97706', text_color='#1F2328', corner_radius=8)
        self.bt_loguei.pack(side=tk.RIGHT, padx=14)

        # ── números ──
        numf = ctk.CTkFrame(r, fg_color='transparent')
        numf.pack(fill=tk.X, padx=20, pady=(6, 4))
        self._depois_banner = numf
        self.nums = {}
        cartoes = [('Executadas', 'Executadas', PAL['texto']), ('Já no Ativa', 'Já no Ativa', PAL['verde']), ('Faltando', 'Faltando', PAL['amarelo']),
                   ('Lançadas pela CIP', 'Lançadas pelo Atlas', PAL['azul']), ('Erros da CIP', 'Erros no lançamento', PAL['vermelho']),
                   ('Lançadas (conferido)', 'Conferidas no Ativa', PAL['verde'])]
        for i, (chave, nome, cor) in enumerate(cartoes):
            numf.grid_columnconfigure(i, weight=1, uniform='num')
            c = ctk.CTkFrame(numf, fg_color=PAL['neutro'], corner_radius=10)
            c.grid(row=0, column=i, padx=(0 if i == 0 else 8, 0), sticky='nsew')
            lbl(c, nome, 11, cor=PAL['fraco'], anchor='w').pack(anchor='w', padx=12, pady=(8, 0))
            v = L(c, text='—', font=FT(22, 'bold'), text_color=cor, fg_color='transparent', anchor='w')
            v.pack(anchor='w', padx=12, pady=(0, 8))
            self.nums[chave] = v

        # ── meio: etapas + janelas ──
        meio = ctk.CTkFrame(r, fg_color='transparent')
        meio.pack(fill=tk.BOTH, expand=True, padx=20, pady=(6, 4))
        self._meio = meio
        meio.grid_columnconfigure(0, weight=5, uniform='meio')
        meio.grid_columnconfigure(1, weight=7, uniform='meio')
        meio.grid_rowconfigure(0, weight=1)
        etf = cartao(meio)
        etf.grid(row=0, column=0, sticky='nsew', padx=(0, 10))
        lbl(etf, 'Etapas', 14, 'bold').grid(row=0, column=0, columnspan=3, sticky='w', padx=14, pady=(10, 6))
        self.lbl_et = []
        for i, _nome_et in enumerate(ETAPAS, 1):
            ic = L(etf, text=ICONES['pendente'], text_color=PAL['fraco'], fg_color='transparent', font=FT(13, 'bold'), width=22)
            nm = lbl(etf, ETAPAS_CURTAS[i - 1], 12, anchor='w')
            dl = lbl(etf, '', 11, cor=PAL['fraco'], anchor='w')
            if i not in ETAPAS_ESCONDIDAS:   # 14/12: a linha existe (o código ainda a usa), só não aparece
                ic.grid(row=i, column=0, sticky='w', padx=(14, 4), pady=0)
                nm.grid(row=i, column=1, sticky='w')
                dl.grid(row=i, column=2, sticky='w', padx=(10, 10))
            self.lbl_et.append((ic, dl))
        etf.grid_columnconfigure(2, weight=1)

        self.cipf = cartao(meio)
        self.cipf.grid(row=0, column=1, sticky='nsew')
        cab = ctk.CTkFrame(self.cipf, fg_color='transparent')
        cab.pack(fill=tk.X, padx=14, pady=(10, 2))
        lbl(cab, 'Progresso', 14, 'bold').pack(side=tk.LEFT)
        self.grade_cip = ctk.CTkScrollableFrame(self.cipf, fg_color='transparent')
        self.grade_cip.pack(fill=tk.BOTH, expand=True, padx=6, pady=(2, 8))
        self.linhas_cip = {}
        self._montar_janelas(janelas_do_botao('tudo'))   # 14/12: não mostra mais as 3 janelas da CIP

        # ── log + status ──
        logf = cartao(r)
        logf.pack(fill=tk.X, padx=20, pady=(4, 2), side=tk.BOTTOM, before=self._meio)
        lbl(logf, 'Log', 12, 'bold', cor=PAL['fraco']).pack(anchor='w', padx=14, pady=(4, 0))
        self.txt = ctk.CTkTextbox(logf, height=70, font=FT(12, 'normal', 'Consolas'), fg_color=PAL['log'], text_color=PAL['texto'],
                                  corner_radius=6, border_width=0, wrap='none')
        self.txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=(2, 10))
        self.txt.configure(state=tk.DISABLED)
        self._cores_tema()
        self.status = L(r, text='Pronto. "Fazer tudo" roda o dia inteiro de uma vez; "Etapas avulsas" faz uma só.', font=FT(11), text_color=PAL['fraco'],
                        fg_color='transparent', anchor='w')
        self.status.pack(fill=tk.X, padx=22, pady=(0, 8), side=tk.BOTTOM, before=logf)

        self._travar_botoes(False)
        self.raiz.after(500, self._mostrar_iq09)
        self.raiz.report_callback_exception = lambda et, ev, tb: log.error('Erro na tela: %s\n%s', ev, ''.join(traceback.format_exception(et, ev, tb)))
        h = _HandlerTela(self.fila)
        log.addHandler(h)
        log.setLevel(logging.INFO)
        if getattr(self, '_erro_emblema', None):   # 14/12: mostra no log da tela por que o globo não apareceu
            log.warning(self._erro_emblema)
        r.protocol('WM_DELETE_WINDOW', self.fechar)
        r.after(150, self._bombear)

    def _montar_janelas(self, chaves):
        tk, ctk, L, PB, FT = self.tk, self.ctk, self._L, self._PB, self.FT
        for w in self.grade_cip.winfo_children():
            w.destroy()
        self.linhas_cip = {}
        self.grade_cip.grid_columnconfigure(0, weight=1)
        for i, ch in enumerate(chaves):
            c = ctk.CTkFrame(self.grade_cip, fg_color=PAL['neutro'], corner_radius=8)
            c.grid(row=i, column=0, padx=4, pady=3, sticky='ew')
            c.grid_columnconfigure(2, weight=1)
            bola = L(c, text='●', font=FT(13, 'bold'), text_color=PAL['desligado'], fg_color='transparent', width=18)
            bola.grid(row=0, column=0, rowspan=3, padx=(10, 4))
            L(c, text=('Janela %s' % ch[1:]) if re.match(r'J\d+$', ch) else NOMES_JANELA.get(ch, ch), font=FT(12, 'bold'), text_color=PAL['texto'],
              fg_color='transparent').grid(row=0, column=1, sticky='w', pady=(6, 0))
            g = L(c, text='Aguardando…', font=FT(12), text_color=PAL['fraco'], fg_color='transparent', anchor='w')
            g.grid(row=0, column=2, sticky='ew', padx=(10, 6), pady=(6, 0))
            pct = L(c, text='0%', font=FT(12, 'bold'), text_color=PAL['texto'], fg_color='transparent', width=44, anchor='e')
            pct.grid(row=0, column=3, padx=(0, 12), pady=(6, 0))
            pb = PB(c, height=6, corner_radius=3, fg_color=PAL['neutro2'], progress_color=PAL['azul'])
            pb.set(0)
            pb.grid(row=1, column=1, columnspan=3, sticky='ew', padx=(0, 12), pady=(4, 1))
            cl = L(c, text='', font=FT(11), text_color=PAL['fraco'], fg_color='transparent', anchor='w')
            cl.grid(row=2, column=1, columnspan=3, sticky='ew', padx=(0, 12), pady=(0, 6))
            self.linhas_cip[ch] = {'grupo': g, 'pb': pb, 'cip': cl, 'titulo': '', 'pct': pct, 'bola': bola}

    def _cores_tema(self):
        """O que não troca sozinho com o tema: as cores do log e o texto do botão."""
        i = 1 if self.tema == 'dark' else 0
        self.txt.tag_config('warn', foreground=PAL['amarelo'][i])
        self.txt.tag_config('err', foreground=PAL['vermelho'][i])
        self.bt_tema.configure(text='☀  Tema claro' if self.tema == 'dark' else '☾  Tema escuro')

    def _trocar_tema(self):
        self.tema = 'light' if self.tema == 'dark' else 'dark'
        self.ctk.set_appearance_mode(self.tema)
        _salvar_tema(self.tema)
        self._cores_tema()

    def _menu_etapas(self):
        """14/12: submenu do botão "Etapas avulsas"."""
        import tkinter as tk
        if self.rodando:
            return
        # PAL guarda (claro, escuro) para o customtkinter; o tk.Menu precisa de UMA cor só
        i = 1 if str(self.ctk.get_appearance_mode()).lower() == 'dark' else 0
        m = tk.Menu(self.raiz, tearoff=0, bg=PAL['cartao'][i], fg=PAL['texto'][i], activebackground=PAL['neutro2'][i],
                    activeforeground=PAL['texto'][i], bd=1, relief='solid', font=('Segoe UI', 11))
        for txt, acao in (('▶   1. Inserir atividades   (WFM → consolidado → lança pelo Atlas → confere)', 'inserir'),
                          ('✔   2. Resolver atividades   (ativações e reparos Em Preenchimento)', 'resolver'),
                          ('≡   3. Ler atividades   (lê os boletins do Ativa e envia ao CRM)', 'ler')):
            m.add_command(label=txt, command=lambda a=acao: self.iniciar(a))
        try:
            m.tk_popup(self.raiz.winfo_pointerx(), self.raiz.winfo_pointery())
        finally:
            m.grab_release()

    def _travar_botoes(self, rodando):
        for b in self.botoes:
            b['ativo'] = not rodando
            b['pinta']()
        self.pausa.clear()
        self.bt_parar.configure(state='normal' if rodando else 'disabled', bg=COR['vermelho'] if rodando else '#3A4A63')
        self.bt_pausa.configure(text='⏸  Pausar', state='normal' if rodando else 'disabled', bg=COR['amarelo'] if rodando else '#3A4A63')
        self.lbl_exec.configure(text='●  Em execução' if rodando else '', fg='#4ADE80')

    def _resumo_opcoes(self):
        ligadas = [t for t, v in (('Só conferir', self.var_conferir), ('Só consolidado', self.var_so_cons),
                                  ('Só reparos', self.var_so_reparos), ('Só MESH', self.var_so_mesh), ('Conferir tudo de novo', self.var_conferir_tudo),
                                  ('Exportar K.System', self.var_exp_ks), ('Remanejamentos e RDM', self.var_rem)) if v.get()]
        self.lbl_opts.configure(text=('Ligado: ' + ', '.join(ligadas)) if ligadas else '')

    def _abrir_opcoes(self):
        ctk, FT = self.ctk, self.FT
        d = ctk.CTkToplevel(self.raiz, fg_color=PAL['cartao'])
        d.title('Opções')
        d.resizable(False, False)
        d.transient(self.raiz)
        self._lbl(d, 'Inserir atividades', 14, 'bold').pack(anchor='w', padx=22, pady=(18, 4))
        for txt, var in (('Só conferir (não lança)', self.var_conferir), ('Só montar o consolidado (não entra no Ativa)', self.var_so_cons)):
            ctk.CTkSwitch(d, text=txt, variable=var, font=FT(12), text_color=PAL['texto'], progress_color=PAL['azul']).pack(anchor='w', padx=22, pady=4)
        self._lbl(d, 'Resolver atividades', 14, 'bold').pack(anchor='w', padx=22, pady=(14, 4))
        for txt, var in (('Só os reparos (pula as ativações)', self.var_so_reparos),
                         ('Só as Ativações MESH (pula o resto)', self.var_so_mesh),
                         ('Conferir de novo também os itens já vistos (ignora a memória de 3 dias)', self.var_conferir_tudo),
                         ('Só exportar o JSON do K.System (lê todos os BMs do mês: Aprovado, Aprov. Condicional e Em Aprovação — não mexe em nada)', self.var_exp_ks),
                         ('NOVO: também Remanejamento Externo, Remanejamento Interno e RDM (teste primeiro no "Só testar")', self.var_rem)):
            ctk.CTkSwitch(d, text=txt, variable=var, font=FT(12), text_color=PAL['texto'], progress_color=PAL['azul']).pack(anchor='w', padx=22, pady=4)
        self._lbl(d, 'Logins', 14, 'bold').pack(anchor='w', padx=22, pady=(14, 4))
        ctk.CTkSwitch(d, text='Fazer os logins sozinho pelo Bitwarden (pede a senha mestra no começo; liga a VPN sozinho)', variable=self.var_bw,
                      font=FT(12), text_color=PAL['texto'], progress_color=PAL['azul']).pack(anchor='w', padx=22, pady=4)
        self._lbl(d, 'O Resolver sempre abre 2 janelas: uma para as ativações e outra para os reparos com troca de ONT.', 11, cor=PAL['fraco']).pack(anchor='w', padx=22, pady=(12, 0))
        self._lbl(d, 'O lançador direto (MESH, Corporativo e Rem. Interno) já é o padrão.', 11, cor=PAL['fraco']).pack(anchor='w', padx=22, pady=(2, 0))
        ctk.CTkButton(d, text='Fechar', command=d.destroy, width=100, height=32, corner_radius=8, font=FT(12, 'bold'),
                      fg_color=PAL['azul'], hover_color=PAL['azul2']).pack(anchor='e', padx=22, pady=(14, 18))
        d.update_idletasks()
        x = self.raiz.winfo_rootx() + (self.raiz.winfo_width() - d.winfo_width()) // 2
        d.geometry('+%d+%d' % (max(0, x), max(0, self.raiz.winfo_rooty() + 140)))
        _trazer_para_frente(d)

    def _perguntar_modo(self):
        ctk, FT = self.ctk, self.FT
        res = {'v': None}
        d = ctk.CTkToplevel(self.raiz, fg_color=PAL['cartao'])
        d.title('Resolver atividades')
        d.resizable(False, False)
        d.transient(self.raiz)
        self._lbl(d, 'Como quer resolver os boletins Em Preenchimento?', 15, 'bold').pack(padx=22, pady=(18, 2), anchor='w')
        self._lbl(d, 'O orquestrador confere no WFM e na IQ09 e preenche materiais, serial e o resto.', 12, cor=PAL['fraco']).pack(padx=22, anchor='w')
        opcoes = [('teste', 'Só testar', 'Não grava nada. Só gera o relatório do que faria.', False),
                  ('salvar', 'Salvar — eu submeto', 'Preenche e clica em Apenas Salvar. Você confere e submete no Ativa.', False),
                  ('submeter', 'Submeter direto', 'Preenche e já submete. Serial fora da IQ09 não é submetido (vai pro relatório).', True)]
        for v, tit, sub, forte in opcoes:
            def escolher(v=v):
                res['v'] = v
                d.destroy()
            ctk.CTkButton(d, text='%s\n%s' % (tit, sub), command=escolher, anchor='w', height=58, width=480, corner_radius=8, font=FT(12),
                          fg_color=PAL['azul'] if forte else PAL['cartao'], hover_color=PAL['azul2'] if forte else PAL['neutro'],
                          text_color='#FFFFFF' if forte else PAL['texto'], border_width=0 if forte else 1,
                          border_color=PAL['borda']).pack(fill='x', padx=22, pady=4)
        ctk.CTkButton(d, text='Cancelar', command=d.destroy, width=100, height=30, font=FT(12), fg_color='transparent',
                      hover_color=PAL['neutro'], text_color=PAL['fraco']).pack(pady=(6, 16))
        d.update_idletasks()
        x = self.raiz.winfo_rootx() + (self.raiz.winfo_width() - d.winfo_width()) // 2
        d.geometry('+%d+%d' % (max(0, x), max(0, self.raiz.winfo_rooty() + 160)))
        _trazer_para_frente(d)
        self.raiz.wait_window(d)
        return res['v']


def criar_tela():
    """Tela nova se o customtkinter existir e abrir sem erro; senão, a antiga."""
    if carregar_config().get('tela_nova', True) and _carregar_ctk():
        try:
            return AppNova()
        except Exception as e:
            log.error('Tela nova falhou (%s) — abrindo a tela antiga.\n%s', e, traceback.format_exc())
            try:
                _CTK['ctk'].CTk  # noqa
                import tkinter as _t
                if _t._default_root is not None:
                    _t._default_root.destroy()
            except Exception:
                pass
    return App()


# ═══════════════════════════════════════════ entrada ═══════════════════════════════════════════
def principal(argv=None):
    global UI
    ap = argparse.ArgumentParser()
    ap.add_argument('--so-conferir', action='store_true')
    ap.add_argument('--sem-ofs', action='store_true')
    ap.add_argument('--sem-consolidado', action='store_true')
    ap.add_argument('--dia')
    ap.add_argument('--terminal', action='store_true', help='roda direto, sem a janela')
    ap.add_argument('--sem-crm', action='store_true', help='não roda o Ler boletins / CRM no fim')
    ap.add_argument('--sem-ativacao', action='store_true', help='não preenche as ativações Em Preenchimento')
    ap.add_argument('--ativacao-modo', choices=['teste', 'salvar', 'submeter'])
    ap.add_argument('--so-ativacao', action='store_true', help='pula OFS/consolidado/lançamento: só lê o consolidado e preenche as ativações')
    ap.add_argument('--so-consolidado', action='store_true', help='só baixa o OFS e monta o consolidado (não entra no Ativa)')
    ap.add_argument('--so-direto', action='store_true', help='lança só MESH / Corporativo / Rem. Interno (lançador direto), sem a automação da CIP')
    ap.add_argument('--so-crm', action='store_true', help='só lê os boletins (abertos + fechados do mês) e importa no CRM')
    a = ap.parse_args(argv)
    if a.so_crm:
        configurar_log()
        cfg = carregar_config()
        drv = abrir_chrome(cfg, cfg['pasta_csv'])
        try:
            res = ler_boletins_crm(cfg, drv, None)
            log.info('CRM: %s', res)
            print('\n' + res)
            return 0
        except Exception as e:
            log.error('ERRO: %s\n%s', e, traceback.format_exc())
            return 1
        finally:
            try:
                drv.quit()
            except Exception:
                pass
    if not a.terminal:
        UI = criar_tela()
        if a.so_conferir:
            UI.var_conferir.set(True)
        if a.sem_crm:
            UI.var_crm.set(False)
        if a.dia:
            UI.var_dia.set(a.dia)
        UI.rodar()
        return 0
    ate = dt.datetime.strptime(a.dia, '%d/%m/%Y').date() if a.dia else dt.date.today() - dt.timedelta(days=1)
    try:
        nome, resumo = executar({'ate': ate, 'so_conferir': a.so_conferir, 'sem_ofs': a.sem_ofs, 'sem_consolidado': a.sem_consolidado, 'confirmar': False,
                                 'ler_crm': not a.sem_crm, 'ativacao': not a.sem_ativacao, 'ativacao_modo': a.ativacao_modo,
                                 'so_ativacao': a.so_ativacao, 'so_consolidado': a.so_consolidado, 'so_direto': a.so_direto})
        aviso('Atlas — terminou', '\n'.join('%s: %s' % kv for kv in resumo) + ('\n\nO relatório vai abrir agora.' if nome else ''))
        if nome:
            os.startfile(nome)
        return 0
    except Exception as e:
        log.error('ERRO: %s\n%s', e, traceback.format_exc())
        try:
            aviso('Atlas — parou com erro', '%s\n\nDetalhes na pasta orquestrador_logs.' % e)
        except Exception:
            pass
        return 1


if __name__ == '__main__':
    sys.exit(principal())
