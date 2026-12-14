# -*- coding: utf-8 -*-
"""
Módulo MANUTENÇÃO (BETA) do Orquestrador CIP — reparos com TROCA DE ONT.

Preenche no Ativa os itens "Em Preenchimento" dos BMs "Manutenção GPON" quando o reparo foi uma troca de ONT.
Regra aprovada pelo Luiz em 18/11/2026 (histórico de outubro: 633 trocas aprovadas):

  Quando entra:  reparo concluído cuja Solução da Falha fala de substituição de ONT/EDD, OU causa "Equipamento - ...",
                 OU a observação do fechamento fala de troca de ONT/equipamento.
  Quem decide:   o INVENTÁRIO do WFM. Tem que ter 1 ONT instalada (com serial) e 1 ONT desinstalada (com serial).
                 Causa EDD é tratada igual (o técnico costuma baixar errado) — vale o que o inventário mostrar.
  O que lança:   RAT.HH = Duração da atividade (min) · RAT.P = 2 técnicos
                 ONT nova no lado instalado (qtd 1, serial, código da IQ09)
                 ONT velha no lado desinstalado (qtd 1, serial, código do inventário)
                 cabo drop e conector SÓ se estiverem no inventário (sem o "padrão 2 conectores" da ativação)
                 avisos do Ativa -> "Verificado"
  Resto:         vai para o relatório como "Ver com o Luiz", com o motivo.

BETA: nunca submete. Modos: "teste" (não grava nada) ou "salvar" (Apenas Salvar).
"""
import os
import re
import time
import logging
import datetime as dt
from collections import defaultdict

import ativacao_ativa as A

log = logging.getLogger('orquestrador')

DESC_BMS_MANUT = ['Manutenção GPON']
RE_TROCA_OBS = re.compile(r'(troc|substitu)\w*\s+(d[aeo]s?\s+|a\s+|o\s+)?(ont|onu|equipamento|modem|roteador|edd)|ont\s+(nova|queimad|travad|com\s+defeito)', re.I)
RE_ONT = re.compile(r'\bONT\b|\bONU\b|EG8145|HG8245|HG8\d\d|ZNID|F670|PX3321|TLSC|AN5506', re.I)
RE_MESH = re.compile(r'MESH|K562|ROTEADOR', re.I)
COLS_REL_MAN = ['Polo', 'BM', 'Item', 'GOS', 'Contrato', 'ID Atividade OFS', 'Solução da falha', 'Causa da falha',
                'ONT nova', 'ONT retirada', 'O que foi lançado', 'Resultado', 'Motivo / observação']


def _txt(v):
    return str(v if v is not None else '').strip()


def chave_gos(v):
    m = re.match(r'\s*(GOS-\d{8}-\d+)', _txt(v), re.I)
    return m.group(1).upper() if m else ''


def eh_troca(reg):
    """O reparo é candidato a troca de ONT? (a confirmação é o inventário do WFM)"""
    sol = _txt(reg.get('Solução da Falha')).lower()
    causa = _txt(reg.get('Causa da Falha')).lower()
    obs = _txt(reg.get('Observações do Fechamento'))
    # 24/11 (Luiz): quem manda é a SOLUÇÃO da falha. "Equipamento - EDD Travada" + "Configuração/Reconfiguração"
    # não é troca de ONT: é só RAT + serial. A causa/obs só decidem quando a solução não diz nada.
    if 'substitui' in sol and ('ont' in sol or 'edd' in sol):
        return True
    if sol in SEM_TROCA:
        return False
    return causa.startswith('equipamento') or bool(RE_TROCA_OBS.search(obs))


def minutos(v):
    """'Duração da atividade' do consolidado -> minutos inteiros (aceita time, timedelta, 'HH:MM', fração de dia)."""
    if v is None or v == '':
        return 0
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute + (1 if v.second >= 30 else 0)
    if isinstance(v, dt.timedelta):
        return int(round(v.total_seconds() / 60))
    if isinstance(v, dt.datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)):
        return int(round(float(v) * 24 * 60)) if float(v) < 2 else int(round(float(v)))
    m = re.match(r'^\s*(\d{1,3}):(\d{2})(?::(\d{2}))?', str(v))
    if m:
        return int(m.group(1)) * 60 + int(m.group(2)) + (1 if m.group(3) and int(m.group(3)) >= 30 else 0)
    return 0


def _linha(form, prefixo):
    for l in form['linhas']:
        if l['cod'].upper().startswith(prefixo):
            return l
    return None


MARCAS = ['HUAWEI', 'ZTE', 'ZYXEL', 'ZHONE', 'TELLESCOM', 'FIBERHOME', 'NOKIA', 'INTELBRAS', 'TP-LINK']
RE_MODELO = re.compile(r'(EG\d{4}[A-Z0-9]*|HG\d{3,4}[A-Z0-9]*|ZNID[ -]?\d{4}[A-Z0-9]*|F\d{3}[A-Z]*|PX\d{4}[A-Z0-9-]*|AN\d{4}[A-Z0-9 -]*|TLSC ?\d{4})', re.I)


def _marca(txt):
    t = (txt or '').upper()
    if re.search(r'\bEG8|\bHG8|HUAWEI', t):
        return 'HUAWEI'
    if 'ZNID' in t:
        return 'ZHONE'
    return next((m for m in MARCAS if m in t), '')


def linha_mesma_marca(linhas, modelo_retirado, usadas):
    """Linha de ONT do formulário do mesmo fabricante da ONT retirada (de preferência o mesmo modelo)."""
    marca = _marca(modelo_retirado)
    if not marca:
        return None
    mod = (RE_MODELO.search(modelo_retirado or '') or [None])[0]
    cands = [l for l in linhas if l['cod'].startswith('M.') and RE_ONT.search(l['desc']) and not RE_MESH.search(l['desc'])
             and _marca(l['desc']) == marca and not l['travado']]
    if not cands:
        return None
    if mod:
        mesmo = [l for l in cands if mod.upper().replace(' ', '') in l['desc'].upper().replace(' ', '')]
        if mesmo:
            cands = mesmo
    livres = [l for l in cands if l['id'] not in usadas]
    return (livres or cands)[0]


def linha_qualquer_ont(linhas, usadas):
    """Regra do Luiz (19/11): sem linha da marca da ONT retirada, usa qualquer linha de ONT do item (de preferência uma ainda não usada)."""
    cands = [l for l in linhas if l['cod'].startswith('M.') and RE_ONT.search(l['desc']) and not RE_MESH.search(l['desc']) and not l['travado']]
    livres = [l for l in cands if l['id'] not in usadas]
    return (livres or cands or [None])[0]


def montar_plano_manut(form, wfm, iq, polo_lote, minutos_wfm):
    """Devolve (plano, resultado, motivos, lancado, ont_nova, ont_velha). resultado: 'ok' | 'lista'."""
    motivos = []
    dep = A.DEPOSITO_POLO.get(polo_lote, '')
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', '', ''
    if not wfm.get('tem_inventario') or not (wfm.get('I') or wfm.get('D')):
        return None, 'lista', ['Sem inventário no WFM'], '', '', ''

    onts_i = [x for x in wfm['I'] if RE_ONT.search(x['tipo'] + ' ' + x['modelo']) and not RE_MESH.search(x['tipo'] + ' ' + x['modelo'])]
    onts_d = [x for x in wfm.get('D', []) if RE_ONT.search(x['tipo'] + ' ' + x['modelo']) and not RE_MESH.search(x['tipo'] + ' ' + x['modelo'])]
    outros_eq = [x for x in wfm['I'] + wfm.get('D', []) if A.RE_EQUIP.search(x['tipo'] + ' ' + x['modelo']) and x not in onts_i and x not in onts_d]
    if len(onts_i) != 1 or len(onts_d) != 1:
        return None, 'lista', ['Inventário não mostra 1 ONT instalada e 1 desinstalada (instaladas: %d, desinstaladas: %d) — não é troca simples'
                               % (len(onts_i), len(onts_d))], '', '', ''
    if outros_eq:
        return None, 'lista', ['Inventário tem outro equipamento além da ONT (%s) — fora da regra do Beta' % ', '.join(x['modelo'][:30] for x in outros_eq)], '', '', ''
    xi, xd = onts_i[0], onts_d[0]
    if not xi['sn']:
        return None, 'lista', ['ONT instalada sem serial no inventário'], '', '', ''
    sn_velha = xd['sn'] if xd['sn'] and 'SEM SERIAL' not in xd['sn'].upper() else ''
    if not sn_velha:
        return None, 'lista', ['ONT desinstalada sem serial no inventário'], '', '', ''
    if minutos_wfm <= 0:
        return None, 'lista', ['Duração da atividade zerada no WFM (RAT.HH ficaria 0)'], '', '', ''

    por_base = A._linhas_por_cod(form['linhas'])
    usadas, linhas_plano, lancado = set(), [], []

    def linha_livre(cod):
        for l in por_base.get(cod, []):
            if l['id'] not in usadas:
                usadas.add(l['id'])
                return l
        return None

    # ── RAT.HH e RAT.P ──
    l_hh, l_p = _linha(form, 'RAT.HH'), _linha(form, 'RAT.P')
    if not l_hh or not l_p:
        tem_mc = any(l['cod'].upper().startswith('MC.') for l in form['linhas'])
        return None, 'lista', ['Formulário sem RAT.HH / RAT.P%s — item com tipo de serviço errado, pedir correção' % (' (veio com MC.01)' if tem_mc else '')], '', '', ''
    linhas_plano.append({'id': l_hh['id'], 'cod': l_hh['cod'], 'lado': 'instalado', 'q': str(minutos_wfm), 'sn': ''})
    linhas_plano.append({'id': l_p['id'], 'cod': l_p['cod'], 'lado': 'instalado', 'q': '2', 'sn': ''})
    lancado += ['RAT.HH=%d min' % minutos_wfm, 'RAT.P=2']

    # ── ONT nova (instalada): serial na IQ09 do polo ──
    situ, sn, mat, dep_iq = iq.procurar(xi['sn'], dep)
    if situ == 'nao_achou':
        return None, 'lista', ['ONT nova %s não está na IQ09 (%s)' % (xi['sn'], A.MSG_REJEITA_IQ09)], '', xi['sn'], sn_velha
    if situ == 'outro_deposito':
        return None, 'lista', ['ONT nova %s está no depósito %s (polo é %s) — precisa transferência' % (sn, dep_iq, dep)], '', sn, sn_velha
    if situ == 'digitacao':
        motivos.append('Serial corrigido %s -> %s (digitação, achado na IQ09)' % (xi['sn'], sn))
    cod = mat or xi['cod']
    if mat and mat != xi['cod']:
        motivos.append('Código %s do WFM trocado por %s (IQ09)' % (xi['cod'], mat))
    l = linha_livre(cod)
    if not l:
        return None, 'lista', motivos + ['Não existe linha M.%sB livre no Ativa para a ONT nova %s' % (cod, sn)], '', sn, sn_velha
    linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '1', 'sn': sn})
    lancado.append('ONT nova %s=1 %s' % (l['cod'], sn))
    linha_ont = l

    # ── ONT velha (desinstalada): código do inventário ──
    l2 = linha_livre(xd['cod'])
    if not l2:
        if por_base.get(xd['cod']):
            l2 = por_base[xd['cod']][0]   # mesma linha do código da nova (troca pelo mesmo modelo)
        else:
            # regra do Luiz (18/11): sem linha do código retirado, usa outra linha de ONT do MESMO fabricante (de preferência o mesmo modelo)
            l2 = linha_mesma_marca(form['linhas'], xd['modelo'], usadas)
            if l2:
                motivos.append('ONT retirada %s (%s) sem linha própria — lançada em %s (mesmo fabricante)' % (xd['cod'], xd['modelo'][:30], l2['cod']))
            else:
                # regra do Luiz (19/11): nem a marca tem linha — usa qualquer linha de ONT do item
                l2 = linha_qualquer_ont(form['linhas'], usadas)
                if not l2:
                    return None, 'lista', motivos + ['O item não tem nenhuma linha de ONT para lançar a retirada %s (%s)'
                                                     % (sn_velha, xd['modelo'][:30])], '', sn, sn_velha
                motivos.append('ONT retirada %s (%s) sem linha da marca — lançada em %s (outra marca)' % (xd['cod'], xd['modelo'][:30], l2['cod']))
    linhas_plano.append({'id': l2['id'], 'cod': l2['cod'], 'lado': 'desinstalado', 'q': '1', 'sn': sn_velha})
    lancado.append('ONT retirada %s=1 %s' % (l2['cod'], sn_velha))

    # ── cabo drop e conectores: só o que estiver no inventário ──
    cabo = sum(x['q'] or 0 for x in wfm['I'] if x['cod'] == A.COD_CABO)
    if cabo > 0:
        lc = (por_base.get(A.COD_CABO) or [None])[0]
        if not lc:   # regra do Luiz (18/11): sem linha no formulário, lança só as ONTs e avisa
            motivos.append('Inventário tem %g m de drop, mas o formulário não tem a linha M.%sB — não lançado' % (cabo, A.COD_CABO))
        else:
            linhas_plano.append({'id': lc['id'], 'cod': lc['cod'], 'lado': 'instalado', 'q': '%g' % cabo, 'sn': ''})
            lancado.append('cabo %gm' % cabo)
    for c in A.CONECTORES:
        q = sum(x['q'] or 0 for x in wfm['I'] if x['cod'] == c)
        if q <= 0:
            continue
        lcn, cl = _linha_conector(por_base, c)
        if not lcn:   # regra do Luiz (18/11): sem linha no formulário, lança só as ONTs e avisa
            motivos.append('Inventário tem %g conector(es) %s, mas o formulário não tem linha de conector — não lançado' % (q, c))
            continue
        if cl != c:
            motivos.append('Conector %s do inventário lançado na linha M.%sB (a do item)' % (c, cl))
        ja = next((x for x in linhas_plano if x['id'] == lcn['id']), None)
        if ja:
            ja['q'] = '%g' % (float(ja['q']) + q)
        else:
            linhas_plano.append({'id': lcn['id'], 'cod': lcn['cod'], 'lado': 'instalado', 'q': '%g' % q, 'sn': ''})
        lancado.append('conector %s=%g' % (cl, q))

    # ── materiais do inventário que a regra não cobre: só avisa ──
    for x in wfm['I']:
        if x is xi or x['cod'] in A.FORA_DO_ATIVA or A.RE_FORA.search(x['modelo']) or x['cod'] == A.COD_CABO or x['cod'] in A.CONECTORES:
            continue
        motivos.append('Material %s do inventário não lançado (fora da regra): %s' % (x['cod'], x['modelo'][:40]))

    # zera RAT, ONTs e materiais controlados (para não sobrar valor velho)
    zerar = [l['id'] for l in form['linhas'] if l['cod'].upper().startswith('RAT.')
             or re.match(r'^M\.(%s)(B+)$' % '|'.join([A.COD_CABO] + A.CONECTORES), l['cod'])
             or (l['cod'].startswith('M.') and A.RE_EQUIP.search(l['desc']))
             or A.fora_do_ativa_linha(l)]   # 10/12: zera espiral tube e outros sem estoque que a Ativa pré-preenche
    plano = {'zerar': zerar, 'linhas': linhas_plano, 'ont': sn if form.get('ont') is not None else None, 'nap': None}
    _ = linha_ont
    return plano, 'ok', motivos, '; '.join(lancado), sn, sn_velha


# 23/11 (análise set–nov + regras aprovadas pelo Luiz): reparos SEM troca de ONT, pela "Solução da Falha" do WFM

def _linha_conector(por_base, c):
    """24/11: linha do conector no item. O 15022997 do WFM vai na M.15022859B (não existe linha 15022997 no Ativa);
    os outros tipos (31002111 rosca azul em CEL, 31007337 OptiTap em CTA) só na linha deles."""
    if por_base.get(c):
        return por_base[c][0], c
    x = A.CONECTOR_EQUIV.get(c)
    if x and por_base.get(x):
        return por_base[x][0], x
    return None, None

SEM_TROCA = {
    'refeito conector': 'conector',
    'substituição de drop e conector/fusão': 'drop', 'substituição de fibra em cabo existente': 'drop',
    'substituição de cabo em ce existente': 'drop', 'repuxamento de cabo e instalação de ce': 'drop',
    'substituição de cabo e instalação ce': 'drop',
    'configuração/reconfiguração': 'rat', 'reconfigurado velocidade': 'rat', 'visita/orientação cliente': 'rat',
    'normalizado sem atuação': 'rat', 'massiva normalizada': 'rat', 'energia do cliente retornou': 'rat', 'refeito fusão': 'rat',
    'atualização de software': 'rat',
}

# 24/11 (Luiz): causa e solução da falha têm que combinar (e a obs do técnico também). Tirado dos 1.769 reparos
# concluídos de nov/2026: solução → grupos de causa que aparecem com ela. Solução fora da tabela: não confere.
CAUSAS_DA_SOLUCAO = {
    'substituição ont/edd': {'equipamento'},
    'configuração/reconfiguração': {'equipamento', 'ti'},
    'atualização de software': {'equipamento', 'ti'},
    'refeito conector': {'rede interna', 'rede externa', 'pop'},
    'refeito fusão': {'rede interna', 'rede externa', 'pop'},
    'substituição de drop e conector/fusão': {'rede interna', 'rede externa'},
    'substituição de fibra em cabo existente': {'rede interna', 'rede externa'},
    'substituição de cabo em ce existente': {'rede interna', 'rede externa'},
    'substituição de cabo e instalação ce': {'rede interna', 'rede externa'},
    'repuxamento de cabo e instalação de ce': {'rede interna', 'rede externa'},
    'visita/orientação cliente': {'cliente'},
    'reconfigurado velocidade': {'cliente'},
    'energia do cliente retornou': {'cliente'},
    'normalizado sem atuação': {'causa não identificada'},
    'massiva normalizada': {'massiva'},
}
# obs que fala de TROCA de ONT de verdade (não "ONT travada", nem "sem troca"/"não precisou trocar")
RE_OBS_TROCOU = re.compile(r'(?<!sem )(?<!n[ãa]o )(troc|substitu)\w*\s+(d[aeo]s?\s+|a\s+|o\s+)?(ont|onu|edd|modem|equipamento)', re.I)
RE_OBS_NEGA = re.compile(r'\bsem\s+(a\s+)?(troc|substitu)|n[ãa]o\s+(foi|houve|havia|precisou|precisa|teve|deixou|necess\w*)\s+(\w+\s+){0,3}(troc|substitu)', re.I)


def coerencia(reg):
    """Devolve o motivo se causa, solução e obs NÃO combinam (o item fica para o Luiz); None se está coerente."""
    sol = _txt(reg.get('Solução da Falha')).lower()
    causa_txt = _txt(reg.get('Causa da Falha'))
    causa = causa_txt.split(' - ')[0].strip().lower()
    obs = _txt(reg.get('Observações do Fechamento'))
    ok = CAUSAS_DA_SOLUCAO.get(sol)
    if ok and causa and causa not in ok:
        return 'Causa e solução da falha não combinam: "%s" com "%s"' % (causa_txt, _txt(reg.get('Solução da Falha')))
    if sol in SEM_TROCA and RE_OBS_TROCOU.search(obs) and not RE_OBS_NEGA.search(obs):
        return 'A solução é "%s" (sem troca), mas a obs do técnico fala em troca de ONT: "%s"' % (_txt(reg.get('Solução da Falha')), obs[:120])
    if 'substitui' in sol and ('ont' in sol or 'edd' in sol) and RE_OBS_NEGA.search(obs):
        return 'A solução é troca de ONT, mas a obs do técnico diz que não trocou: "%s"' % obs[:120]
    return None
NOME_TIPO = {'conector': 'refeito conector', 'drop': 'troca de drop/cabo', 'rat': 'só RAT (visita/reconfiguração/fusão)'}


def tipo_sem_troca(reg):
    return SEM_TROCA.get(_txt(reg.get('Solução da Falha')).lower())


# 27/11 (Luiz): o que está no inventário só entra se combinar com falha + solução + obs. Com solução "só RAT",
# drop/conector do inventário só vai se a obs do técnico falar nisso; se não falar, fica para o Luiz conferir.
RE_OBS_DROP = re.compile(r'\bdrop\b|\bcabo\b|lancei|lan[çc]ad[oa]|puxei|puxad[oa]|repux|fibra\s+nova|nova\s+fibra|troc\w*\s+(d[aeo]\s+)?(fibra|lance)', re.I)
RE_OBS_CONECTOR = re.compile(r'conector|conectoriz', re.I)


def montar_plano_sem_troca(form, wfm, iq, polo_lote, minutos_wfm, tipo, olt, contrato, obs=''):
    """Reparo sem troca de ONT: RAT + serial da ONT do cliente no cabeçalho + conectores/drop do inventário.
    Devolve (plano, resultado, motivos, lancado, ont_cliente)."""
    motivos = ['Sem troca de ONT (%s)' % NOME_TIPO.get(tipo, tipo)]
    dep = A.DEPOSITO_POLO.get(polo_lote, '')
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', ''
    l_hh, l_p = _linha(form, 'RAT.HH'), _linha(form, 'RAT.P')
    if not l_hh or not l_p:
        tem_mc = any(l['cod'].upper().startswith('MC.') for l in form['linhas'])
        return None, 'lista', ['Formulário sem RAT.HH / RAT.P%s — item com tipo de serviço errado, pedir correção' % (' (veio com MC.01)' if tem_mc else '')], '', ''
    if minutos_wfm <= 0:
        return None, 'lista', ['Duração da atividade zerada no WFM (RAT.HH ficaria 0)'], '', ''
    inv_i = wfm.get('I') or []

    # ── serial da ONT do cliente: o do WFM se for Zyxel S254E/S264E (confere na IQ09); senão, o do OLT Cloud ──
    onts = [x for x in inv_i if RE_ONT.search(x['tipo'] + ' ' + x['modelo']) and not RE_MESH.search(x['tipo'] + ' ' + x['modelo'])]
    if onts:
        x = onts[0]
        zyxel = x['cod'] == '31007285' or 'PX3321' in x['modelo'].upper() or x['sn'].upper().startswith(('S254E', 'S264E'))
        if len(onts) > 1 or not zyxel:
            return None, 'lista', motivos + ['O inventário tem ONT instalada (%s %s) mas a solução não é troca — conferir se houve troca' % (x['cod'], x['sn'])], '', ''
        situ, sn, _mat, dep_iq = iq.procurar(x['sn'], dep)
        if situ == 'nao_achou':
            return None, 'lista', motivos + ['ONT Zyxel %s do WFM não está na IQ09' % x['sn']], '', x['sn']
        motivos.append('Serial da ONT do WFM (Zyxel, conferido na IQ09%s)' % ('' if situ == 'ok' else ', depósito %s' % dep_iq))
    else:
        if olt is None:
            return None, 'lista', motivos + ['OLT Cloud não configurado — sem o serial da ONT do cliente'], '', ''
        sn, mot, info = olt.ont_do_cliente(contrato)
        if not sn:
            return None, 'lista', motivos + [mot], '', ''
        motivos.append('Serial da ONT do OLT Cloud (%s, %s, RX %s)' % (info.get('modelo', ''), info.get('cto', ''), info.get('rx_onu', '')))

    por_base = A._linhas_por_cod(form['linhas'])
    linhas_plano, lancado = [], []
    linhas_plano.append({'id': l_hh['id'], 'cod': l_hh['cod'], 'lado': 'instalado', 'q': str(minutos_wfm), 'sn': ''})
    linhas_plano.append({'id': l_p['id'], 'cod': l_p['cod'], 'lado': 'instalado', 'q': '2', 'sn': ''})
    lancado += ['RAT.HH=%d min' % minutos_wfm, 'RAT.P=2']

    # ── drop ──
    cabo = sum(x['q'] or 0 for x in inv_i if x['cod'] == A.COD_CABO)
    if tipo == 'drop' and cabo <= 0:
        return None, 'lista', motivos + ['Troca de drop/cabo sem drop no inventário do WFM'], '', sn
    if cabo > 0:
        if tipo == 'rat':
            if not RE_OBS_DROP.search(obs or ''):
                return None, 'lista', motivos + ['Inventário tem %g m de drop, mas a solução é só RAT e a obs não fala em drop/cabo — conferir falha, solução e obs' % cabo], '', sn
            motivos.append('Solução só RAT, mas inventário tem %g m de drop e a obs fala em drop/cabo — drop lançado' % cabo)
        lc = (por_base.get(A.COD_CABO) or [None])[0]
        if not lc:
            return None, 'lista', motivos + ['Inventário tem %g m de drop, mas o item não tem a linha M.%sB' % (cabo, A.COD_CABO)], '', sn
        linhas_plano.append({'id': lc['id'], 'cod': lc['cod'], 'lado': 'instalado', 'q': '%g' % cabo, 'sn': ''})
        lancado.append('cabo %gm' % cabo)

    # ── conectores: os do inventário; no refeito conector, sem nenhum no inventário vão 2 (regra do Luiz) ──
    total_con = 0
    q_con = sum(x['q'] or 0 for x in inv_i if x['cod'] in A.CONECTORES)
    if q_con > 0 and tipo == 'rat' and cabo <= 0 and not RE_OBS_CONECTOR.search(obs or ''):
        return None, 'lista', motivos + ['Inventário tem %g conector(es), mas a solução é só RAT e a obs não fala em conector — conferir falha, solução e obs' % q_con], '', sn
    for c in A.CONECTORES:
        q = sum(x['q'] or 0 for x in inv_i if x['cod'] == c)
        if q <= 0:
            continue
        lcn, cl = _linha_conector(por_base, c)
        if not lcn:
            motivos.append('Inventário tem %g conector(es) %s, mas o item não tem linha de conector — não lançado' % (q, c))
            continue
        if cl != c:
            motivos.append('Conector %s do inventário lançado na linha M.%sB (a do item)' % (c, cl))
        ja = next((x for x in linhas_plano if x['id'] == lcn['id']), None)
        if ja:
            ja['q'] = '%g' % (float(ja['q']) + q)
        else:
            linhas_plano.append({'id': lcn['id'], 'cod': lcn['cod'], 'lado': 'instalado', 'q': '%g' % q, 'sn': ''})
        lancado.append('conector %s=%g' % (cl, q))
        total_con += q
    if tipo == 'conector' and total_con == 0:
        lcn = next((por_base.get(c)[0] for c in A.CONECTORES if por_base.get(c)), None)
        if not lcn:
            return None, 'lista', motivos + ['Refeito conector: o item não tem linha de conector'], '', sn
        linhas_plano.append({'id': lcn['id'], 'cod': lcn['cod'], 'lado': 'instalado', 'q': '2', 'sn': ''})
        lancado.append('conector %s=2 (padrão: nenhum no inventário)' % lcn['cod'])
        motivos.append('Sem conector no inventário — lançados 2 (padrão)')

    for x in inv_i:
        if x['cod'] in A.FORA_DO_ATIVA or A.RE_FORA.search(x['modelo']) or x['cod'] == A.COD_CABO or x['cod'] in A.CONECTORES or x in onts:
            continue
        motivos.append('Material %s do inventário não lançado (fora da regra): %s' % (x['cod'], x['modelo'][:40]))

    zerar = [l['id'] for l in form['linhas'] if l['cod'].upper().startswith('RAT.')
             or re.match(r'^M\.(%s)(B+)$' % '|'.join([A.COD_CABO] + A.CONECTORES), l['cod'])
             or (l['cod'].startswith('M.') and A.RE_EQUIP.search(l['desc']))
             or A.fora_do_ativa_linha(l)]   # 10/12: zera espiral tube e outros sem estoque que a Ativa pré-preenche
    plano = {'zerar': zerar, 'linhas': linhas_plano, 'ont': sn if form.get('ont') is not None else None, 'nap': None}
    if form.get('ont') is None:
        return None, 'lista', motivos + ['O item não tem o campo da ONT no cabeçalho'], '', sn
    return plano, 'ok', motivos, '; '.join(lancado), sn


def preencher_manutencoes(cfg, drv, ativa, ofs, executadas, mes_ref, modo='salvar', etapa_cb=lambda *a: None, checar_parada=lambda: None, olt=None):
    """BETA: reparos com troca de ONT. modo: 'teste' ou 'salvar' (nunca submete). Devolve (relatório, modo, arquivo IQ09)."""
    modo = str(modo).lower() if str(modo).lower() in ('teste', 'salvar', 'submeter') else 'salvar'   # 19/11: o Luiz liberou submeter
    arq_iq = A.achar_iq09(cfg)
    if not arq_iq:
        raise RuntimeError('Não achei a IQ09 (EXPORT*.xlsx) — baixe a IQ09 ou ponha o caminho em "arquivo_iq09" no config')
    iq = A.IQ09(arq_iq)
    lote_para_polo = {p['lote_ativa']: nome for nome, p in cfg['polos'].items()}

    # consolidado: GOS -> reparos concluídos
    por_gos = defaultdict(list)
    por_rdm = defaultdict(list)   # 14/12: RDM entra no BM de Manutenção pelo ID da atividade (o único item sem GOS)
    com_rdm = bool(cfg.get('resolver_rdm', False))
    for polo, r in executadas:
        if com_rdm and _txt(r.get('Tipo de Atividade')).upper() == 'RDM' and _txt(r.get('Status da Atividade')) == 'Concluída':
            por_rdm[re.sub(r'\.0$', '', _txt(r.get('ID Atividade')))].append(r)
            continue
        if _txt(r.get('Tipo de Atividade')) == 'Reparo' and _txt(r.get('Status da Atividade')) == 'Concluída':
            k = chave_gos(r.get('ID Sistema Externo'))
            if k:
                por_gos[(polo, k)].append(r)

    drv.switch_to.window(ativa.aba)
    mes = '%02d/%04d' % (mes_ref.month, mes_ref.year)
    lotes = sorted(lote_para_polo)
    r = drv.execute_async_script(A.JS_BMS_ATIVACAO, lotes, A._integradores(cfg), mes, DESC_BMS_MANUT) or {'erro': 'login'}   # 01/12: janela sem resposta = sem sessão
    if r.get('erro') == 'login':
        ativa.entrar()
        r = drv.execute_async_script(A.JS_BMS_ATIVACAO, lotes, A._integradores(cfg), mes, DESC_BMS_MANUT) or {'erro': 'login'}   # 01/12: janela sem resposta = sem sessão
    if r.get('erro'):
        raise RuntimeError('Ativa: erro listando os BMs de manutenção: %s' % r['erro'])
    bms = r['bms']
    log.info('Manutenção (Beta): BMs de %s: %s', mes, ', '.join('%s (%s)' % (b['num'], b['lote']) for b in bms) or 'nenhum')

    wfm = A.WFM(drv, cfg, ofs)
    rel, alvo, fora, sem_cons = [], [], 0, 0
    rej = A.Rejeitador(drv, modo, cfg.get('rejeitar_nao_resolvidos', True))
    for b in bms:
        todos = drv.execute_async_script(A.JS_ITENS_BM, b['num'], 'TD').get('itens', [])
        conta = defaultdict(int)
        for it in todos:
            conta[chave_gos(it['ident']) or it['ident']] += 1
        polo = lote_para_polo.get(b['lote'], b['lote'])
        for it in todos:
            if not (it['status'].lower().startswith('em preench')
                    or (it['status'].lower().startswith('rejeitado') and rej.nosso(it['item']))) or rej.fora(it['item']):
                continue
            k = chave_gos(it['ident'])
            if not k and com_rdm and por_rdm.get(_txt(it['ident'])):   # 14/12: RDM (pelo ID da atividade)
                alvo.append((b, it, conta[it['ident']], por_rdm[_txt(it['ident'])]))
                continue
            regs = por_gos.get((polo, k), [])
            if not regs:
                sem_cons += 1       # GOS não está como reparo concluído no consolidado (outro mês, cancelado…): não mexe
                continue
            if not any(eh_troca(x) for x in regs) and not (cfg.get('reparos_sem_troca', True) and any(tipo_sem_troca(x) for x in regs)):
                fora += 1           # fonte, NAP/DIO, cordão, splitter…: fica para o Luiz, sem relatório
                continue
            alvo.append((b, it, conta[k or it['ident']], regs))
    log.info('Reparos: %d item(ns) Em Preenchimento para resolver (troca de ONT e sem troca; modo %s); %d de outro tipo e %d sem o GOS no consolidado ficaram de fora.', len(alvo), modo, fora, sem_cons)
    # 23/11: serial da ONT do cliente (reparos sem troca) — busca todos os contratos no OLT Cloud de uma vez, em lotes
    if olt is not None:
        contratos = [A.norm_contrato(x.get('Contrato')) for (_b, _it, _n, regs) in alvo for x in regs[:1]
                     if not eh_troca(x) and tipo_sem_troca(x)]
        if contratos:
            etapa_cb('rodando', 'Reparos: buscando %d contrato(s) no OLT Cloud…' % len(contratos))
            olt.buscar(contratos)
            drv.switch_to.window(ativa.aba)

    seguidos = A.ErrosSeguidos(cfg.get('parar_apos_erros_seguidos', 8))
    memoria = A.MemoriaPulados('reparos', cfg.get('resolver_pular_dias', 3), ligado=(modo != 'teste' and not cfg.get('resolver_conferir_tudo')))
    travadas = 0   # 03/12: abas travadas seguidas — passou de 2, para (antes abria abas sem fim e derrubava o PC)
    for n, (b, it, ndup, regs) in enumerate(alvo, 1):
        checar_parada()
        if rel and rel[-1].get('Resultado') != 'Erro':
            seguidos.ok()
            travadas = 0
        etapa_cb('rodando', 'Reparos %d de %d — item %s (%s)' % (n, len(alvo), it['item'], b['lote']))
        if n % 25 == 1:
            log.info('Reparos: %d de %d…', n, len(alvo))
        polo = lote_para_polo.get(b['lote'], b['lote'])
        linha = {'Polo': polo, 'BM': b['num'], 'Item': it['item'], 'GOS': it['ident'], 'Contrato': '', 'ID Atividade OFS': '',
                 'Solução da falha': '', 'Causa da falha': '', 'ONT nova': '', 'ONT retirada': '', 'O que foi lançado': '', 'Resultado': '', 'Motivo / observação': ''}
        linha['_ja_rejeitado'] = it['status'].lower().startswith('rejeitado')   # 26/11: já está rejeitado por nós
        rel.append(linha)
        try:
            vista = memoria.pular(it['item'])
            if vista:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': '(já conferido em %s — pulado) %s' % (vista.get('data'), vista.get('motivo'))})
                continue
            if ndup > 1:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'GOS aparece %d vezes neste BM (duplicado) — não preenchido' % ndup})
                continue
            ids = sorted({re.sub(r'\.0$', '', _txt(x.get('ID Atividade'))) for x in regs})
            if len(ids) > 1:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'Mais de um reparo concluído no consolidado para o GOS: %s' % ', '.join(ids)})
                continue
            reg = regs[0]
            contrato = A.norm_contrato(reg.get('Contrato'))
            linha.update({'Contrato': contrato, 'ID Atividade OFS': ids[0], 'Solução da falha': _txt(reg.get('Solução da Falha')),
                          'Causa da falha': _txt(reg.get('Causa da Falha'))})
            mins = minutos(reg.get('Duração da atividade'))
            if _txt(reg.get('Tipo de Atividade')).upper() == 'RDM':   # 14/12: RDM — RAT.HH/RAT.P + material do inventário
                import remanejamento_ativa as REM
                dados = wfm.ler(ids[0], contrato)
                drv.switch_to.window(ativa.aba)
                drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                time.sleep(1)
                form = drv.execute_script(A.JS_LER_FORM)
                if form.get('erro'):
                    raise RuntimeError('Não abriu o formulário de edição do item (RDM)')
                plano, res, motivos, lancado, ont_n = REM.montar_plano_rdm(form, dados, iq, b['lote'], mins, _linha)
                ont_v = ''
                linha['Solução da falha'] = 'RDM — %s' % _txt(reg.get('Tarefa'))
            else:
                plano = None
            inco = None if plano is not None or _txt(reg.get('Tipo de Atividade')).upper() == 'RDM' else coerencia(reg)
            # 24/11 (Luiz): troca de drop/cabo ou refeito conector + obs dizendo que trocou a ONT → decide depois de ver o
            # inventário: com ONT nova instalada, lança tudo (ONT nova/retirada + drop + conectores); sem ONT, fica para o Luiz
            troca_junto = bool(inco and 'obs do técnico fala em troca de ONT' in inco and tipo_sem_troca(reg) in ('conector', 'drop'))
            if inco and not troca_junto:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': inco})
                continue

            eh_rdm = _txt(reg.get('Tipo de Atividade')).upper() == 'RDM'
            if not eh_rdm:
                dados = wfm.ler(ids[0], contrato)
                drv.switch_to.window(ativa.aba)
                drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                time.sleep(1)
                form = drv.execute_script(A.JS_LER_FORM)
            if not eh_rdm and form.get('erro'):
                if not ativa._logado():
                    ativa.entrar()
                    drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                    time.sleep(1)
                    form = drv.execute_script(A.JS_LER_FORM)
                if form.get('erro'):
                    raise RuntimeError('Não abriu o formulário de edição do item')

            tipo_st = tipo_sem_troca(reg) if cfg.get('reparos_sem_troca', True) else None
            if eh_rdm:
                pass   # plano do RDM já montado acima
            elif troca_junto:
                ont_inv = [x for x in (dados.get('I') or []) if RE_ONT.search(x['tipo'] + ' ' + x['modelo'])
                           and not RE_MESH.search(x['tipo'] + ' ' + x['modelo']) and x.get('sn')]
                if not ont_inv:
                    linha.update({'Resultado': 'Ver com o Luiz',
                                  'Motivo / observação': inco + ' — e o inventário não tem ONT nova instalada'})
                    continue
                plano, res, motivos, lancado, ont_n, ont_v = montar_plano_manut(form, dados, iq, b['lote'], mins)
                motivos = ['Troca de %s + troca de ONT (inventário e obs confirmam)' % NOME_TIPO.get(tipo_st, tipo_st)] + motivos
            elif eh_troca(reg) or not tipo_st:
                plano, res, motivos, lancado, ont_n, ont_v = montar_plano_manut(form, dados, iq, b['lote'], mins)
                # "ONT travada" com solução de reconfiguração/conector e sem ONT no inventário: não foi troca — vai pela regra sem troca
                if res == 'lista' and tipo_st and any('instaladas: 0, desinstaladas: 0' in x or x == 'Sem inventário no WFM' for x in motivos):
                    plano, res, motivos, lancado, ont_n = montar_plano_sem_troca(form, dados, iq, b['lote'], mins, tipo_st, olt, contrato, obs=_txt(reg.get('Observações do Fechamento')))
                    ont_v = ''
            else:
                plano, res, motivos, lancado, ont_n = montar_plano_sem_troca(form, dados, iq, b['lote'], mins, tipo_st, olt, contrato, obs=_txt(reg.get('Observações do Fechamento')))
                ont_v = ''
            if olt is not None and olt.aba:
                drv.switch_to.window(ativa.aba)
            dup = [e for e in (form.get('erros') or []) if re.search(r'DUPLICIDADE.*tipos\s+iguais', e, re.I)]
            if dup and res == 'ok':
                res, motivos = 'lista', motivos + ['Duplicado em outro BM (a Copel reprova): %s' % dup[0].split('::')[-1].strip()[:120]]
            motivos = list(motivos) + list((dados or {}).get('avisos_site') or [])   # 14/12: WFM × site / material do site
            # 14/12 (Luiz): serial repetido em outro contrato (site do inventário + registro do Atlas) e quantidade absurda
            if plano and res == 'ok':
                import inventario_site as IS
                trava = IS.guarda(cfg).conferir(plano, contrato, dados.get('I'), eh_rdm=eh_rdm)
                if trava:
                    res, motivos = 'lista', motivos + trava
            linha.update({'ONT nova': ont_n, 'ONT retirada': ont_v, 'O que foi lançado': lancado})
            if res != 'ok':
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': ' | '.join(motivos)})
                continue
            if modo == 'teste':
                linha.update({'Resultado': 'OK — preencheria (modo teste)', 'Motivo / observação': ' | '.join(motivos)})
                continue
            ap = drv.execute_script(A.JS_APLICAR, plano)
            if ap.get('falhas'):
                linha.update({'Resultado': 'Erro', 'Motivo / observação': 'Campos que não aceitaram valor: %s' % ', '.join(ap['falhas'])})
                drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])  # descarta
                continue
            botao = 'submeter_para_aprovacao' if modo == 'submeter' else 'salvar'
            bt = drv.find_elements('css selector', '[name="%s"]' % botao)
            if not bt:
                linha.update({'Resultado': 'Erro', 'Motivo / observação': 'Botão %s não encontrado' % botao})
                continue
            time.sleep(0.5)
            drv.execute_script(A.JS_LIBERAR_BOTAO, botao)
            drv.execute_script('arguments[0].click();', bt[0])
            time.sleep(2.5)
            st = drv.execute_async_script(A.JS_STATUS_ITEM, b['num'], it['item']).get('status', '')
            if modo == 'submeter' and st.lower().startswith(('em preench', 'rejeitado')):
                # igual às ativações: o Ativa pediu justificativa nova — preenche e submete de novo
                drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                time.sleep(1.5)
                novas = drv.execute_script(A.JS_JUSTIFICAR)
                bt2 = drv.find_elements('css selector', '[name="submeter_para_aprovacao"]')
                if bt2:
                    time.sleep(0.5)
                    drv.execute_script(A.JS_LIBERAR_BOTAO, 'submeter_para_aprovacao')
                    drv.execute_script('arguments[0].click();', bt2[0])
                    time.sleep(2.5)
                    st = drv.execute_async_script(A.JS_STATUS_ITEM, b['num'], it['item']).get('status', '')
                    motivos.append('Submetido na 2ª tentativa (justificativas novas: %s)' % (', '.join(novas) or 'nenhuma'))
            if modo == 'submeter':
                res_txt = 'Submetido' if not st.lower().startswith(('em preench', 'rejeitado')) else 'Não submeteu — conferir'
            else:
                res_txt = 'Salvo (não submetido)'
            if res_txt.startswith(('Submetido', 'Salvo')):
                import inventario_site as IS
                IS.guarda(cfg).registrar(plano, contrato, it['item'], b['num'])
            linha.update({'Resultado': res_txt, 'Motivo / observação': ' | '.join(motivos + (['Status agora: %s' % st] if st else []))})
        except Exception as e:
            log.warning('Manutenção (Beta) item %s: %s', it['item'], e)
            linha.update({'Resultado': 'Erro', 'Motivo / observação': str(e)[:200]})
            if 'crash' in str(e).lower() or 'from renderer' in str(e).lower():
                travadas += 1
                if travadas > 2:
                    log.error('Manutenção (Beta): parei — o Chrome travou %d vezes seguidas (memória do PC?). Faltaram %d item(ns); rode de novo depois.',
                              travadas, len(alvo) - n)
                    break
                A._recuperar_abas(drv, cfg, ativa, ofs)
            elif A.tratar_sessao_ativa(drv, ativa, 'Manutenção (Beta)'):   # 11/12: sessão do Ativa caiu — pede o login e segue
                linha['Motivo / observação'] = 'Sessão do Ativa caiu — item não feito, rode de novo'
            elif seguidos.registrar(e):
                log.error('Manutenção (Beta): parei — o mesmo erro %d vezes seguidas (%s). Faltaram %d item(ns).',
                          seguidos.n, str(e)[:120], len(alvo) - n)
                break
    memoria.registrar(rel)
    rej.processar(rel)
    return rel, modo, os.path.basename(arq_iq)


def salvar_relatorio_manutencao(pasta, rel, modo, arq_iq):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from collections import Counter
    os.makedirs(pasta, exist_ok=True)
    nome = os.path.join(pasta, 'reparos_troca_ont_%s.xlsx' % dt.datetime.now().strftime('%Y%m%d_%H%M'))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Resumo'
    ws.append(['Reparos com troca de ONT — %s (modo %s, IQ09 %s)' % (dt.datetime.now().strftime('%d/%m/%Y %H:%M'), modo, arq_iq)])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append(['Submetidos direto no Ativa.' if modo == 'submeter' else ('Nada foi gravado (só teste).' if modo == 'teste' else 'Salvos sem submeter: confira no Ativa e submeta.')])
    ws.append([])
    for k, v in sorted(Counter(l['Resultado'].split(' (')[0].split(' —')[0] for l in rel).items()):
        ws.append([k, v])
    ws.append([])
    ws.append(['Motivos do "Ver com o Luiz"', 'Qtde'])
    mot = Counter(re.sub(r'\d[\dA-Z]{5,}', '…', (l['Motivo / observação'] or '').split(' | ')[0])[:90] for l in rel if l['Resultado'].startswith('Ver com'))
    for k, v in mot.most_common(15):
        ws.append([k, v])
    ws.column_dimensions['A'].width = 95
    cores = {'Submetido': 'E2EFDA', 'Salvo': 'E2EFDA', 'OK': 'E2EFDA', 'Ver com': 'FFF2CC', 'Erro': 'F4B084', 'Não sub': 'F4B084'}
    for titulo, filtro in [('Itens', lambda l: True), ('Ver com o Luiz', lambda l: not l['Resultado'].startswith(('Submetido', 'Salvo', 'OK')))]:
        det = wb.create_sheet(titulo)
        det.append(COLS_REL_MAN)
        for c in det[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='1F4E78')
            c.alignment = Alignment(horizontal='center', wrap_text=True)
        for l in filter(filtro, rel):
            det.append([l.get(c, '') for c in COLS_REL_MAN])
            cor = next((v for k, v in cores.items() if l['Resultado'].startswith(k)), None)
            if cor:
                for c in det[det.max_row]:
                    c.fill = PatternFill('solid', fgColor=cor)
        for col, w in zip('ABCDEFGHIJKLM', [10, 8, 10, 22, 11, 12, 26, 28, 18, 18, 55, 22, 80]):
            det.column_dimensions[col].width = w
        det.freeze_panes = 'A2'
        det.auto_filter.ref = det.dimensions
    wb.save(nome)
    return nome
