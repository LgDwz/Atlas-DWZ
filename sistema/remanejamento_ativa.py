# -*- coding: utf-8 -*-
"""
14/12/2026 — Regras do Resolver para REMANEJAMENTO EXTERNO, REMANEJAMENTO INTERNO e RDM (combinadas com o Luiz).
Os códigos de serviço foram conferidos nos itens aprovados de nov/2026 (BM 16448 e 16449).

  Rem. Externo  (BM "Remanejamento Externo", pelo contrato, tipo REMFTTHTK)
      AT.02 ×1 · NAP do endereço novo (WFM → COB → splitter, no ativacao_ativa)
      conector do inventário (máx. 2; sem nenhum → 2) · cabo do inventário; sem cabo → metragem da obs (com aviso);
      obs de cabo existente → sem cabo; nada disso → Luiz
      ONT: inventário com ONT → igual ativação (IQ09); sem ONT → serial do OLT Cloud:
           fora da IQ09 = ONT do cliente (só no cabeçalho); NA IQ09 = ONT nova usada e não lançada → Luiz (rejeitar)
      MESH: só se estiver no inventário · retirados do inventário → lado desinstalado
  Rem. Interno  (BM "Remanejamento Interno", pelo contrato, tipo REMINTFTTH)
      AT.06 ×1 · materiais pela observação: troca de drop → cabo + 2 conectores; conector refeito → 1 conector;
      existente → só AT.06; obs vazia → o inventário; nada → Luiz. Sem ONT (nenhum aprovado tem). Precon só do inventário.
      serial da ONT do cliente no cabeçalho pelo OLT Cloud
  RDM           (BM "Manutenção GPON", pelo ID da atividade — o único item sem GOS)
      sem serviço de rede: RAT.HH = duração da atividade (min) e RAT.P = 2, igual aos reparos; materiais do inventário do WFM.

Ligado só com "resolver_remanejamentos": true / "resolver_rdm": true no config_orquestrador.json.
Funções devolvem (plano | None, resultado, motivos, lancado, ont) — resultado: ok | lista (Ver com o Luiz).
"""
import re

import ativacao_ativa as A

DESC_REM_EXT = ('remanejamento externo',)
DESC_REM_INT = ('remanejamento interno',)
TIPO_OFS_REM = {'ext': 'Remanejamento Externo', 'int': 'Remanejamento Interno'}

RE_LUIZ_REM_INT = re.compile(r'deveria\s+ser\s+(um\s+)?(rem\w*\s+)?externo|\bexterno\b|\breparo\b|os\s+incorret|ordem\s+incorret|'
                             r'cancel|desist|reagend|n[aã]o\s+(foi\s+)?(realizad|executad|feit)|cliente\s+ausente', re.I)
RE_DROP = re.compile(r'troc\w*\s+(d[aeo]s?\s+)?(drop|cabo|fibra)|drop\s+nov|novo\s+drop|cabo\s+nov|passad\w*\s+(um\s+)?(novo\s+)?(drop|cabo)|'
                     r'lan[cç]\w*\s+(um\s+)?(novo\s+)?(drop|cabo)|puxad\w*\s+(um\s+)?(novo\s+)?(drop|cabo)|(drop|cabo)\s+lan[cç]ad|'
                     r'\d+\s*(m|mt|mts|mtrs|metros)\b', re.I)
RE_CONECTOR = re.compile(r'conector\w*\s+(refeit|nov|troc)|(refe|refiz|troc|fiz|feit)\w*\s+(o\s+|os\s+|um\s+|1\s+|de\s+)?conector|conectoriz', re.I)
RE_ONT_TROCA = re.compile(r'(troc|substitu)\w*\s+(d[aeo]s?\s+|a\s+|o\s+)?(ont|onu|modem|equipamento)', re.I)
RE_METROS = re.compile(r'(\d{1,3})\s*(m|mt|mts|mtrs|metros)\b', re.I)


def tipo_rem(desc):
    d = A_norm(desc)
    if any(x in d for x in DESC_REM_EXT):
        return 'ext'
    if any(x in d for x in DESC_REM_INT):
        return 'int'
    return None


def A_norm(s):
    import unicodedata
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode()
    return ' '.join(s.lower().split())


def metros_da_obs(obs):
    """Metragem de drop citada na observação ("usado 85 mtrs de drop"). Só aceita 1 número, entre 5 e 400 m."""
    ms = [int(m.group(1)) for m in RE_METROS.finditer(obs or '')]
    ms = [m for m in ms if 5 <= m <= 400]
    return ms[0] if len(set(ms)) == 1 else None


def _servico(form, cod):
    return next((l for l in form['linhas'] if l['cod'].upper() == cod), None)


def _zerar(form):
    return [l['id'] for l in form['linhas'] if l['cod'].startswith('AT.') or re.match(r'^M\.(%s)(B+)$' % '|'.join([A.COD_CABO] + A.CONECTORES), l['cod'])
            or (l['cod'].startswith('M.') and A.RE_EQUIP.search(l['desc'])) or A.fora_do_ativa_linha(l)]


def _conectores(por_base, inv_i, padrao, motivos, max_q=2):
    """Conectores do inventário (no máx. max_q), na linha de conector que o item tem. Sem nenhum → padrao (0 = nenhum)."""
    conns = [(c, sum(x['q'] or 0 for x in inv_i if x['cod'] == c)) for c in A.CONECTORES]
    conns = [(c, q) for c, q in conns if q > 0]
    if not conns and padrao:
        conns = [('15022859', padrao)]
        motivos.append('Sem conector no inventário — lançado %d (padrão)' % padrao)
    linhas, total = [], 0
    for c, q in conns:
        alvo = c if por_base.get(c) else (A.CONECTOR_EQUIV.get(c) if por_base.get(A.CONECTOR_EQUIV.get(c, '')) else None)
        if not alvo:
            alvo = next((k for k in A.CONECTORES if por_base.get(k)), None)
            if not alvo:
                return None, 'Sem linha de conector no item do Ativa'
            motivos.append('Conector %s lançado na linha M.%sB (a do item)' % (c, alvo))
        q = min(q, max_q - total)
        if q <= 0:
            motivos.append('Inventário tinha mais de %d conectores — lançado no máximo %d' % (max_q, max_q))
            break
        l = por_base[alvo][0]
        ja = next((x for x in linhas if x['id'] == l['id']), None)
        if ja:
            ja['q'] = '%g' % (float(ja['q']) + q)
        else:
            linhas.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % q, 'sn': ''})
        total += q
    return linhas, ''


def _cabo(por_base, metros):
    l = (por_base.get(A.COD_CABO) or [None])[0]
    if not l:
        return None
    return {'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % metros, 'sn': ''}


def _equipamentos(form, inv_i, iq, dep, por_base, usadas, motivos):
    """ONT/MESH instalados do inventário, conferidos na IQ09 (igual à ativação). -> (linhas, ont_header) ou (None, motivo)."""
    linhas, ont = [], ''
    for x in inv_i:
        if not x.get('sn') or not (A.RE_EQUIP.search(x['tipo'] + ' ' + x['modelo']) or x['tipo'].upper() in ('ONT', 'MESH', 'ROTEADOR')):
            continue
        situ, sn, mat, dep_iq = iq.procurar(x['sn'], dep)
        if situ == 'nao_achou':
            return None, 'Serial %s do inventário não está na IQ09 — conferir' % x['sn']
        if situ == 'outro_deposito':
            return None, 'Serial %s está no depósito %s (polo é %s) — precisa transferência' % (sn, dep_iq, dep)
        if situ == 'digitacao':
            motivos.append('Serial corrigido %s -> %s (digitação, achado na IQ09)' % (x['sn'], sn))
        cod = mat or x['cod']
        l = next((l for l in por_base.get(cod, []) if l['id'] not in usadas), None)
        if not l:
            return None, 'Não existe linha M.%sB livre no Ativa para o serial %s' % (cod, sn)
        usadas.add(l['id'])
        linhas.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '1', 'sn': sn})
        if not ont and not re.search(r'MESH|K562|ROTEADOR|EDGE', x['tipo'] + ' ' + x['modelo'], re.I):
            ont = sn
    return linhas, ont


def _retirados(wfm, por_base, usadas, linha_ont):
    out = []
    for x in wfm.get('D') or []:
        if x['cod'] in A.FORA_DO_ATIVA or A.RE_FORA.search(x['modelo']):
            continue
        l = next((l for l in por_base.get(x['cod'], []) if l['id'] not in usadas), None) or linha_ont
        if not l:
            continue
        sn = x['sn'] if x['sn'] and 'SEM SERIAL' not in x['sn'].upper() else ''
        out.append({'id': l['id'], 'cod': l['cod'], 'lado': 'desinstalado', 'q': '%g' % (x['q'] or 1), 'sn': sn})
    return out


def montar_plano_rem_ext(form, wfm, iq, polo_lote, ont_olt=None):
    """ont_olt = (serial | None, motivo) do OLT Cloud — usado quando o inventário não tem ONT."""
    motivos, lancado = [], []
    dep = A.DEPOSITO_POLO.get(polo_lote, '')
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', ''
    serv = _servico(form, 'AT.02')
    if not serv:
        return None, 'lista', ['Sem a linha AT.02 (Mudança de Endereço) no item — tipo de serviço errado?'], '', ''
    inv_i = wfm.get('I') or []
    por_base = A._linhas_por_cod(form['linhas'])
    usadas = set()

    eq, ont = _equipamentos(form, inv_i, iq, dep, por_base, usadas, motivos)
    if eq is None:
        return None, 'lista', motivos + [ont], '', ''
    linhas = list(eq)
    for l in eq:
        lancado.append('%s=1 %s' % (l['cod'], l['sn']))
    if not ont:
        # sem ONT no inventário: a ONT que está no cliente vem do OLT Cloud
        sn_o, mot_o = ont_olt or (None, 'OLT Cloud não disponível nesta rodada')
        if not sn_o:
            return None, 'lista', motivos + ['Sem ONT no inventário e sem serial no OLT Cloud: %s' % mot_o], '', ''
        situ, _sn, _mat, _dep = iq.procurar(sn_o, dep)
        if situ != 'nao_achou':
            return None, 'lista', motivos + ['REJEITAR: a ONT %s do OLT Cloud está na IQ09 (ONT nova usada e não lançada no inventário) — ver com o técnico' % sn_o], '', sn_o
        ont = sn_o
        motivos.append('ONT do cliente (OLT Cloud, fora da IQ09) — só no cabeçalho')
    linha_ont = next((l for l in eq if l['sn'] == ont), None)
    linha_ont = next((x for x in form['linhas'] if linha_ont and x['id'] == linha_ont['id']), None)
    ret = _retirados(wfm, por_base, usadas, linha_ont)
    linhas += ret
    lancado += ['retirada %s=%s %s' % (r['cod'], r['q'], r['sn']) for r in ret]

    # cabo
    cabo = sum(x['q'] or 0 for x in inv_i if x['cod'] == A.COD_CABO)
    obs = wfm.get('obs') or ''
    if cabo <= 0 and A.RE_CABO_EXISTENTE.search(obs):
        motivos.append('Sem cabo — obs: "%s"' % obs[:80])
    else:
        if cabo <= 0:
            m = metros_da_obs(obs)
            if not m:
                return None, 'lista', motivos + ['Sem cabo no inventário e a obs não diz a metragem nem que o cabo é existente'], '', ont
            cabo = m
            motivos.append('ATENÇÃO: cabo de %d m pela observação (não estava no inventário)' % m)
        lc = _cabo(por_base, cabo)
        if not lc:
            return None, 'lista', motivos + ['Sem a linha M.%sB (cabo) no item' % A.COD_CABO], '', ont
        linhas.append(lc)
        lancado.append('cabo %gm' % cabo)

    con, erro = _conectores(por_base, inv_i, 2, motivos)
    if con is None:
        return None, 'lista', motivos + [erro], '', ont
    linhas += con
    lancado += ['conector %s=%s' % (c['cod'], c['q']) for c in con]

    for x in inv_i:
        if x['cod'] in A.FORA_DO_ATIVA or A.RE_FORA.search(x['modelo']) or x['cod'] == A.COD_CABO or x['cod'] in A.CONECTORES or x.get('sn'):
            continue
        motivos.append('Material %s do inventário não lançado (fora da regra): %s' % (x['cod'], x['modelo'][:40]))

    linhas.append({'id': serv['id'], 'cod': serv['cod'], 'lado': 'instalado', 'q': '1', 'sn': ont})
    lancado.insert(0, 'AT.02=1')
    plano = {'zerar': _zerar(form), 'linhas': linhas, 'ont': ont if form.get('ont') is not None else None, 'nap': None}
    return plano, 'ok', motivos, '; '.join(lancado), ont


def montar_plano_rem_int(form, wfm, iq, polo_lote, ont_olt=None):
    motivos, lancado = [], []
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', ''
    serv = _servico(form, 'AT.06')
    if not serv:
        return None, 'lista', ['Sem a linha AT.06 (Mudança de Ponto Interno) no item — tipo de serviço errado?'], '', ''
    obs = wfm.get('obs') or ''
    if RE_LUIZ_REM_INT.search(obs):
        return None, 'lista', ['Obs pede conferência: "%s"' % obs[:120]], '', ''
    inv_i = wfm.get('I') or []
    if any(x.get('sn') and A.RE_EQUIP.search(x['tipo'] + ' ' + x['modelo']) for x in inv_i) or RE_ONT_TROCA.search(obs):
        return None, 'lista', ['Rem. Interno com troca de ONT/equipamento (nenhum aprovado tem ONT) — conferir'], '', ''
    sn_o, mot_o = ont_olt or (None, '')
    ont = sn_o or ''
    if not ont and form.get('ont') is not None and not ((form.get('ont') or {}).get('v') or '').strip():
        return None, 'lista', ['Sem o serial da ONT do cliente (OLT Cloud: %s)' % (mot_o or 'não disponível')], '', ''
    por_base = A._linhas_por_cod(form['linhas'])
    linhas = [{'id': serv['id'], 'cod': serv['cod'], 'lado': 'instalado', 'q': '1', 'sn': ont}]
    lancado.append('AT.06=1')
    cabo_inv = sum(x['q'] or 0 for x in inv_i if x['cod'] == A.COD_CABO)
    con_inv = sum(x['q'] or 0 for x in inv_i if x['cod'] in A.CONECTORES)
    troca_drop, refeito = bool(RE_DROP.search(obs)), bool(RE_CONECTOR.search(obs))
    existente = bool(A.RE_CABO_EXISTENTE.search(obs))

    if troca_drop or (not obs.strip() and cabo_inv > 0):
        cabo = cabo_inv or (metros_da_obs(obs) or 0)
        if cabo <= 0:
            return None, 'lista', ['Obs fala em troca de drop, mas sem cabo no inventário nem metragem na obs'], '', ont
        if not cabo_inv:
            motivos.append('ATENÇÃO: cabo de %g m pela observação (não estava no inventário)' % cabo)
        lc = _cabo(por_base, cabo)
        if not lc:
            return None, 'lista', ['Sem a linha M.%sB (cabo) no item' % A.COD_CABO], '', ont
        linhas.append(lc)
        lancado.append('cabo %gm' % cabo)
        con, erro = _conectores(por_base, inv_i, 2, motivos)
    elif refeito or (not obs.strip() and con_inv > 0):
        con, erro = _conectores(por_base, inv_i, 1, motivos, max_q=2)
    elif existente or (obs.strip() and not cabo_inv and not con_inv):
        motivos.append('Só AT.06 (fibra/drop existente ou sem material)')
        con, erro = [], ''
    elif not obs.strip():
        return None, 'lista', ['Observação e inventário vazios — conferir o que foi feito'], '', ont
    else:
        con, erro = _conectores(por_base, inv_i, 0, motivos)
        motivos.append('Materiais do inventário (obs não diz drop nem conector)')
    if con is None:
        return None, 'lista', motivos + [erro], '', ont
    linhas += con
    lancado += ['conector %s=%s' % (c['cod'], c['q']) for c in con]
    # Precon (31007337) já entra em _conectores pela lista de conectores do inventário
    plano = {'zerar': _zerar(form), 'linhas': linhas, 'ont': ont if (ont and form.get('ont') is not None) else None, 'nap': None}
    return plano, 'ok', motivos, '; '.join(lancado), ont


def montar_plano_rdm(form, wfm, iq, polo_lote, minutos_wfm, linha_fn):
    """RDM no BM de Manutenção: RAT.HH + RAT.P=2 + materiais do inventário (cabo, conectores, equipamentos pela IQ09).
    linha_fn = manutencao_ativa._linha (acha RAT.HH / RAT.P)."""
    motivos, lancado = ['RDM (pelo ID da atividade)'], []
    dep = A.DEPOSITO_POLO.get(polo_lote, '')
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', ''
    l_hh, l_p = linha_fn(form, 'RAT.HH'), linha_fn(form, 'RAT.P')
    if not l_hh or not l_p:
        return None, 'lista', motivos + ['Formulário sem RAT.HH / RAT.P'], '', ''
    if minutos_wfm <= 0:
        return None, 'lista', motivos + ['Duração da atividade zerada no WFM (RAT.HH ficaria 0)'], '', ''
    inv_i = wfm.get('I') or []
    por_base = A._linhas_por_cod(form['linhas'])
    usadas = set()
    linhas = [{'id': l_hh['id'], 'cod': l_hh['cod'], 'lado': 'instalado', 'q': str(minutos_wfm), 'sn': ''},
              {'id': l_p['id'], 'cod': l_p['cod'], 'lado': 'instalado', 'q': '2', 'sn': ''}]
    lancado += ['RAT.HH=%d min' % minutos_wfm, 'RAT.P=2']
    eq, ont = _equipamentos(form, inv_i, iq, dep, por_base, usadas, motivos)
    if eq is None:
        return None, 'lista', motivos + [ont], '', ''
    linhas += eq
    lancado += ['%s=1 %s' % (l['cod'], l['sn']) for l in eq]
    ret = _retirados(wfm, por_base, usadas, None)
    linhas += ret
    lancado += ['retirada %s=%s %s' % (r['cod'], r['q'], r['sn']) for r in ret]
    cabo = sum(x['q'] or 0 for x in inv_i if x['cod'] == A.COD_CABO)
    if cabo > 0:
        lc = _cabo(por_base, cabo)
        if not lc:
            return None, 'lista', motivos + ['Inventário tem %g m de cabo, mas o item não tem a linha M.%sB' % (cabo, A.COD_CABO)], '', ont
        linhas.append(lc)
        lancado.append('cabo %gm' % cabo)
    con, erro = _conectores(por_base, inv_i, 0, motivos, max_q=99)
    if con is None:
        return None, 'lista', motivos + [erro], '', ont
    linhas += con
    lancado += ['conector %s=%s' % (c['cod'], c['q']) for c in con]
    for x in inv_i:
        if x['cod'] in A.FORA_DO_ATIVA or A.RE_FORA.search(x['modelo']) or x['cod'] == A.COD_CABO or x['cod'] in A.CONECTORES or x.get('sn'):
            continue
        l = next((l for l in por_base.get(x['cod'], []) if l['id'] not in usadas), None)
        if l:   # material de rede que o item tem linha (ex.: NAP, splitter) — lança o que o WFM diz
            usadas.add(l['id'])
            linhas.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % (x['q'] or 1), 'sn': ''})
            lancado.append('%s=%g' % (l['cod'], x['q'] or 1))
        else:
            motivos.append('Material %s do inventário sem linha no item: %s' % (x['cod'], x['modelo'][:40]))
    if len(linhas) == 2:
        motivos.append('Inventário do WFM sem material — só RAT.HH e RAT.P')
    zerar = [l['id'] for l in form['linhas'] if l['cod'].upper().startswith('RAT.') or l['cod'].startswith('M.')]
    plano = {'zerar': zerar, 'linhas': linhas, 'ont': None, 'nap': None}
    return plano, 'ok', motivos, '; '.join(lancado), ont
