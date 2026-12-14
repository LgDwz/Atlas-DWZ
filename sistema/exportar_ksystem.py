# -*- coding: utf-8 -*-
"""
10/12/2026 — Exportação para o K.System (pedido do Luiz).

Lê TODOS os BMs da BDX-ELEVIE do mês vigente no Ativa (abertos e fechados, todos os polos)
e gera um JSON com cada item Aprovado, em Aprovação Condicional ou Em Aprovação:
contrato / GOS / identificador, serviços, materiais (cabo, conector, equipamento) e seriais.
Não mexe em nada no Ativa: só lê o CSV completo de cada BM.

O formato segue o JSON da resolução (versao_formato 1) para o K.System importar do mesmo jeito.
"""
import csv
import datetime as dt
import io
import json
import os
import re
import logging

log = logging.getLogger('orquestrador')

STATUS_OK = ('Aprovado', 'Aprovação Condicional', 'Em Aprovação')
COD_CABO = '20014434'
CONECTORES = {'15022859', '31002111', '31007337', '15022997'}
LOTES_PADRAO = ['CTA', 'CEL', 'MAT', 'LNA']

JS_BMS_MES = r"""
var lotes = arguments[0], ints = [].concat(arguments[1]), mes = arguments[2], done = arguments[arguments.length - 1];
(async function () {
  try {
    var dp = async function (u) { var t = await fetch(u, {credentials: 'include'}).then(function (r) { return r.text(); }); return new DOMParser().parseFromString(t, 'text/html'); };
    var out = [], vistos = {};
    var paginas = ['/contratos/boletim_escolher_contrato.php', '/contratos/boletins_fechados.php'];
    for (var pg = 0; pg < paginas.length; pg++) {
      for (var i = 0; i < ints.length; i++) {
        for (var j = 0; j < lotes.length; j++) {
          var g = await dp(paginas[pg] + '?polo=' + lotes[j] + '&integrador=' + encodeURIComponent(ints[i]) + '&contrato=%25');
          if (!g.querySelector('table')) { done({erro: 'login'}); return; }
          Array.from(g.querySelectorAll('tr')).forEach(function (t) {
            var c = Array.from(t.cells).map(function (x) { return x.textContent.trim().replace(/\s+/g, ' '); });
            var k = c.indexOf(mes);
            if (c.length >= 6 && /^\d+$/.test(c[0]) && k > 0 && !vistos[c[0]]) {
              vistos[c[0]] = 1;
              out.push({num: c[0], lote: c[2] || lotes[j], integrador: ints[i], servico: c[k - 1] || '', descricao: c[k + 1] || '', fechado: pg == 1});
            }
          });
        }
      }
    }
    done({bms: out});
  } catch (e) { done({erro: String(e)}); }
})();
"""

JS_CSV_BM = r"""
var num = arguments[0], done = arguments[arguments.length - 1];
(async function () {
  try {
    var b = await fetch('/contratos/boletim_itens.csv.php?num_boletim=' + num + '&filtro=TD&ordem=padrao&erros=0&completo&tipo=TD', {credentials: 'include'}).then(function (r) { return r.arrayBuffer(); });
    done({csv: new TextDecoder('windows-1252').decode(b)});
  } catch (e) { done({erro: String(e)}); }
})();
"""


def _num(v):
    s = str(v or '').strip()
    if not s:
        return 0.0
    s = s.replace('.', '').replace(',', '.') if ',' in s else s
    try:
        return float(s)
    except ValueError:
        return 0.0


def _qtd(x):
    return int(x) if float(x).is_integer() else round(x, 3)


def _grupo(cod, desc=''):
    if cod == COD_CABO or re.search(r'\bCABO\b', desc or '', re.I):
        return 'cabo'
    if cod in CONECTORES:
        return 'conector'
    return 'equipamento'


RE_MAT = re.compile(r'^(RET)?M\.(\d+)([A-Z]*)-(.*)$')
RE_SERV = re.compile(r'^([A-Z]{1,5}\.[0-9A-Z]{1,4}(?:\.[A-Z0-9]+)?)\s*-?\s*(.*)$')
COLS_FIXAS = {'Atividade', 'Contrato', 'Cidade', 'Status', 'Verificação', 'Tipo', 'Mensagens', 'Serial Number', 'Valor'}


def ler_csv(texto):
    """Devolve (cabeçalho, linhas) do CSV completo do Ativa (a tabela começa na linha 'Atividade')."""
    linhas = list(csv.reader(io.StringIO(texto), delimiter=';', quotechar='"'))
    hi = next((i for i, l in enumerate(linhas) if l and l[0].strip() == 'Atividade'), None)
    if hi is None:
        return [], []
    return [h.strip() for h in linhas[hi]], [l for l in linhas[hi + 1:] if l and l[0].strip()]


def _norm_ct(v):
    s = str(v or '').strip()
    return s[:-2] if s.endswith('.0') else s


def _gos3(v):
    p = str(v or '').strip().upper().split('-')
    return '-'.join(p[:3]) if len(p) >= 3 and p[0] == 'GOS' else ''


def carregar_tecnicos(arq):
    """11/12: técnico (Recurso) de cada atividade pelo consolidado do mês (abas CONSOLIDADO <polo>).
    -> (por_gos, por_id, por_contrato) ; por_contrato = {contrato: [(prioridade, data, recurso, id, tipo)]}"""
    por_gos, por_id, por_ct = {}, {}, {}
    if not arq or not os.path.isfile(arq):
        log.warning('K.System: consolidado não encontrado (%s) — JSON sai sem técnico', arq)
        return por_gos, por_id, por_ct
    import pandas as pd
    xl = pd.ExcelFile(arq)
    for aba in [a for a in xl.sheet_names if a.upper().startswith('CONSOLIDADO')]:
        try:
            d = xl.parse(aba, usecols=lambda c: c in ('Recurso', 'ID Atividade', 'ID Sistema Externo', 'Data agendada',
                                                       'Status da Atividade', 'Contrato', 'Tipo de Atividade'))
        except Exception as e:
            log.warning('K.System: não li a aba %s do consolidado: %s', aba, e)
            continue
        for r in d.to_dict('records'):
            rec = re.sub(r'^CIP\s*[_-]\s*', '', str(r.get('Recurso') or '').strip())   # "CIP _ FULANO" -> "FULANO"
            if not rec or rec.lower() == 'nan':
                continue
            st = str(r.get('Status da Atividade') or '')
            data = str(r.get('Data agendada') or '')[:10]
            ida = _norm_ct(r.get('ID Atividade'))
            tipo = str(r.get('Tipo de Atividade') or '')
            info = {'tecnico': rec, 'id_atividade_ofs': ida, 'data_agendada': data, 'tipo_atividade_wfm': tipo, 'status_wfm': st}
            g = _gos3(r.get('ID Sistema Externo'))
            if g:
                por_gos[g] = info
            if ida:
                por_id[ida] = info
            ct = _norm_ct(r.get('Contrato'))
            if ct:
                por_ct.setdefault(ct, []).append((1 if st.startswith('Conclu') else 0, data, info))
    log.info('K.System: consolidado %s — %d GOS, %d atividades, %d contratos', os.path.basename(arq), len(por_gos), len(por_id), len(por_ct))
    return por_gos, por_id, por_ct


def _tipo_bm(desc):
    d = (desc or '').lower()
    for chave, tipo in (('mesh', 'Ativação'), ('corporativ', 'Ativação Corporativo'), ('remanejamento ext', 'Remanejamento Externo'),
                        ('remanejamento int', 'Remanejamento Interno'), ('manuten', 'Reparo'), ('ativa', 'Ativação')):
        if chave in d:
            return tipo
    return ''


def achar_tecnico(item, tec):
    if not tec:
        return {}
    por_gos, por_id, por_ct = tec
    if item.get('gos') and _gos3(item['gos']) in por_gos:
        return por_gos[_gos3(item['gos'])]
    if item.get('atividade') in por_id:
        return por_id[item['atividade']]
    cands = por_ct.get(_norm_ct(item.get('contrato')), [])
    if not cands:
        return {}
    tipo = _tipo_bm(item.get('bm_descricao'))
    cands = sorted(cands, key=lambda c: (bool(tipo) and c[2]['tipo_atividade_wfm'] == tipo, c[0], c[1]), reverse=True)
    return cands[0][2]


def itens_do_bm(bm, texto, polo_por_lote):
    H, L = ler_csv(texto)
    if not H:
        return []
    ix = {h: i for i, h in enumerate(H)}
    g = lambda l, n: (l[ix[n]].strip() if n in ix and ix[n] < len(l) else '')
    out = []
    for l in L:
        status = g(l, 'Status')
        if status not in STATUS_OK:
            continue
        ident = g(l, 'Atividade')
        contrato = g(l, 'Contrato')
        sn = g(l, 'Serial Number')
        inst = re.findall(r'I:\s*([^\s;,]+)', sn)
        des = re.findall(r'D:\s*([^\s;,]+)', sn)
        materiais, servicos = [], []
        for h, i in ix.items():
            if h in COLS_FIXAS or i >= len(l):
                continue
            q = _num(l[i])
            if not q:
                continue
            m = RE_MAT.match(h)
            if m:
                ret, cod, suf, desc = m.groups()
                mat = {'grupo': _grupo(cod, desc), 'codigo_sap': cod, 'linha_ativa': 'M.%s%s' % (cod, suf),
                       'descricao': desc.split('\t')[0].strip(), 'lado': 'desinstalado' if ret else 'instalado', 'qtd': _qtd(q)}
                if mat['grupo'] == 'cabo':
                    mat['unidade'] = 'm'
                materiais.append(mat)
                continue
            s = RE_SERV.match(h)
            if s:
                partes = s.group(2).split('\t')
                servicos.append({'codigo': s.group(1), 'descricao': partes[0].strip(), 'qtd': _qtd(q),
                                 'valor_ur': _num(partes[1]) if len(partes) > 1 else None, 'unidade': partes[2].strip() if len(partes) > 2 else ''})
        if ident.upper().startswith('GOS'):
            chave = {'por': 'gos', 'valor': ident}
        elif re.fullmatch(r'\d+', contrato or '') and contrato == ident:
            chave = {'por': 'contrato', 'valor': contrato}
        elif re.fullmatch(r'\d+', contrato or ''):
            chave = {'por': 'contrato', 'valor': contrato}
        else:
            chave = {'por': 'id_atividade', 'valor': ident}
        out.append({
            'etapa': 'exportar', 'bm': bm['num'], 'bm_descricao': bm.get('descricao', ''), 'bm_servico': bm.get('servico', ''),
            'bm_fechado': bool(bm.get('fechado')), 'integrador': bm.get('integrador', ''), 'lote': bm.get('lote', ''),
            'polo': polo_por_lote.get(bm.get('lote', ''), bm.get('lote', '')),
            'atividade': ident, 'contrato': contrato, 'gos': ident if ident.upper().startswith('GOS') else '',
            'chave_ativa': chave, 'cidade': g(l, 'Cidade'), 'tipo': g(l, 'Tipo'), 'status': status,
            'verificacao': g(l, 'Verificação'), 'valor': _num(g(l, 'Valor')),
            'seriais': {'instalados': inst, 'desinstalados': des},
            'materiais': materiais, 'servicos': servicos,
        })
    return out


def exportar(cfg, drv, ativa, ate, pasta, checar_parada=lambda: None, etapa_cb=lambda *a: None, arq_consolidado=None):
    """Lê os BMs do mês de `ate` e grava ksystem_AAAAMM_<hora>.json em `pasta`. Devolve (arquivo, resumo dict)."""
    mes = '%02d/%04d' % (ate.month, ate.year)
    lotes = list(dict.fromkeys([p.get('lote_ativa') for p in cfg.get('polos', {}).values() if p.get('lote_ativa')] + LOTES_PADRAO))
    polo_por_lote = {p['lote_ativa']: nome for nome, p in cfg.get('polos', {}).items() if p.get('lote_ativa')}
    polo_por_lote.setdefault('LNA', 'LONDRINA')
    ints = ['BDX-ELEVIE']   # 11/12: pedido do Luiz — só a BDX-ELEVIE (a BDX-CIP é só baixa de material)
    try:
        drv.switch_to.window(ativa.aba)
    except Exception:
        pass
    drv.set_script_timeout(600)
    etapa_cb('rodando', 'K.System: listando os BMs de %s…' % mes)
    r = drv.execute_async_script(JS_BMS_MES, lotes, ints, mes) or {'erro': 'login'}
    if r.get('erro') == 'login':
        ativa.entrar()
        r = drv.execute_async_script(JS_BMS_MES, lotes, ints, mes) or {'erro': 'login'}
    if r.get('erro'):
        raise RuntimeError('Ativa: erro listando os BMs do mês: %s' % r['erro'])
    bms = sorted(r['bms'], key=lambda b: int(b['num']))
    tec = carregar_tecnicos(arq_consolidado)
    log.info('K.System: %d BMs de %s: %s', len(bms), mes, ', '.join(b['num'] for b in bms))
    itens, por_bm = [], []
    for k, b in enumerate(bms, 1):
        checar_parada()
        etapa_cb('rodando', 'K.System: BM %s (%d de %d)…' % (b['num'], k, len(bms)))
        c = drv.execute_async_script(JS_CSV_BM, b['num']) or {}
        if c.get('erro') or not c.get('csv'):
            log.warning('K.System: não consegui ler o CSV do BM %s: %s', b['num'], c.get('erro'))
            por_bm.append({'bm': b['num'], 'descricao': b.get('descricao', ''), 'itens': 0, 'erro': c.get('erro') or 'vazio'})
            continue
        its = itens_do_bm(b, c['csv'], polo_por_lote)
        for it in its:
            info = achar_tecnico(it, tec)
            it['tecnico'] = info.get('tecnico', '')
            it['id_atividade_ofs'] = info.get('id_atividade_ofs', '')
            it['data_agendada'] = info.get('data_agendada', '')
            it['tipo_atividade_wfm'] = info.get('tipo_atividade_wfm', '')
        itens.extend(its)
        por_bm.append({'bm': b['num'], 'lote': b.get('lote'), 'descricao': b.get('descricao', ''), 'fechado': bool(b.get('fechado')), 'itens': len(its)})
    agora = dt.datetime.now()
    dados = {'origem': 'Atlas - exportação K.System (BMs do mês)', 'versao_formato': 1, 'gerado_em': agora.isoformat(timespec='seconds'),
             'mes': mes, 'status_incluidos': list(STATUS_OK), 'total_bms': len(bms), 'total_itens': len(itens),
             'itens_sem_tecnico': sum(1 for i in itens if not i.get('tecnico')),
             'bms': por_bm, 'itens': itens}
    os.makedirs(pasta, exist_ok=True)
    arq = os.path.join(pasta, 'ksystem_%04d%02d_%s.json' % (ate.year, ate.month, agora.strftime('%Y%m%d_%H%M')))
    with open(arq, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=1)
    log.info('K.System: %d itens de %d BMs gravados em %s', len(itens), len(bms), arq)
    return arq, {'bms': len(bms), 'itens': len(itens)}
