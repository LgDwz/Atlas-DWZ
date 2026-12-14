# -*- coding: utf-8 -*-
"""
Relatório único da resolução de boletins (23/11): ativações + reparos com troca de ONT na mesma planilha,
com o MOTIVO de cada item que não foi resolvido e O QUE FAZER com ele.
"""
import logging
import os
import re
import datetime as dt
log = logging.getLogger('orquestrador')

# (padrão no motivo, motivo curto, o que fazer, ONDE está o problema) — o primeiro que casar vale
# 14/12 (Luiz): "quero saber o porquê — se está fora da IQ09, se está sem inventário etc." → coluna "Onde está o problema"
IQ09, WFM, OLT, ATIVA, MAO, SIS, REP = ('IQ09 / logística', 'Inventário do WFM (técnico)', 'OLT Cloud', 'Item no Ativa',
                                        'Fazer à mão (fora da regra do Atlas)', 'Sistema — rodar de novo', 'Serial repetido / estoque do técnico')
REGRAS4 = [
    # 14/12: trava de serial repetido e quantidade absurda (inventario_site.py)
    (r'SERIAL REPETIDO', 'ONT/serial repetido em outro contrato', 'Ver qual dos contratos usou a ONT de verdade; corrigir o inventário do outro no WFM.', REP),
    (r'ONTs instaladas na mesma atividade|ONTs aplicadas|estoque do técnico', 'Inventário com várias ONTs (estoque do técnico)', 'Pedir para corrigir o inventário da atividade no WFM (deixar só a ONT usada).', REP),
    (r'conectores \(máx', 'Conectores demais no inventário', 'Conferir com o técnico quantos conectores usou e corrigir no WFM.', REP),
    (r'Causa e solução da falha não combinam', 'Causa e solução da falha não combinam',
     'Conferir no WFM com o técnico qual foi o serviço e pedir a correção da causa/solução (ou lançar à mão).', WFM),
    (r'obs do técnico fala em troca de ONT', 'Obs do técnico fala em troca de ONT, mas a solução não é troca',
     'Ver no WFM se a ONT foi trocada: se foi, pedir a correção da solução para "Substituição ONT/EDD".', WFM),
    (r'obs do técnico diz que não trocou', 'Solução é troca de ONT, mas a obs diz que não trocou',
     'Conferir no WFM se houve troca e pedir a correção da solução.', WFM),
    (r'inventário tem ONT instalada .* mas a solução não é troca', 'Tem ONT nova no inventário, mas a solução não é troca',
     'Ver no WFM se houve troca de ONT: se houve, pedir a correção da solução; se não, tirar a ONT do inventário.', WFM),
    (r'sem drop no inventário', 'Solução é troca de drop, mas não tem drop no inventário', 'Pedir para o técnico baixar o drop no inventário do WFM.', WFM),
    (r'conector\(es\), mas a solução é só RAT', 'Tem conector no inventário, mas a solução é só RAT',
     'Ver se o técnico refez conector: se sim, pedir a correção da solução/obs; se não, tirar o conector do inventário.', WFM),
    # 24/11: reparo sem troca — o serial da ONT do cliente vem do OLT Cloud
    (r'PX3321', 'ONT Zyxel PX3321-T1 (o Atlas não faz Zyxel)', 'Pegar o serial S254E/S264E da ONT no WFM/IQ09 e lançar à mão.', MAO),
    (r'não achado no OLT Cloud', 'Contrato não achado no OLT Cloud', 'Procurar a ONT do cliente no OLT Cloud (pelo nome/endereço) e colocar o serial à mão.', OLT),
    (r'mais de uma ONU|mais de uma ONT', 'Mais de uma ONT no contrato (OLT Cloud)', 'Ver qual ONT é a do cliente e colocar o serial à mão.', OLT),
    (r'OLT Cloud.*(offline|LOSS|inativ|sem energia)|(offline|LOSS).*OLT Cloud|não está online no OLT', 'ONT offline no OLT Cloud',
     'Conferir o serial da ONT do cliente e colocar à mão.', OLT),
    (r'OLT Cloud não abriu|VPN', 'OLT Cloud fora (VPN)', 'Ligar a VPN e rodar o Resolver de novo.', OLT),
    (r'no such window|invalid session|tab crashed|disconnected|web view not found|Perdi o Chrome|O Chrome caiu',
     'O Chrome caiu no meio', 'Não é problema do item: rodar o Resolver de novo.', SIS),
    (r'Sem cabo no WFM', 'Sem cabo no inventário do WFM',
     'Ver com o técnico se usou cabo. Se usou cabo que já existia, pedir para escrever isso na observação do WFM (ou lançar à mão).', WFM),
    (r'Item travado', 'Item travado no Ativa (campos bloqueados)', 'Pedir a liberação do item no Ativa e rodar de novo.', ATIVA),
    (r'Contrato não achado', 'Ativação não está no consolidado', 'Conferir no WFM se a ativação foi concluída e rodar o Inserir antes.', WFM),
    (r'Mais de uma ativação', 'Mais de uma ativação para o contrato', 'Ver no WFM qual é a ativação certa e lançar à mão.', MAO),
    (r'Contrato aparece \d+ vezes|Duplicad', 'Item duplicado', 'Ver qual dos itens duplicados fica e excluir o outro.', ATIVA),
    (r'Produtos Adicionais dizem', 'Qtde de MESH do contrato ≠ inventário', 'Conferir no WFM quantos MESH foram instalados e corrigir o inventário ou o produto.', WFM),
    (r'Sem ONT com serial', 'Sem ONT com serial no inventário do WFM', 'Pedir para o técnico baixar a ONT no inventário do WFM.', WFM),
    (r'Sem inventário', 'Sem inventário no WFM', 'Pedir para o técnico baixar o inventário no WFM.', WFM),
    (r'tamanho errado', 'Serial com tamanho errado', 'Conferir o serial da ONT no WFM (digitado errado).', WFM),
    (r'depósito', 'Serial em outro depósito', 'Pedir transferência do serial para o depósito do polo.', IQ09),
    (r'não consta na IQ09|não está na IQ09', 'Serial fora da IQ09', 'Verificar com a logística se a ONT existe e em que depósito está.', IQ09),
    (r'Sem a linha M\.|Não existe linha M\.', 'Falta linha de material no item do Ativa', 'Pedir para incluir a linha no item e rodar de novo.', ATIVA),
    (r'Tipo de serviço do item|tipo de serviço errado|sem RAT\.HH', 'Tipo de serviço errado no item', 'Pedir a correção do tipo de serviço do item.', ATIVA),
    (r'Sem NAP', 'Sem NAP', 'Pegar a NAP e lançar à mão.', WFM),
    (r'não apareceu na pesquisa|pesquisa do OFS|botão Inventário', 'Não achou a atividade no WFM', 'Abrir a atividade no WFM e conferir; rodar de novo.', SIS),
    (r'Não abriu o formulário', 'O item não abriu no Ativa', 'Rodar de novo; se repetir, abrir o item no Ativa.', SIS),
    (r'desinstalada sem serial', 'ONT retirada sem serial no WFM', 'Pedir para o técnico colocar o serial da ONT retirada.', WFM),
    (r'Inventário não mostra 1 ONT instalada', 'Não é troca simples de ONT', 'Inventário diferente de 1 ONT instalada + 1 retirada: resolver à mão.', WFM),
    (r'outro equipamento', 'Tem outro equipamento além da ONT', 'Resolver à mão (roteador/AP fora da regra).', MAO),
    (r'nenhuma linha de ONT', 'Item sem linha de ONT', 'Pedir para incluir a linha da ONT no item.', ATIVA),
    (r'Campos que não aceitaram', 'O Ativa não aceitou algum campo', 'Abrir o item e conferir o campo citado.', ATIVA),
    (r'Não submeteu', 'O Ativa não aceitou o envio', 'Abrir o item no Ativa e ver o aviso.', ATIVA),
]
REGRAS = [r[:3] for r in REGRAS4]   # compatibilidade
# avisos que vão no Detalhe mas não são o motivo (14/12: inventário do site)
RE_SO_AVISO = re.compile(r'^\s*(Material do inventário do SITE|WFM × site|Rejeitado no Ativa|Serial da ONT do OLT Cloud|Código \d+ do WFM trocado|NAP pega|Sem NAP — usado|Conector .* lançado na linha)', re.I)


def classificar3(motivo):
    """(motivo curto, o que fazer, onde está o problema)."""
    partes = [p for p in str(motivo or '').split('|') if p.strip() and not RE_SO_AVISO.match(p)]
    m = ' | '.join(partes)
    for pad, curto, fazer, onde in REGRAS4:
        if re.search(pad, m, re.I):
            return curto, fazer, onde
    # o 1º trecho costuma ser só o tipo ("Sem troca de ONT (...)"): mostra o trecho seguinte, que é o motivo de verdade
    trechos = [p.strip() for p in partes if not re.match(r'^\s*Sem troca de ONT \(', p)] or [p.strip() for p in partes]
    return ((trechos[0][:80] if trechos else '') or 'Sem motivo'), 'Abrir o item e ver o detalhe.', 'Outros'


def classificar(motivo):
    c, f, _ = classificar3(motivo)
    return c, f


def no_ativa(res, motivo):
    """Como o item ficou no Ativa depois da rodada."""
    r, m = str(res or ''), str(motivo or '')
    if r.startswith('Submetido'):
        return 'Submetido'
    if r.startswith('Salvo'):
        return 'Salvo (não submetido)'
    if r.startswith('Rejeit') or 'Rejeitado no Ativa' in m:
        return 'Rejeitado'
    if r.startswith(('OK', 'Rejeitaria')):
        return 'Nada (modo teste)'
    return 'Em Preenchimento (sem mexer)'


def _limpo(motivo):
    m = str(motivo or '')
    if re.search(r'Message:|Stacktrace|Session info', m):
        return 'O Chrome caiu no meio (%s)' % re.sub(r'\s+', ' ', m.split('\n')[0].replace('Message:', '')).strip()[:80]
    return m


def _status(res):
    r = str(res or '')
    if r.startswith(('Submetido', 'Salvo', 'OK')):
        return 'Resolvida'
    if r.startswith(('Rejeit',)):
        return 'Rejeitada'
    if r.startswith('Erro'):
        return 'Erro'
    return 'Não resolvida'


def salvar(pasta, rel_atv, rel_rep, modo):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    linhas = []
    for tipo, rel in (('Ativação', rel_atv or []), ('Reparo', rel_rep or [])):
        for l in rel:
            st = _status(l.get('Resultado'))
            mot = _limpo(l.get('Motivo / observação'))
            curto, fazer, onde = classificar3(mot) if st != 'Resolvida' else ('', '', '')
            linhas.append({'Tipo': tipo, 'Polo': l.get('Polo', ''), 'BM': l.get('BM', ''), 'Item': l.get('Item', ''),
                           'Contrato': l.get('Contrato', ''), 'GOS': l.get('GOS', ''), 'ID Atividade OFS': l.get('ID Atividade OFS', ''),
                           'Situação': st, 'Resultado no Ativa': l.get('Resultado', ''), 'Por que não resolveu': curto, 'O que fazer': fazer,
                           'Onde está o problema': onde, 'Ficou no Ativa como': no_ativa(l.get('Resultado'), mot),
                           'Detalhe': mot, 'O que foi lançado': l.get('O que foi lançado', ''),
                           'ONT': l.get('ONT') or l.get('ONT nova') or '', 'ONT retirada': l.get('ONT retirada', '')})
    wb = Workbook()
    cab = PatternFill('solid', fgColor='1F2937')
    fb = Font(bold=True, color='FFFFFF', name='Arial', size=10)
    fn = Font(name='Arial', size=10)
    cores = {'Resolvida': 'DCFCE7', 'Rejeitada': 'FEE2E2', 'Não resolvida': 'FEF3C7', 'Erro': 'FED7AA'}

    # ── Resumo ──
    ws = wb.active
    ws.title = 'Resumo'
    ws.append(['Resolução de boletins — %s (modo %s)' % (dt.datetime.now().strftime('%d/%m/%Y %H:%M'), modo)])
    ws['A1'].font = Font(bold=True, size=14, name='Arial')
    ws.append([])
    ws.append(['', 'Resolvidas', 'Rejeitadas', 'Não resolvidas', 'Erro', 'Total'])
    for c in ws[3]:
        c.font, c.fill = fb, cab
    for tipo in ('Ativação', 'Reparo'):
        ls = [l for l in linhas if l['Tipo'] == tipo]
        ws.append([tipo] + [sum(1 for l in ls if l['Situação'] == s) for s in ('Resolvida', 'Rejeitada', 'Não resolvida', 'Erro')] + [len(ls)])
    # 14/12 (Luiz): onde está o problema de cada item que não foi resolvido (inclui os rejeitados)
    nres = [l for l in linhas if l['Situação'] != 'Resolvida']
    ws.append([])
    ws.append(['Onde está o problema', 'Ativação', 'Reparo', 'Total'])
    for c in ws[ws.max_row]:
        c.font, c.fill = fb, cab
    ondes = {}
    for l in nres:
        o = ondes.setdefault(l['Onde está o problema'], {'Ativação': 0, 'Reparo': 0})
        o[l['Tipo']] = o.get(l['Tipo'], 0) + 1
    for onde, d in sorted(ondes.items(), key=lambda kv: -sum(kv[1].values())):
        ws.append([onde, d.get('Ativação', 0), d.get('Reparo', 0), sum(d.values())])
    ws.append([])
    ws.append(['Por que não resolveu', 'Tipo', 'Qtde', 'O que fazer', 'Onde está o problema', 'Ficou no Ativa como'])
    for c in ws[ws.max_row]:
        c.font, c.fill = fb, cab
    cont = {}
    for l in nres:
        k = (l['Por que não resolveu'], l['Tipo'])
        e = cont.setdefault(k, [0, l['O que fazer'], l['Onde está o problema'], {}])
        e[0] += 1
        e[3][l['Ficou no Ativa como']] = e[3].get(l['Ficou no Ativa como'], 0) + 1
    for (curto, tipo), (n, fazer, onde, fic) in sorted(cont.items(), key=lambda kv: -kv[1][0]):
        ws.append([curto, tipo, n, fazer, onde, ', '.join('%s: %d' % kv for kv in sorted(fic.items(), key=lambda kv: -kv[1]))])
    for col, w in zip('ABCDEF', (44, 22, 14, 80, 30, 30)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.font != fb:
                c.font = fn
            c.alignment = Alignment(vertical='top', wrap_text=True)

    def aba(titulo, filtro, cols):
        w = wb.create_sheet(titulo)
        w.append(cols)
        for c in w[1]:
            c.font, c.fill = fb, cab
            c.alignment = Alignment(vertical='center', wrap_text=True)
        for l in sorted((x for x in linhas if filtro(x)), key=lambda x: (x['Tipo'], x['Onde está o problema'], x['Por que não resolveu'], str(x['Polo']), str(x['Item']))):
            w.append([l[c] for c in cols])
            f = PatternFill('solid', fgColor=cores.get(l['Situação'], 'FFFFFF'))
            for c in w[w.max_row]:
                c.font = fn
                c.alignment = Alignment(vertical='top', wrap_text=True)
                if c.column == cols.index('Situação') + 1:
                    c.fill = f
        larg = {'Tipo': 20, 'Polo': 12, 'BM': 8, 'Item': 10, 'Contrato': 11, 'GOS': 21, 'ID Atividade OFS': 12, 'Situação': 14,
                'Resultado no Ativa': 18, 'Por que não resolveu': 34, 'Onde está o problema': 24, 'Ficou no Ativa como': 18, 'O que fazer': 50, 'Detalhe': 60, 'O que foi lançado': 60, 'ONT': 18, 'ONT retirada': 18}
        for i, c in enumerate(cols, 1):
            w.column_dimensions[get_column_letter(i)].width = larg.get(c, 14)
        w.freeze_panes = 'A2'
        w.auto_filter.ref = w.dimensions
    aba('Não resolvidas', lambda l: l['Situação'] != 'Resolvida',
        ['Tipo', 'Polo', 'BM', 'Item', 'Contrato', 'GOS', 'ID Atividade OFS', 'Situação', 'Onde está o problema', 'Por que não resolveu',
         'O que fazer', 'Ficou no Ativa como', 'Detalhe'])
    aba('Resolvidas', lambda l: l['Situação'] == 'Resolvida',
        ['Tipo', 'Polo', 'BM', 'Item', 'Contrato', 'GOS', 'ID Atividade OFS', 'Situação', 'Resultado no Ativa', 'ONT', 'ONT retirada', 'O que foi lançado', 'Detalhe'])
    os.makedirs(pasta, exist_ok=True)
    nome = os.path.join(pasta, 'resolucao_%s.xlsx' % dt.datetime.now().strftime('%Y%m%d_%H%M'))
    wb.save(nome)
    try:   # 09/12: JSON para o K.System — se falhar, não atrapalha o Excel
        salvar_json(nome, rel_atv, rel_rep, modo)
    except Exception as e:   # 11/12: registra no log em vez de esconder
        log.warning('JSON do K.System não foi gravado (%s) — o Excel saiu normal.', e)
    return nome


# ═════════════ 09/12: exportação em JSON (para importar no K.System) ═════════════
COD_CABO_JSON = '20014434'
CONECTORES_JSON = ('15022859', '31002111', '31007337', '15022997')


def _num_json(v):
    try:
        f = float(str(v).replace(',', '.'))
        return int(f) if f == int(f) else f
    except Exception:
        return None


def _sap(linha):
    m = re.search(r'(\d{6,})', str(linha or ''))
    return m.group(1) if m else None


def _grupo(cod):
    if cod == COD_CABO_JSON:
        return 'cabo'
    if cod in CONECTORES_JSON:
        return 'conector'
    return 'equipamento'


def decompor_lancado(lancado):
    """'AT.01=1; M.41000010B=1 4857...; cabo 84m; conector 15022859=2' -> (materiais, servicos, nao_entendido)"""
    mats, servs, resto = [], [], []
    for t in [x.strip() for x in str(lancado or '').split(';') if x.strip()]:
        m = re.match(r'cabo\s+([\d.,]+)\s*m', t, re.I)
        if m:
            mats.append({'grupo': 'cabo', 'codigo_sap': COD_CABO_JSON, 'linha_ativa': 'M.%sB' % COD_CABO_JSON, 'lado': 'instalado',
                         'qtd': _num_json(m.group(1)), 'unidade': 'm'})
            continue
        m = re.match(r'conector\s+(M\.)?(\d+)([A-Z]*)=([\d.,]+)', t, re.I)
        if m:
            mats.append({'grupo': 'conector', 'codigo_sap': m.group(2), 'linha_ativa': 'M.%s%s' % (m.group(2), m.group(3) or 'B'),
                         'lado': 'instalado', 'qtd': _num_json(m.group(4)), 'padrao_sem_inventario': 'padrão' in t})
            continue
        m = re.match(r'(ONT nova|ONT retirada|retirada)?\s*(M\.(\d+)[A-Z]*)=([\d.,]+)\s*(\S*)', t, re.I)
        if m:
            cod = m.group(3)
            lado = 'desinstalado' if (m.group(1) or '').lower().endswith('retirada') else 'instalado'
            mats.append({'grupo': _grupo(cod), 'codigo_sap': cod, 'linha_ativa': m.group(2), 'lado': lado,
                         'qtd': _num_json(m.group(4)), 'serial': m.group(5) or None})
            continue
        m = re.match(r'([A-Z]+\.[A-Z0-9]+)=([\d.,]+)\s*(\w*)', t)
        if m:
            sv = {'codigo': m.group(1), 'qtd': _num_json(m.group(2))}
            if m.group(3):
                sv['unidade'] = m.group(3)
            servs.append(sv)
            continue
        resto.append(t)
    return mats, servs, resto


def salvar_json(nome_xlsx, rel_atv, rel_rep, modo):
    """Grava <mesmo nome do Excel>.json com um registro por item da resolução (resolvidos e não resolvidos)."""
    import json
    itens = []
    for tipo, rel in (('Ativação', rel_atv or []), ('Reparo', rel_rep or [])):
        for l in rel:
            st = _status(l.get('Resultado'))
            mats, servs, resto = decompor_lancado(l.get('O que foi lançado'))
            ont_cli = l.get('ONT') or l.get('ONT nova') or None
            tem_eq = any(x['grupo'] == 'equipamento' and x['lado'] == 'instalado' for x in mats)
            mot = _limpo(l.get('Motivo / observação'))
            curto, fazer, onde = classificar3(mot) if st != 'Resolvida' else ('', '', '')
            itens.append({
                'etapa': 'resolver', 'chave_ativa': _chave_ativa(tipo, str(l.get('Contrato') or '') or None, l.get('GOS') or None, str(l.get('ID Atividade OFS') or '') or None),
                'tipo': tipo, 'polo': l.get('Polo') or None, 'bm': str(l.get('BM') or '') or None, 'item': str(l.get('Item') or '') or None,
                'contrato': str(l.get('Contrato') or '') or None, 'gos': l.get('GOS') or None,
                'id_atividade_ofs': str(l.get('ID Atividade OFS') or '') or None, 'nap': l.get('NAP') or None,
                'situacao': st, 'resultado_ativa': l.get('Resultado') or None,
                # serial da ONT do cliente quando não houve troca (vem do OLT Cloud/cabeçalho) — não é movimento de estoque
                'ont_cliente_sem_troca': ont_cli if (ont_cli and not tem_eq) else None,
                'materiais': mats, 'servicos': servs, 'nao_interpretado': resto or None,
                'motivo': curto or None, 'o_que_fazer': fazer or None, 'onde_esta_o_problema': onde or None,
                'ficou_no_ativa': no_ativa(l.get('Resultado'), mot), 'detalhe': mot or None})
    out = {'origem': 'Atlas - resolução de boletins', 'versao_formato': 1,
           'gerado_em': dt.datetime.now().isoformat(timespec='seconds'), 'modo': modo, 'total_itens': len(itens), 'itens': itens}
    nome = os.path.splitext(nome_xlsx)[0] + '.json'
    with open(nome, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    return nome


def janela_caiu(rel):
    """True se a lista terminou com o Chrome morto (vários erros de janela/sessão)."""
    n = sum(1 for l in rel or [] if str(l.get('Resultado', '')).startswith('Erro')
            and re.search(r'no such window|invalid session|tab crashed|disconnected|web view not found', str(l.get('Motivo / observação', '')), re.I))
    return n >= 3


# ═════════════ relatório do INSERIR no mesmo modelo (23/11: o Luiz pediu para padronizar) ═════════════
REGRAS_INSERIR = [
    (r'NÃO EXISTE ATIVAÇÃO', 'Contrato sem ativação no Ativa', 'Conferir o contrato no WFM; se estiver certo, abrir a ativação no Ativa e lançar à mão.'),
    (r'não suportado|não tem "', 'A automação não faz esse tipo', 'Lançar à mão no Ativa.'),
    (r'histórico da CIP', 'A automação acha que já lançou', 'Usar "Destravar" e rodar de novo (ou lançar à mão).'),
    (r'travada|tentativas esgotadas', 'Já tentou várias vezes e não entrou', 'Lançar à mão ou usar "Destravar" e rodar de novo.'),
    (r'só conferência', 'Rodou só a conferência', 'Rodar o Inserir sem "Só conferir" para lançar.'),
    (r'sess|expir|Failed to fetch|login', 'A sessão do Ativa caiu', 'Rodar o Inserir de novo (não abrir o Ativa em outro lugar enquanto roda).'),
    (r'tentou e não entrou', 'A automação tentou e não entrou', 'Rodar de novo; se repetir, ver o detalhe e lançar à mão.'),
]


def _classificar_ins(sit, det):
    txt = '%s | %s' % (sit, det)
    for pad, curto, fazer in REGRAS_INSERIR:
        if re.search(pad, txt, re.I):
            return curto, fazer
    return sit, 'Ver o detalhe.'


def salvar_inserir(nome, linhas, resumo, dias_baixados, cols):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    cab = PatternFill('solid', fgColor='1F2937')
    fb = Font(bold=True, color='FFFFFF', name='Arial', size=10)
    fn = Font(name='Arial', size=10)
    for l in linhas:
        if l.get('Situação') == 'Lançada':
            l['Por que não entrou'], l['O que fazer'] = '', ''
        else:
            l['Por que não entrou'], l['O que fazer'] = _classificar_ins(l.get('Situação', ''), l.get('Detalhe', ''))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Resumo'
    ws.append(['Inserir atividades — %s' % dt.datetime.now().strftime('%d/%m/%Y %H:%M')])
    ws['A1'].font = Font(bold=True, size=14, name='Arial')
    ws.append([])
    for k, v in resumo:
        ws.append([k, v])
    ws.append([])
    ws.append(['Por polo e tipo', '', 'Lançadas', 'Não lançadas', 'Total'])
    for c in ws[ws.max_row]:
        c.font, c.fill = fb, cab
    grupos = {}
    for l in linhas:
        g = grupos.setdefault((l.get('Polo', ''), l.get('Tipo de Atividade', '')), [0, 0])
        g[0 if l.get('Situação') == 'Lançada' else 1] += 1
    for (polo, tipo), (ok, nao) in sorted(grupos.items()):
        ws.append([polo, tipo, ok, nao, ok + nao])
    ws.append([])
    ws.append(['Por que não entrou', '', 'Qtde', 'O que fazer'])
    for c in ws[ws.max_row]:
        c.font, c.fill = fb, cab
    cont = {}
    for l in linhas:
        if l.get('Situação') != 'Lançada':
            cont.setdefault(l['Por que não entrou'], [0, l['O que fazer']])[0] += 1
    for curto, (n, fazer) in sorted(cont.items(), key=lambda kv: -kv[1][0]):
        ws.append([curto, '', n, fazer])
    if dias_baixados:
        ws.append([])
        ws.append(['Arquivos baixados do OFS: ' + ', '.join(map(str, dias_baixados))])
    for col, w in zip('ABCDE', (46, 24, 12, 80, 10)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.font != fb:
                c.font = fn
            c.alignment = Alignment(vertical='top', wrap_text=True)

    cores = {'Lançada': 'DCFCE7'}

    def aba(titulo, itens, colunas):
        w = wb.create_sheet(titulo)
        w.append(colunas)
        for c in w[1]:
            c.font, c.fill = fb, cab
            c.alignment = Alignment(vertical='center', wrap_text=True)
        for l in itens:
            w.append([l.get(c, '') for c in colunas])
            for c in w[w.max_row]:
                c.font = fn
                c.alignment = Alignment(vertical='top', wrap_text=True)
            sc = w.cell(row=w.max_row, column=colunas.index('Situação') + 1)
            sc.fill = PatternFill('solid', fgColor=cores.get(l.get('Situação'), 'FEF3C7'))
        larg = {'Polo': 11, 'Aba Google': 12, 'Tipo de Atividade': 20, 'Data agendada': 12, 'Recurso': 26, 'ID Atividade': 12,
                'ID Sistema Externo': 16, 'Contrato': 11, 'Nome': 26, 'Cidade': 16, 'Tarefa': 14, 'Situação': 30,
                'Por que não entrou': 32, 'O que fazer': 48, 'Detalhe': 55}
        for i, c in enumerate(colunas, 1):
            w.column_dimensions[get_column_letter(i)].width = larg.get(c, 14)
        w.freeze_panes = 'A2'
        w.auto_filter.ref = w.dimensions
    base = [c for c in cols if c not in ('Situação', 'Detalhe')]
    nao = sorted((l for l in linhas if l.get('Situação') != 'Lançada'), key=lambda l: (l['Por que não entrou'], str(l.get('Polo')), str(l.get('Tipo de Atividade'))))
    aba('Não lançadas', nao, base + ['Situação', 'Por que não entrou', 'O que fazer', 'Detalhe'])
    aba('Lançadas', [l for l in linhas if l.get('Situação') == 'Lançada'], base + ['Situação', 'Detalhe'])
    wb.save(nome)
    try:   # 09/12: JSON para o K.System — se falhar, não atrapalha o Excel
        salvar_json_inserir(nome, linhas)
    except Exception as e:   # 11/12: registra no log em vez de esconder
        log.warning('JSON do K.System não foi gravado (%s) — o Excel saiu normal.', e)
    return nome


def _chave_ativa(tipo, contrato, gos, id_ativ):
    """Como o item é achado no Ativa: RDM pelo ID da atividade, reparo pelo GOS, o resto pelo contrato."""
    t = str(tipo or '').upper()
    if 'RDM' in t:
        return {'por': 'id_atividade', 'valor': id_ativ}
    if re.search(r'REPARO|MANUT', t) and gos:
        return {'por': 'gos', 'valor': gos}
    return {'por': 'contrato', 'valor': contrato}


def salvar_json_inserir(nome_xlsx, linhas):
    """Grava <mesmo nome do Excel>.json: todas as atividades do consolidado que o Inserir tratou (ativação, reparo,
    MESH, remanejamento externo/interno, RDM…), no mesmo padrão do JSON da resolução (sem materiais — eles vêm no Resolver)."""
    import json
    itens = []
    for l in linhas:
        tipo, contrato = l.get('Tipo de Atividade') or None, str(l.get('Contrato') or '') or None
        gos, ida = l.get('ID Sistema Externo') or None, str(l.get('ID Atividade') or '') or None
        dta = l.get('Data agendada')
        itens.append({'etapa': 'inserir', 'tipo': tipo, 'polo': l.get('Polo') or None, 'aba': l.get('Aba Google') or None,
                      'data_agendada': dta.isoformat() if hasattr(dta, 'isoformat') else (str(dta) if dta else None),
                      'tecnico': l.get('Recurso') or None, 'contrato': contrato, 'gos': gos, 'id_atividade_ofs': ida,
                      'chave_ativa': _chave_ativa(tipo, contrato, gos, ida), 'cliente': l.get('Nome') or None, 'cidade': l.get('Cidade') or None,
                      'tarefa': l.get('Tarefa') or None, 'situacao': l.get('Situação') or None,
                      'motivo': l.get('Por que não entrou') or None, 'o_que_fazer': l.get('O que fazer') or None, 'detalhe': l.get('Detalhe') or None,
                      'materiais': [], 'servicos': []})
    out = {'origem': 'Atlas - inserir atividades', 'versao_formato': 1, 'gerado_em': dt.datetime.now().isoformat(timespec='seconds'),
           'total_itens': len(itens), 'itens': itens}
    j = os.path.splitext(nome_xlsx)[0] + '.json'
    with open(j, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=2, default=str)
    return j
