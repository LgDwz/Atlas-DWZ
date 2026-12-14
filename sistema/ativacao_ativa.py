# -*- coding: utf-8 -*-
"""
Módulo ATIVAÇÃO do Orquestrador CIP — preenche no Ativa os itens "Em Preenchimento" dos BMs
de Ativação GPON e Ativação Corporativo, seguindo as regras do modulos/MODULO_ATIVACAO.md.

Fontes: WFM/OFS (Nap, Splitter, Observações do Fechamento, Inventário), COB (NAP, se o WFM não tiver; login pedido no início) e IQ09 (EXPORT*.xlsx).
NAP: Nap do WFM -> NAP do COB -> Splitter do WFM.

Modos (config "ativacao_modo"):
  teste    -> só lê e monta o plano; NÃO grava nada no Ativa (padrão)
  salvar   -> preenche e clica "Apenas Salvar" (não submete, não rejeita)
  submeter -> preenche e "Submeter para Aprovação"; SN fora da IQ09 -> Reprovar com a mensagem padrão

Tudo que ele não conseguir vai para o relatório com o motivo.
"""
import os
import re
import glob
import time
import json
import logging
import datetime as dt
from collections import defaultdict

log = logging.getLogger('orquestrador')

DEPOSITO_POLO = {'CEL': '2660', 'CTA': '2610', 'MAT': '2830'}
DESC_BMS = ['Ativação GPON', 'Ativação Corporativo', 'Ativação MESH']
TIPOS_OFS = {'Ativação GPON': ['Ativação'], 'Ativação Corporativo': ['Ativação Corporativo', 'Ativação'], 'Ativação MESH': ['Ativação']}
COD_CABO = '20014434'
CONECTORES = ['15022859', '31002111', '31007337', '15022997']
# 24/11: o 15022997 do WFM não tem linha em nenhum BM — vai na M.15022859B (mesmo conector de campo drop).
# Os outros tipos têm linha própria onde existem (CEL: 31002111 rosca azul; CTA: 31007337 OptiTap) e não se misturam.
CONECTOR_EQUIV = {'15022997': '15022859'}
FORA_DO_ATIVA = {'15004589', '15015076', '15002803',
                 '31001041', '31001055', '31001557'}   # 24/11 (Luiz): roldana 2R, suporte roldana e tubo termocontrátil não têm linha no Ativa
RE_FORA = re.compile(r'PLAQUETA|ESTICADOR|PARAFUSO|GRAMPO|FITA|PROTETOR|ABRACADEIRA|ABRAÇADEIRA|ESPIRAL|ROLDANA|TERMOCONTR', re.I)


def fora_do_ativa_linha(l):
    """10/12: linha de material do item que não deve ficar lançada (espiral tube etc. — sem estoque).
    A Ativa pré-preenche o material do WFM; o Resolver zera essas linhas."""
    cod = str(l.get('cod') or '')
    m = re.match(r'^M\.(\d+)B*$', cod)
    return bool(m) and (m.group(1) in FORA_DO_ATIVA or bool(RE_FORA.search(str(l.get('desc') or ''))))
RE_EQUIP = re.compile(r'\bONT\b|\bONU\b|MESH|ROTEADOR|K562|EDGE', re.I)
# 17/11: regra recalibrada com 220 ativações aprovadas SEM cabo em 10/2026 (pega 148 das 183 com obs; 13 falsos de 1196)
_OBJ_CABO=r'(drop|droop|cabo|cabos|cabeamento|capeamento|fibra|rede\s+(da\s+)?l[ií]gga|instala\w*\s+(da\s+)?l[ií]gga|l[ií]gga|internet\s+conosco|ativa\w+\s+(padr\w+\s+)?l[ií]gga)'
RE_CABO_EXISTENTE = re.compile(
 r'reutiliz\w*\s+(o\s+|do\s+|de\s+|a\s+)?(drop|dorp|cabo|fibra|cabeamento)|(drop|dorp|cabo|fibra|cabeamento)\s+reutiliz|reaproveit\w*\s+(o\s+|do\s+|de\s+|a\s+)?(drop|dorp|cabo|fibra|cabeamento)|'
 r'(drop|droop|cabo|cabeamento|capeamento|fibra|rede)\w*\s+(da\s+l[ií]gga\s+|l[ií]gga\s+|nosso\s+|nossa\s+)?(j[aá]\s+)?(existente|que\s+(j[aá]\s+)?(havia|tinha|estava|existia|vi|tem)|j[aá]\s+(estava|existia|existente|instalad))|'
 r'(j[aá]|ainda|jab?)\s*(possu[ií]\w*|tinha|havia|estava|existia\w*|existe|tem)\.?\s+(o\s+|a\s+|um\s+|uma\s+|os\s+)?(nosso\s+|nossa\s+)?'+_OBJ_CABO+r'|'
 r'(j[aá]\s+)?(foi|era)\s+(nosso\s+)?cliente|cliente\s+anterior|morador\s+anterior|antigo\s+morador|morador\s+antigo|cliente\s+antigo|'
 r'troca\w*\s+(de\s+|o\s+|a\s+)?titular|mudan[cç]a\s+de\s+titular|titularidade|'
 r'n[aã]o\s+(foi\s+)?(precis\w+|necess\w+)\s+(passar|lan[cç]ar|puxar|utilizar|usar)\s+(outro\s+|novo\s+)?(drop|cabo)|'
 r'sem\s+(uso\s+de\s+)?(cabo|drop)|n[aã]o\s+(foi\s+)?(utilizad|usad)\w*\s+(cabo|drop)|'
 r'(cabo|drop|fibra)\s+(j[aá]\s+)?(estava\s+|instalad\w*\s+)?no\s+local|fibra\s+nossa|j[aá]\s+tinha\s+l[ií]gga|j[aá]\s+era\s+(cliente\s+)?l[ií]gga|'
 r'(rede|cabeamento)\s+(da\s+)?l[ií]gga\s+j[aá]\s+existente|(re)?aproveitamento\s+de\s+instala\w*|reutiliz\w*\s+(o\s+)?mesmo|'
 r'j[aá]\s+com\s+(drop|cabo)|possu[ií]a\s+(uma\s+)?ativa\w*|tinha\s+l[ií]gga|cabo\s+\w+(\s+\w+)?\s+(para\s+\w+\s+)?j[aá]\s+existente', re.I)

MSG_REJEITA_IQ09 = 'SN informado não consta na IQ09 – verificar com a logística'
COLS_REL_ATV = ['Polo', 'BM', 'Tipo BM', 'Item', 'Contrato', 'ID Atividade OFS', 'NAP', 'ONT', 'O que foi lançado', 'Resultado', 'Motivo / observação']


def norm_contrato(v):
    """2435649 / 2435649.0 / '2435649.0' / ' 2435649 ' -> '2435649'. GOS-... fica como está."""
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    s = re.sub(r'\.0+$', '', s)
    return s if s.upper().startswith('GOS') else re.sub(r'\D', '', s)


# ═════════════════════════════ inventário do WFM (texto da tela "Listas de inventários") ═════════════════════════════
RE_SN_NUM_TIPO = re.compile(r'ONT|ZNID|ROTEADOR|MESH|EQUIP', re.I)

def parse_inventario(txt):
    """Devolve (instalados, desinstalados): listas de {tipo, cod, modelo, sn, q}."""
    inst, des, cur, ult = [], [], None, ''
    linhas = [l.strip() for l in (txt or '').replace('\t', '\n').split('\n')]
    linhas = [l for l in linhas if l]
    i = 0
    while i < len(linhas):
        l = linhas[i]
        if re.match(r'^Instalado\s*\d*$', l):
            cur = inst
        elif re.match(r'^(Desinstalado|Retirado|Removido)\s*\d*$', l):
            cur = des
        elif re.match(r'^(Recurso|Cliente|Atividade|Dispon[ií]vel|Estoque)\s*\d*$', l):
            cur = None   # 18/11: o WFM mostra também o estoque do técnico ("Recurso") — não é do cliente, ignora
        # 19/11: com a janela estreita o WFM mostra cada linha "compacta": "ONT (31004763) ONT HUAWEI ... 4857544323AEFB9" e a quantidade embaixo
        mc = re.match(r'^(\D.*?\S)\s*\((\d+)\)\s*(.*)$', l)
        if mc and cur is not None and not re.match(r'^(Instalado|Desinstalado|Retirado|Removido|Recurso)', l):
            resto = mc.group(3).split()
            sn = ''
            # 27/11: ONT ZNID tem serial só de números ("315039431") — aceita 8+ dígitos quando é equipamento
            if resto and not re.match(r'^(Cabo|Materia|Acess|Conector)', mc.group(1), re.I) and (
                    re.match(r'^(?=.*\d)(?=.*[A-Za-z])[A-Za-z0-9]{10,24}$', resto[-1])
                    or (re.match(r'^\d{8,24}$', resto[-1]) and len(resto) > 1 and RE_SN_NUM_TIPO.search(mc.group(1) + ' ' + mc.group(3)))):
                sn = resto.pop()
            q, j = None, i + 1
            if j < len(linhas) and re.match(r'^\d+([.,]\d+)?$', linhas[j]):
                q = float(linhas[j].replace(',', '.'))
                j += 1
            cur.append({'tipo': mc.group(1).strip(), 'cod': mc.group(2), 'modelo': '(%s) %s' % (mc.group(2), ' '.join(resto)), 'sn': sn, 'q': q if q is not None else 1.0})
            i = j
            continue
        m = re.match(r'^\((\d+)\)\s*(.*)$', l)
        if m and cur is not None:
            sn, q, j = '', None, i + 1
            while j < len(linhas) and j <= i + 2:
                v = linhas[j]
                # 27/11: serial só de números (ONT ZNID "315039431") não é quantidade — quantidade nunca tem 7+ dígitos inteiros
                if re.match(r'^\d{7,24}$', v) and not sn:
                    sn = v
                    j += 1
                    continue
                if re.match(r'^\d+([.,]\d+)?$', v):
                    q = float(v.replace(',', '.'))
                    break
                if re.match(r'^\(\d+\)', v):
                    break
                sn = v
                j += 1
            cur.append({'tipo': ult, 'cod': m.group(1), 'modelo': l, 'sn': sn, 'q': q if q is not None else 1.0})
            i = j + 1 if q is not None else j
            continue
        ult = l
        i += 1
    return inst, des


def contagens_inventario(txt):
    """Números que o WFM mostra nos títulos ('Instalado5', 'Desinstalado1') -> {'I': 5, 'D': 1}."""
    out = {}
    for l in (txt or '').replace('\t', '\n').split('\n'):
        l = l.strip()
        m = re.match(r'^(Instalado|Desinstalado|Retirado|Removido)\s*(\d+)$', l)
        if m:
            out['I' if m.group(1) == 'Instalado' else 'D'] = int(m.group(2))
    return out


def inventario_completo(txt):
    """True quando as linhas já carregaram: a quantidade lida bate com o número do título de cada seção."""
    if not txt or 'Carregando' in txt:
        return False
    inst, des = parse_inventario(txt)
    cont = contagens_inventario(txt)
    if not cont:
        return 'Nenhum' in txt
    return cont.get('I', len(inst)) == len(inst) and cont.get('D', len(des)) == len(des)


def sessao_ativa_caiu(drv, ativa):
    """11/12: True se a aba do Ativa voltou para o login (Microsoft / "Usuario_expirado") — sessão caiu ou alguém logou em outra janela."""
    try:
        drv.switch_to.window(ativa.aba)
        u = drv.current_url or ''
        if re.search(r'login\.microsoftonline|Usuario_expirado|erro=', u, re.I):
            return True
        return not drv.execute_script("return !!document.querySelector('#navbarDropdownMenuLink') || /AtivaContratos/.test(document.title + document.body.innerText.slice(0, 3000));")
    except Exception:
        return False


def tratar_sessao_ativa(drv, ativa, quem):
    """11/12: se a sessão do Ativa caiu, avisa e espera o login de novo (em vez de errar item por item). -> True se precisou relogar."""
    if not sessao_ativa_caiu(drv, ativa):
        return False
    log.warning('%s: a sessão do Ativa caiu (expirou ou alguém entrou no Ativa em outra janela). Esperando o login de novo…', quem)
    ativa.entrar()
    return True


class ErrosSeguidos:
    """19/11: se o mesmo erro se repete N vezes seguidas, para o loop (antes ficava 2 h errando item por item)."""

    def __init__(self, limite=8):
        self.limite, self.ult, self.n = limite, None, 0

    def ok(self):
        self.ult, self.n = None, 0

    def registrar(self, msg):
        chave = re.sub(r'\d+', '#', str(msg))[:80]
        self.n = self.n + 1 if chave == self.ult else 1
        self.ult = chave
        return self.n >= self.limite


class MemoriaPulados:
    """23/11: lembra os itens que ficaram para "Ver com o Luiz" e pula eles nas próximas rodadas por alguns dias
    (o motivo vai para o relatório). Erro de Chrome, item que não abriu e IQ09 velha NÃO entram: esses são tentados sempre."""
    NAO_GUARDAR = re.compile(r'Chrome|Message:|no such window|invalid session|tab crash|Não abriu|pesquisa do OFS|botão Inventário|IQ09 está velha|já conferido em|OLT Cloud|VPN|não achei o botão|invalid session|consolidado', re.I)

    def __init__(self, nome, dias=3, ligado=True):
        self.arq = os.path.join(r'C:\CIP', 'dados', 'pulados_%s.json' % nome)
        self.dias, self.ligado, self.d = float(dias), ligado, {}
        try:
            with open(self.arq, encoding='utf-8') as f:
                self.d = json.load(f)
        except Exception:
            self.d = {}

    def pular(self, item):
        e = self.d.get(str(item))
        if not self.ligado or not e or time.time() - e.get('t', 0) > self.dias * 86400:
            return None
        return e

    def registrar(self, rel):
        if not self.ligado:
            return
        for l in rel:
            res, mot, it = str(l.get('Resultado', '')), str(l.get('Motivo / observação', '')), str(l.get('Item', ''))
            if res == 'Ver com o Luiz' and not self.NAO_GUARDAR.search(mot):
                self.d[it] = {'t': time.time(), 'data': dt.datetime.now().strftime('%d/%m'), 'motivo': mot[:240]}
            elif res.startswith(('Submetido', 'Salvo', 'Rejeitado')):
                self.d.pop(it, None)
        limite = time.time() - 30 * 86400
        self.d = {k: v for k, v in self.d.items() if v.get('t', 0) > limite}
        try:
            os.makedirs(os.path.dirname(self.arq), exist_ok=True)
            with open(self.arq, 'w', encoding='utf-8') as f:
                json.dump(self.d, f, ensure_ascii=False)
        except Exception as e:
            log.warning('Não consegui guardar a memória dos itens pulados: %s', e)


JS_REJEITAR = r"""
var item = arguments[0], done = arguments[arguments.length - 1];
var j = function (tipo) {
  return fetch('/contratos/boletim_itens_submeter.json.php?' + new URLSearchParams({num_item_boletim: item, tipo: tipo, mensagem: ''}),
               {credentials: 'include'}).then(function (r) { return r.json(); });
};
(async function () {
  try {
    var a = await j('para_aprovacao');
    if (!a.ok) { done({ok: false, passo: 'para_aprovacao', erro: a.error || ''}); return; }
    var b = await j('reprovar');
    done({ok: !!b.ok, status: b.statusNovo || '', erro: b.error || ''});
  } catch (e) { done({ok: false, erro: String(e)}); }
})();
"""


import threading as _thr
_TRAVA_REJ = _thr.Lock()


class Rejeitador:
    """26/11 (Luiz): item que o Resolver não conseguiu resolver por problema DO ITEM fica REJEITADO no Ativa,
    sem mensagem nenhuma (o Ativa é visto por outras pessoas). Caminho: Em Preenchimento → para aprovação → reprovar.
    Falha passageira (Chrome, OFS, VPN, item que não abriu…) não rejeita. A lista dos que o orquestrador rejeitou fica
    só no PC (C:\\CIP\\dados\\rejeitados_orquestrador.json): nas próximas rodadas ele volta neles e, se resolver,
    reenvia (o Ativa marca Corrigido)."""
    ARQ = os.path.join(r'C:\CIP', 'dados', 'rejeitados_orquestrador.json')
    PASSAGEIRO = re.compile(r'Chrome|Message:|no such window|invalid session|tab crash|Não abriu|pesquisa do OFS|botão Inventário|'
                            r'IQ09 está velha|OLT Cloud não abriu|VPN|não achei o botão|Perdi o Chrome|Não submeteu|não aceitou', re.I)

    ARQ_SO = os.path.join(r'C:\CIP', 'dados', 'resolver_so_itens.json')

    def __init__(self, drv, modo, ligado=True):
        self.drv, self.ligado = drv, ligado and modo == 'submeter'
        self.d = self._ler()
        self.novos, self.tirar = {}, set()
        # 27/11: rodada "só estes itens" — se o arquivo existir, o Resolver trata só os itens da lista
        self.so = None
        try:
            with open(self.ARQ_SO, encoding='utf-8') as f:
                self.so = {str(x) for x in (json.load(f) or [])} or None   # lista vazia = rodada normal
            if self.so:
                log.info('Resolver: rodada SÓ COM %d item(ns) da lista resolver_so_itens.json.', len(self.so))
        except FileNotFoundError:
            pass
        except Exception as e:
            log.warning('resolver_so_itens.json ilegível (%s) — rodando normal.', e)

    def _ler(self):
        try:
            with open(self.ARQ, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {}

    def fora(self, item):
        return self.so is not None and str(item) not in self.so

    def nosso(self, item):
        return str(item) in self.d

    def processar(self, rel):
        if not self.ligado:
            for l in rel:
                l.pop('_ja_rejeitado', None)
            return 0
        n = 0
        for l in rel:
            ja = l.pop('_ja_rejeitado', False)
            it, res = str(l.get('Item', '')), str(l.get('Resultado', ''))
            mot_bruto = str(l.get('Motivo / observação', ''))
            mot = re.sub(r'^\(já conferido em [^)]*\)\s*', '', mot_bruto)
            if res.startswith('Submetido'):
                self.d.pop(it, None)
                self.tirar.add(it)
                continue
            # 27/11: item pulado pela memória (motivo de outro dia) NÃO é rejeitado — só o que foi conferido NESTA rodada
            if res != 'Ver com o Luiz' or not it or self.PASSAGEIRO.search(mot) or ja or mot_bruto.startswith('(já conferido em'):
                continue
            try:
                r = self.drv.execute_async_script(JS_REJEITAR, it)
            except Exception as e:
                r = {'ok': False, 'erro': str(e)[:80]}
            if r.get('ok'):
                n += 1
                self.d[it] = self.novos[it] = {'t': time.time(), 'data': dt.datetime.now().strftime('%d/%m'), 'motivo': mot[:200]}
                l['Motivo / observação'] = str(l.get('Motivo / observação', '')) + ' | Rejeitado no Ativa (sem mensagem)'
            else:
                log.warning('Não consegui rejeitar o item %s: %s', it, r.get('erro') or r.get('passo'))
        try:
            # 27/11: ativações e reparos rodam juntos e cada um tinha sua cópia da lista — um apagava o que o outro
            # gravou. Agora relê o arquivo e só aplica o que ESTA rodada mudou.
            with _TRAVA_REJ:
                atual = self._ler()
                for k in self.tirar:
                    atual.pop(k, None)
                atual.update(self.novos)
                os.makedirs(os.path.dirname(self.ARQ), exist_ok=True)
                with open(self.ARQ, 'w', encoding='utf-8') as f:
                    json.dump(atual, f, ensure_ascii=False)
                self.d = atual
        except Exception as e:
            log.warning('Não consegui guardar a lista de rejeitados: %s', e)
        if n:
            log.info('Resolver: %d item(ns) não resolvidos ficaram Rejeitados no Ativa (sem mensagem).', n)
        return n


# ═════════════════════════════ IQ09 ═════════════════════════════
class IQ09:
    def __init__(self, caminho):
        from openpyxl import load_workbook
        self.caminho = caminho
        self.por_sn = {}
        wb = load_workbook(caminho, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        cab, col = None, {}
        for r in ws.iter_rows(values_only=True):
            if cab is None:
                nomes = [str(c or '').strip() for c in r]
                if 'Material' in nomes and any('série' in n or 'serie' in n.lower() for n in nomes):
                    cab = nomes
                    col['mat'] = nomes.index('Material')
                    col['sn'] = next(i for i, n in enumerate(nomes) if 'série' in n or 'serie' in n.lower())
                    col['dep'] = nomes.index('Depósito')
                    col['txt'] = nomes.index('Texto breve material') if 'Texto breve material' in nomes else None
                continue
            sn = str(r[col['sn']] or '').strip().upper()
            if not sn:
                continue
            dep = str(r[col['dep']] or '').strip()
            dep = dep[:-2] if dep.endswith('.0') else dep
            self.por_sn[sn] = (str(r[col['mat']] or '').strip(), dep, str(r[col['txt']] or '') if col['txt'] is not None else '')
        wb.close()
        # 23/11: "formatos" de serial que existem na IQ09 (tamanho + 4 primeiras letras) e a idade do arquivo — para não rejeitar à toa
        self.formatos = {(len(k), k[:4]) for k in self.por_sn}
        self.idade_dias = (time.time() - os.path.getmtime(caminho)) / 86400.0
        self.data = dt.datetime.fromtimestamp(os.path.getmtime(caminho)).strftime('%d/%m')
        self.velha = False
        log.info('IQ09: %d seriais lidos de %s', len(self.por_sn), os.path.basename(caminho))

    def procurar(self, sn, deposito):
        """-> (situacao, sn_certo, material, deposito). situacao: ok | digitacao | outro_deposito | nao_achou"""
        s = (sn or '').strip().upper()
        if s in self.por_sn:
            mat, dep, _ = self.por_sn[s]
            return ('ok' if dep == deposito else 'outro_deposito'), s, mat, dep
        # 1 caractere diferente, mesmo tamanho, no depósito do polo -> só se tiver UM candidato
        cands = [k for k, v in self.por_sn.items() if len(k) == len(s) and v[1] == deposito and sum(a != b for a, b in zip(k, s)) == 1]
        if len(cands) == 1:
            mat, dep, _ = self.por_sn[cands[0]]
            return 'digitacao', cands[0], mat, dep
        return 'nao_achou', s, '', ''


# A IQ09 chega toda semana: o botão "📦 IQ09" do orquestrador copia o arquivo para a pasta  Orquestrador CIP\IQ09
# (IQ09_AAAA-MM-DD.xlsx). As antigas vão para IQ09\antigas. O Resolver usa sempre a mais nova dessa pasta.
PASTA_IQ09 = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'IQ09')
DIAS_IQ09_VELHA = 7


def validar_iq09(caminho):
    """Confere se o arquivo é mesmo uma IQ09 (tem Material, Número de série e Depósito). -> (ok, mensagem)"""
    from openpyxl import load_workbook
    import zipfile
    try:
        with zipfile.ZipFile(caminho) as z:
            ruim = z.testzip()
        if ruim:
            return False, 'O arquivo está corrompido (parte "%s" não confere). Baixe a IQ09 de novo.' % ruim
    except zipfile.BadZipFile:
        return False, 'O arquivo não é um Excel válido (.xlsx) ou está corrompido. Baixe a IQ09 de novo.'
    try:
        wb = load_workbook(caminho, read_only=True, data_only=True)
    except Exception as e:
        return False, 'Não consegui abrir o arquivo: %s' % e
    try:
        ws = wb.worksheets[0]
        for i, r in enumerate(ws.iter_rows(values_only=True)):
            nomes = [str(c or '').strip() for c in r]
            if 'Material' in nomes and 'Depósito' in nomes and any('série' in n or 'serie' in n.lower() for n in nomes):
                return True, 'ok'
            if i > 15:
                break
        return False, 'Esse arquivo não parece a IQ09: não achei as colunas "Material", "Número de série" e "Depósito" no começo da planilha.'
    finally:
        wb.close()


def instalar_iq09(origem):
    """Copia a IQ09 escolhida para a pasta IQ09 (IQ09_<data>.xlsx) e guarda as anteriores em IQ09/antigas. -> destino"""
    import shutil
    ok, msg = validar_iq09(origem)
    if not ok:
        raise ValueError(msg)
    os.makedirs(os.path.join(PASTA_IQ09, 'antigas'), exist_ok=True)
    for a in glob.glob(os.path.join(PASTA_IQ09, '*.xlsx')):
        try:
            shutil.move(a, os.path.join(PASTA_IQ09, 'antigas', os.path.basename(a)))
        except Exception:
            pass
    destino = os.path.join(PASTA_IQ09, 'IQ09_%s.xlsx' % dt.date.today().strftime('%Y-%m-%d'))
    shutil.copy2(origem, destino)
    os.utime(destino, None)   # a "data da IQ09" passa a ser hoje (o dia em que você atualizou)
    log.info('IQ09 atualizada: %s  →  %s', origem, destino)
    return destino


def achar_iq09(cfg):
    """Ordem: "arquivo_iq09" do config → a mais nova da pasta IQ09 → "pasta_iq09" do config → EXPORT*.xlsx mais novo em Downloads."""
    p = cfg.get('arquivo_iq09') or ''
    if p and os.path.isfile(p):
        return p
    arqs = [a for a in glob.glob(os.path.join(PASTA_IQ09, '*.xlsx')) if not os.path.basename(a).startswith('~$')]
    if arqs:
        return max(arqs, key=os.path.getmtime)
    pastas = [cfg.get('pasta_iq09') or '', os.path.join(os.path.expanduser('~'), 'Downloads')]
    arqs = []
    for pa in pastas:
        if pa and os.path.isdir(pa):
            arqs += [a for a in glob.glob(os.path.join(pa, '*EXPORT*.xlsx')) + glob.glob(os.path.join(pa, '*IQ09*.xlsx'))
                     + glob.glob(os.path.join(pa, '*iq09*.xlsx')) if not os.path.basename(a).startswith('~$')]
    arqs = list(dict.fromkeys(arqs))
    for a in sorted(arqs, key=os.path.getmtime, reverse=True):   # o mais novo que for mesmo IQ09
        if validar_iq09(a)[0]:
            return a
    return None


def info_iq09(cfg):
    """-> (caminho, data, dias_de_idade) ou (None, None, None)."""
    p = achar_iq09(cfg)
    if not p:
        return None, None, None
    d = dt.date.fromtimestamp(os.path.getmtime(p))
    return p, d, (dt.date.today() - d).days


INTEGRADORES_PADRAO = ['BDX-ELEVIE']   # 14/12 (Luiz): só a ELEVIE — a BDX-CIP ficou só com baixa de material (16619), não é lida


def _integradores(cfg):
    """Lista dos códigos de integrador do Ativa a ler (o do config + os padrões, sem repetir)."""
    v = cfg.get('integrador_ativa') or []
    lst = [v] if isinstance(v, str) else list(v)
    for x in list(cfg.get('integradores_ativa') or []) + INTEGRADORES_PADRAO:
        if x not in lst:
            lst.append(x)
    return [x for x in lst if x]


# ═════════════════════════════ JS do Ativa ═════════════════════════════
JS_BMS_ATIVACAO = r"""
var lotes = arguments[0], ints = [].concat(arguments[1]), mes = arguments[2], descs = arguments[3], done = arguments[arguments.length - 1];
(async function () {
  try {
    var dp = async function (u) { var t = await fetch(u, {credentials: 'include'}).then(function (r) { return r.text(); }); return new DOMParser().parseFromString(t, 'text/html'); };
    var out = [];
    for (var jk = 0; jk < lotes.length * ints.length; jk++) {
      var j = jk % lotes.length, integrador = ints[Math.floor(jk / lotes.length)];
      var g = await dp('/contratos/boletim_escolher_contrato.php?polo=' + lotes[j] + '&integrador=' + encodeURIComponent(integrador) + '&contrato=%25');
      if (!g.querySelector('table')) { done({erro: 'login'}); return; }
      Array.from(g.querySelectorAll('tr')).forEach(function (t) {
        var c = Array.from(t.cells).map(function (x) { return x.textContent.trim().replace(/\s+/g, ' '); });
        if (c.length >= 9 && /^\d+$/.test(c[0]) && ints.indexOf(c[3]) >= 0 && c[6] == mes && descs.indexOf(c[7]) >= 0) out.push({num: c[0], lote: c[2] || lotes[j], desc: c[7], status: c[8]});
      });
    }
    done({bms: out});
  } catch (e) { done({erro: String(e)}); }
})();
"""

JS_ITENS_BM = r"""
var num = arguments[0], filtro = arguments[1], done = arguments[arguments.length - 1];
(async function () {
  try {
    var out = [];
    for (var p = 0; p < 200; p++) {
      var t = await fetch('/contratos/boletim_itens.php?num_boletim=' + num + '&filtro=' + filtro + '&ordem=padrao&erros=0&tipo=TD&page=' + p, {credentials: 'include'}).then(function (r) { return r.text(); });
      var d = new DOMParser().parseFromString(t, 'text/html');
      var rs = Array.from(d.querySelectorAll('tr[id^="num_item_boletim_"]'));
      if (!rs.length) break;
      rs.forEach(function (r) {
        var pp = r.cells[0].querySelector('p');
        var ident = (pp ? pp.textContent : r.cells[0].textContent).trim().split(/\s+/)[0];
        out.push({item: r.id.replace('num_item_boletim_', ''), ident: ident, status: (r.cells[2] ? r.cells[2].textContent.trim() : '')});
      });
      if (rs.length < 50) break;
    }
    done({itens: out});
  } catch (e) { done({erro: String(e)}); }
})();
"""

# lê o formulário de edição aberto na tela
JS_LER_FORM = r"""
var f = document.querySelector('form[action*="boletim_itens_dados_gravar"]');
if (!f) return {erro: 'sem formulario'};
var v = function (n) { var e = f.querySelector('[name="' + n + '"]'); return e ? {v: e.value, d: e.disabled} : null; };
var linhas = [];
Array.from(f.querySelectorAll('tr')).forEach(function (t) {
  var q = t.querySelector('input[name^="quantidade["]');
  if (!q) return;
  var m = q.name.match(/^quantidade\[(\d+)\]/);
  linhas.push({id: m[1], cod: t.cells[0].textContent.trim(), desc: t.cells[t.cells.length - 1].textContent.trim().replace(/\s+/g, ' '),
               novo: /\[instalado\]$/.test(q.name), travado: q.disabled});
});
var tx = document.body.textContent.replace(/\s+/g, ' ');
var w = tx.match(/Digitado no WFM\s*([A-Za-z0-9]{8,20})/);
var erros = Array.from(f.querySelectorAll('input[name^="Erro["]')).map(function (e) { return e.name.slice(5, -1) + ' :: ' + e.value; });
return {ont: v('ont_serial'), nap: v('caixa_nap'), ts: v('num_tipo_servico'), contrato: v('contrato_cliente'), linhas: linhas,
        wfm: w ? w[1] : '', erros: erros, salvar: !!f.querySelector('[name="salvar"]'), submeter: !!f.querySelector('[name="submeter_para_aprovacao"]')};
"""

# aplica: zera as linhas gerenciadas e põe os valores do plano. Não clica em nada.
JS_APLICAR = r"""
var plano = arguments[0];
var f = document.querySelector('form[action*="boletim_itens_dados_gravar"]');
var set = function (n, val) { var e = f.querySelector('[name="' + n + '"]'); if (!e || e.disabled) return false; e.value = val; e.dispatchEvent(new Event('change', {bubbles: true})); return true; };
plano.zerar.forEach(function (id) {
  ['instalado', 'desinstalado'].forEach(function (s) { set('quantidade[' + id + '][' + s + ']', ''); set('serial_number[' + id + '][' + s + ']', ''); });
});
var falhas = [];
plano.linhas.forEach(function (l) {
  if (!set('quantidade[' + l.id + '][' + l.lado + ']', l.q)) falhas.push(l.cod + ' qtd');
  if (l.sn && !set('serial_number[' + l.id + '][' + l.lado + ']', l.sn)) falhas.push(l.cod + ' sn');
});
// o Ativa não deixa submeter com justificativa em branco quando tem aviso (ex.: código diferente da IQ09)
Array.from(f.querySelectorAll('input[name^="Justificativa["]')).forEach(function (e) {
  if (e.disabled || e.value.trim()) return;
  e.value = /MODELOINCORRETO/.test(e.name) ? 'Código conforme IQ09' : 'Verificado';
  // o Ativa só libera o botão "Submeter" quando percebe digitação na justificativa
  ['input', 'keyup', 'change', 'blur'].forEach(function (t) { e.dispatchEvent(new Event(t, {bubbles: true})); });
});
if (plano.ont !== null && !set('ont_serial', plano.ont)) falhas.push('ont_serial');
if (plano.nap !== null && !set('caixa_nap', plano.nap)) falhas.push('caixa_nap');
return {falhas: falhas};
"""

# preenche as justificativas que estiverem em branco (avisos que aparecem depois de salvar). Devolve os nomes preenchidos.
JS_JUSTIFICAR = r"""
var f = document.querySelector('form[action*="boletim_itens_dados_gravar"]'); var out = [];
if (!f) return out;
Array.from(f.querySelectorAll('input[name^="Justificativa["]')).forEach(function (e) {
  if (e.disabled || e.value.trim()) return;
  e.value = /MODELOINCORRETO/.test(e.name) ? 'Código conforme IQ09' : 'Verificado';
  ['input', 'keyup', 'change', 'blur'].forEach(function (t) { e.dispatchEvent(new Event(t, {bubbles: true})); });
  out.push(e.name.replace(/^Justificativa\[|\]$/g, ''));
});
return out;
"""

# se todas as justificativas estão preenchidas e o botão continua desabilitado, libera (o Ativa confere tudo de novo ao gravar)
JS_LIBERAR_BOTAO = r"""
var nome = arguments[0];
var f = document.querySelector('form[action*="boletim_itens_dados_gravar"]'); if (!f) return false;
var vazias = Array.from(f.querySelectorAll('input[name^="Justificativa["]')).filter(function (e) { return !e.disabled && !e.value.trim(); });
var b = f.querySelector('[name="' + nome + '"]');
if (b && b.disabled && !vazias.length) { b.disabled = false; b.removeAttribute('disabled'); return true; }
return false;
"""

JS_REPROVAR = r"""
var item = arguments[0], msg = arguments[1], done = arguments[arguments.length - 1];
fetch('/contratos/boletim_itens_submeter.json.php?num_item_boletim=' + item + '&tipo=reprovar&mensagem=' + encodeURIComponent(msg), {credentials: 'include'})
  .then(function (r) { return r.text(); }).then(function (t) { done({ok: true, resp: t.slice(0, 300)}); }).catch(function (e) { done({erro: String(e)}); });
"""

JS_STATUS_ITEM = r"""
var num = arguments[0], item = arguments[1], done = arguments[arguments.length - 1];
fetch('/contratos/boletim_itens.php?num_boletim=' + num + '&filtro=TD&ordem=padrao&erros=0&tipo=TD&search=' + item, {credentials: 'include'})
  .then(function (r) { return r.text(); }).then(function (t) {
    var d = new DOMParser().parseFromString(t, 'text/html'); var r = d.getElementById('num_item_boletim_' + item);
    done({status: r && r.cells[2] ? r.cells[2].textContent.trim() : ''});
  }).catch(function (e) { done({erro: String(e)}); });
"""

# ═════════════════════════════ OFS / WFM ═════════════════════════════
JS_OFS_CAMPO = r"""
var nomes = arguments[0], out = {};
nomes.forEach(function (n) {
  var xs = document.evaluate("//*[normalize-space(text())='" + n + "']", document, null, 7, null);
  for (var i = 0; i < xs.snapshotLength; i++) {
    var e = xs.snapshotItem(i), row = e.closest('.cl-row, .form-element-row, .form-label-group');
    if (row && row.classList.contains('form-label-group')) row = row.parentElement;
    if (!row) continue;
    var it = row.querySelector('.form-item');
    if (!it) continue;
    var val = (it.tagName == 'INPUT' || it.tagName == 'TEXTAREA') ? it.value : it.innerText;
    out[n] = (val || '').trim();
    break;
  }
  if (out[n] === undefined) {   // não achou o rótulo exato: tenta um rótulo que contenha o nome (ex.: "Splitter")
    var low = n.toLowerCase();
    var ys = document.evaluate("//*[contains(translate(normalize-space(text()),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'" + low + "')]", document, null, 7, null);
    for (var k = 0; k < ys.snapshotLength; k++) {
      var e2 = ys.snapshotItem(k), row2 = e2.closest('.cl-row, .form-element-row, .form-label-group');
      if (row2 && row2.classList.contains('form-label-group')) row2 = row2.parentElement;
      if (!row2) continue;
      var it2 = row2.querySelector('.form-item');
      if (!it2) continue;
      var v2 = (it2.tagName == 'INPUT' || it2.tagName == 'TEXTAREA') ? it2.value : it2.innerText;
      if ((v2 || '').trim()) { out[n] = v2.trim(); break; }
    }
  }
});
return out;
"""


class WFM:
    """Busca a atividade pelo ID na barra de pesquisa do OFS e lê Nap, Observações e Inventário."""

    def __init__(self, drv, cfg, ofs):
        self.drv, self.cfg, self.ofs = drv, cfg, ofs

    def _esperar(self, cond, seg=25):
        fim = time.time() + seg
        while time.time() < fim:
            try:
                r = cond()
                if r:
                    return r
            except Exception:
                pass
            time.sleep(0.4)
        return None

    _n_diag = 0

    def _diagnostico(self, id_atividade):
        """Guarda print e HTML da tela do OFS quando a pesquisa falha (só as 3 primeiras), para a gente ver o que aconteceu."""
        if WFM._n_diag >= 3:
            return
        WFM._n_diag += 1
        try:
            pasta = r'C:\CIP\logs'   # 19/11: telas salvas fora do OneDrive
            base = os.path.join(pasta, 'ofs_pesquisa_%s' % id_atividade)
            self.drv.save_screenshot(base + '.png')
            with open(base + '.html', 'w', encoding='utf-8') as f:
                f.write(self.drv.page_source)
            log.info('OFS: print da pesquisa que falhou salvo em %s.png', base)
        except Exception as e:
            log.info('OFS: não consegui salvar o diagnóstico: %s', e)

    _n_diag_inv = 0

    def _diag_inventario(self, id_atividade, txt):
        """Guarda o texto e o print do inventário que não bateu (só os 3 primeiros), para entender o que o WFM mostrou."""
        if WFM._n_diag_inv >= 3:
            return
        WFM._n_diag_inv += 1
        try:
            base = os.path.join(r'C:\CIP\logs', 'inventario_%s' % id_atividade)
            with open(base + '.txt', 'w', encoding='utf-8') as f:
                f.write(txt)
            self.drv.save_screenshot(base + '.png')
        except Exception:
            pass

    def achar_ativacao(self, contrato):
        """27/11 (Luiz): item que está no Ativa mas não no consolidado — se está no Ativa, alguém lançou; procura a ativação
        no WFM pelo CONTRATO. Abre as ativações que a pesquisa mostrar (a mais nova primeiro) e devolve (id, dados) da
        primeira que estiver Concluída; None se não achar."""
        from selenium.webdriver.common.keys import Keys
        d = self.drv
        d.switch_to.window(self.ofs.aba)
        caixa = self._esperar(lambda: [e for e in d.find_elements('css selector', 'input.global-search-bar-input-button') if e.is_displayed()])
        if not caixa:
            d.get(self.cfg['url_ofs'])
            caixa = self._esperar(lambda: [e for e in d.find_elements('css selector', 'input.global-search-bar-input-button') if e.is_displayed()], 40)
        if not caixa:
            return None
        try:
            caixa[0].click()
        except Exception:
            d.execute_script('arguments[0].click();', caixa[0])
        interno = self._esperar(lambda: [e for e in d.find_elements('css selector', '.global-search-window input.search-bar-input[type=search]') if e.is_displayed()], 4)
        alvo = interno[0] if interno else caixa[0]
        alvo.send_keys(Keys.CONTROL, 'a')
        alvo.send_keys(Keys.DELETE)
        alvo.send_keys(str(contrato))
        alvo.send_keys(Keys.ENTER)
        itens = self._esperar(lambda: d.find_elements('css selector', '.global-search-found-item'), 12) or []
        ids = []
        for e in itens:
            m = re.match(r'^\s*(\d{6,9})\s*-\s*Ativa', e.text or '', re.I)
            if m and m.group(1) not in ids:
                ids.append(m.group(1))
        for i in ids[:4]:
            try:
                dados = self.ler(i, contrato)
            except Exception as ex:
                log.warning('WFM: não consegui abrir a ativação %s do contrato %s (%s)', i, contrato, str(ex)[:80])
                continue
            if 'conclu' in str(dados.get('status', '')).lower() and 'não' not in str(dados.get('status', '')).lower():
                return i, dados
        return None

    def ler(self, id_atividade, contrato=None):
        from selenium.webdriver.common.keys import Keys
        d = self.drv
        d.switch_to.window(self.ofs.aba)
        # 23/11: o WFM vai acumulando memória a cada atividade aberta e a aba acaba travando ("tab crashed");
        # a cada 40 atividades recarrega o WFM do zero (a sessão continua)
        self._n_lidas = getattr(self, '_n_lidas', 0) + 1
        if self._n_lidas % 40 == 0:
            try:
                d.get(self.cfg['url_ofs'])
                time.sleep(3)
            except Exception:
                pass
        caixa = self._esperar(lambda: [e for e in d.find_elements('css selector', 'input.global-search-bar-input-button') if e.is_displayed()])
        if not caixa:
            d.get(self.cfg['url_ofs'])
            caixa = self._esperar(lambda: [e for e in d.find_elements('css selector', 'input.global-search-bar-input-button') if e.is_displayed()], 40)
            if not caixa and time.time() - getattr(self, '_ult_relogin', 0) > 600:
                # 19/11: depois de uma aba travar o WFM voltou sem login e errou 2 h seguidas — agora pede o login de novo
                self._ult_relogin = time.time()
                log.warning('WFM: a pesquisa sumiu (a sessão caiu?) — pedindo o login de novo.')
                self.ofs.entrar()
                d.switch_to.window(self.ofs.aba)
                caixa = self._esperar(lambda: [e for e in d.find_elements('css selector', 'input.global-search-bar-input-button') if e.is_displayed()], 40)
            if not caixa:
                raise RuntimeError('não achei a pesquisa do OFS')
        c = caixa[0]
        # A caixa do topo só abre a janelinha de pesquisa; quem pesquisa de verdade é o campo de dentro dela
        # (input.search-bar-input[type=search]). Abre a janelinha e digita lá; se ela não abrir, usa a caixa do topo.
        try:
            c.click()
        except Exception:
            d.execute_script('arguments[0].click();', c)
        interno = self._esperar(lambda: [e for e in d.find_elements('css selector', '.global-search-window input.search-bar-input[type=search]') if e.is_displayed()], 4)
        if not interno:
            c.send_keys(Keys.CONTROL, 'a')
            c.send_keys(str(id_atividade)[:1])
            interno = self._esperar(lambda: [e for e in d.find_elements('css selector', '.global-search-window input.search-bar-input[type=search]') if e.is_displayed()], 4)
        alvo = interno[0] if interno else c
        try:
            alvo.click()
        except Exception:
            pass
        alvo.send_keys(Keys.CONTROL, 'a')
        alvo.send_keys(Keys.DELETE)
        alvo.send_keys(str(id_atividade))
        alvo.send_keys(Keys.ENTER)
        achado = self._esperar(lambda: [e for e in d.find_elements('css selector', '.global-search-found-item')
                                        if (e.text or '').strip().startswith('%s-' % id_atividade) or (e.text or '').strip().startswith('%s ' % id_atividade)])
        if not achado:
            achado = self._esperar(lambda: d.find_elements('css selector', '.global-search-found-item'), 5)
            if not achado or len(achado) != 1:
                # plano B: qualquer item visível (que não seja a própria caixa) cujo texto começa com o número da atividade
                achado = self._esperar(lambda: [e for e in d.find_elements('xpath', '//*[starts-with(normalize-space(.), "%s")][not(self::input)][not(*[starts-with(normalize-space(.), "%s")])]' % (id_atividade, id_atividade))
                                                if e.is_displayed()], 5)
            if not achado:
                self._diagnostico(id_atividade)
                raise RuntimeError('atividade %s não apareceu na pesquisa do OFS' % id_atividade)
        titulo_antes = d.title
        d.execute_script('arguments[0].scrollIntoView({block:"center"});', achado[0])
        try:
            achado[0].click()
        except Exception:
            d.execute_script('arguments[0].click();', achado[0])
        self._esperar(lambda: 'Detalhes da atividade' in d.title and d.title != titulo_antes or 'Detalhes da atividade' in d.title, 30)
        time.sleep(1.5)
        campos = self._esperar(lambda: (lambda r: r if r.get('Tipo de Atividade') else None)(
            d.execute_script(JS_OFS_CAMPO, ['Nap', 'Splitter', 'Tipo de Atividade', 'Tarefa', 'Observações do Fechamento', 'Status da Atividade', 'Contrato', 'Produtos Adicionais'])), 20) or {}
        # trava de segurança: a atividade aberta tem que ser do contrato do item (senão leria o inventário de outra atividade)
        if contrato:
            ct_wfm = re.sub(r'\D', '', str(campos.get('Contrato') or ''))
            ct_ok = re.sub(r'\D', '', str(contrato))
            if ct_wfm and ct_wfm.lstrip('0') != ct_ok.lstrip('0'):
                raise RuntimeError('o WFM abriu outra atividade (contrato %s, esperado %s) — não li nada' % (ct_wfm or '?', ct_ok))
        base = {'nap': campos.get('Nap', ''), 'splitter': campos.get('Splitter', ''), 'tipo': campos.get('Tipo de Atividade', ''), 'tarefa': campos.get('Tarefa', ''),
                'obs': campos.get('Observações do Fechamento', ''), 'status': campos.get('Status da Atividade', ''),
                'produtos': campos.get('Produtos Adicionais', ''), 'I': [], 'D': [], 'tem_inventario': False, '_id': id_atividade}
        try:
            dados = self._ler_inventario(base)
        except RuntimeError as e:
            # 14/12 (Luiz, opção 1): o WFM não carregou o inventário — tenta o do site CIP Platform
            # (só nesses 2 erros; aba travada/sessão caída seguem para a recuperação de sempre)
            if not contrato or not re.search(r'botão Inventário|não terminou de carregar', str(e)):
                raise
            import inventario_site as IS
            dados = IS.completar_wfm(self.cfg, base, contrato, erro_wfm=e)
            if dados is None:
                raise
            return dados
        if contrato:
            try:
                import inventario_site as IS
                dados = IS.completar_wfm(self.cfg, dados, contrato)
            except Exception as e:
                log.warning('Inventário do site: não comparei com o WFM (%s)', str(e)[:80])
        return dados

    def _ler_inventario(self, base):
        d = self.drv
        bt = self._esperar(lambda: [b for b in d.find_elements('css selector', 'button') if (b.get_attribute('aria-label') or b.text or '').strip() == 'Inventário' and b.is_displayed()], 15)
        if not bt:
            raise RuntimeError('não achei o botão Inventário no OFS')
        d.execute_script('arguments[0].click();', bt[0])
        self._esperar(lambda: 'invent' in d.title.lower(), 20)
        # 18/11: o WFM mostra o título ("Instalado5") antes de carregar as linhas — espera as linhas baterem com o número do título
        ler_txt = lambda: d.execute_script('var m=document.querySelector("main")||document.body; return m.innerText;')
        txt = self._esperar(lambda: (lambda t: t if inventario_completo(t) else None)(ler_txt()), 30)
        if not txt:
            # 19/11: janela do Chrome escondida atrás de outra não desenha as linhas — traz a aba pra frente e tenta de novo
            try:
                d.execute_cdp_cmd('Page.bringToFront', {})
                d.execute_script('window.dispatchEvent(new Event("resize")); var m=document.querySelector("main"); if(m){m.scrollTop=1; m.scrollTop=0;}')
            except Exception:
                pass
            txt = self._esperar(lambda: (lambda t: t if inventario_completo(t) else None)(ler_txt()), 15)
        if not txt:
            txt = ler_txt() or ''
            if contagens_inventario(txt).get('I') or contagens_inventario(txt).get('D'):
                self._diag_inventario(base.get('_id', ''), txt)
                inst, des = parse_inventario(txt)
                raise RuntimeError('o inventário do WFM não terminou de carregar (títulos: %s, li %d instalado(s) e %d desinstalado(s))'
                                   % (contagens_inventario(txt), len(inst), len(des)))
        inst, des = parse_inventario(txt)
        return dict(base, I=inst, D=des, tem_inventario=bool(txt))


def nap_do_cob(drv, cfg, contrato):
    """Fallback: COB busca FTTX -> coluna NAP/DI. Devolve '' se não achar ou não estiver logado."""
    url = cfg.get('url_cob', 'https://cob.liggatelecom.com.br/')
    try:
        aba_antes = drv.current_window_handle
        drv.switch_to.new_window('tab')
        try:
            drv.get(url.rstrip('/') + '/busca_fttx.php?b=%s' % contrato)
            time.sleep(2)
            r = drv.execute_script(r"""
              var ts = Array.from(document.querySelectorAll('table'));
              for (var i = 0; i < ts.length; i++) {
                var rows = Array.from(ts[i].querySelectorAll('tr')); if (rows.length < 2) continue;
                var cab = Array.from(rows[0].cells).map(function (c) { return c.textContent.trim().toUpperCase(); });
                var k = cab.findIndex(function (c) { return c.indexOf('NAP') >= 0; });
                if (k < 0) continue;
                for (var j = 1; j < rows.length; j++) { var v = rows[j].cells[k] ? rows[j].cells[k].textContent.trim() : ''; if (v) return v; }
              }
              return '';""")
            return (r or '').strip()
        finally:
            drv.close()
            drv.switch_to.window(aba_antes)
    except Exception as e:
        log.warning('COB: não consegui buscar a NAP do contrato %s: %s', contrato, e)
        return ''


# ═════════════════════════════ o plano de um item ═════════════════════════════
def _linhas_por_cod(linhas):
    """'M.20014434B' -> linha; também agrupa as variações B/BB/BBB por código base."""
    por_base = defaultdict(list)
    for l in linhas:
        m = re.match(r'^M\.(\d+)(B+|T+)?$', l['cod'])
        if m and (m.group(2) or 'B').startswith('B'):
            por_base[m.group(1)].append(l)
    for v in por_base.values():
        v.sort(key=lambda l: len(l['cod']))
    return por_base


def montar_plano(form, wfm, iq, polo_lote, ts_esperado='13'):
    """-> (plano | None, resultado, motivos[], resumo_lancado, ont, nap). resultado: ok | rejeitar | lista"""
    motivos = []
    dep = DEPOSITO_POLO.get(polo_lote, '')
    if (form.get('ts') or {}).get('v') != ts_esperado:
        return None, 'lista', ['Tipo de serviço do item não é FTTHTK (num_tipo_servico=%s) — recriar como FTTHTK' % (form.get('ts') or {}).get('v')], '', '', ''
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', '', ''
    if not wfm.get('I'):
        return None, 'lista', ['Sem inventário no WFM'], '', '', ''

    por_base = _linhas_por_cod(form['linhas'])
    usadas, linhas_plano, lancado = set(), [], []

    def linha_livre(cod):
        for l in por_base.get(cod, []):
            if l['id'] not in usadas:
                usadas.add(l['id'])
                return l
        return None

    rejeitar = False
    # ── equipamentos instalados (ONT / MESH) ──
    ont_header = ''
    equips = [x for x in wfm['I'] if x['sn'] and (RE_EQUIP.search(x['tipo'] + ' ' + x['modelo']) or x['tipo'].upper() in ('ONT', 'MESH', 'ROTEADOR'))]
    linha_ont = None
    # 01/12 (Luiz OK): ativação com MESH junto — confere com o "Ligga Wi-Fi Mesh X un" dos Produtos Adicionais do WFM
    meshes_i = [x for x in equips if re.search(r'MESH|K562|ROTEADOR|WA8021|EDGE', x['tipo'] + ' ' + x['modelo'], re.I)]
    x_un = qtd_mesh_contratada(wfm.get('produtos'))
    if x_un:
        sns_m = [x['sn'].upper() for x in meshes_i]
        if len(set(sns_m)) != len(sns_m):
            return None, 'lista', motivos + ['Serial de MESH repetido no inventário do WFM (%s)' % ', '.join(sns_m)], '', '', ''
        if len(meshes_i) != x_un:
            return None, 'lista', motivos + ['Produtos Adicionais dizem %d MESH, mas o inventário do WFM tem %d (%s)' % (x_un, len(meshes_i), ', '.join(sns_m) or 'nenhum')], '', '', ''
    elif meshes_i:
        motivos.append('ATENÇÃO: inventário tem %d MESH mas os Produtos Adicionais do WFM não falam de MESH — lançado mesmo assim' % len(meshes_i))
    for x in equips:
        situ, sn, mat, dep_iq = iq.procurar(x['sn'], dep)
        if situ == 'nao_achou':
            # 23/11: a Zyxel PX3321-T1 tem serial de 13 ("S264E..."): vale o tamanho de qualquer formato que existe na IQ09
            if len(x['sn']) not in (12, 13, 16, 17) and len(x['sn']) not in {t for t, _ in getattr(iq, 'formatos', set())}:
                motivos.append('Serial %s com tamanho errado (%d caracteres)' % (x['sn'], len(x['sn'])))
                return None, 'lista', motivos, '', '', ''
            # 23/11: a Zyxel PX3321-T1 aparece na OLT (e às vezes no WFM) com um serial "HWTC…/4857…" que não tem nada a ver
            # com o da IQ09 (S264E…/S254E…) — nunca rejeita por isso: fica Em Preenchimento para o Luiz pôr o serial certo
            if x['cod'] == '31007285' or 'PX3321' in (x.get('modelo') or '').upper():
                motivos.append('ONT Zyxel PX3321-T1 com serial %s que não está na IQ09 (o serial dela na IQ09 começa com S264E/S254E) — pôr o serial certo à mão' % x['sn'])
                return None, 'lista', motivos, '', '', ''
            # 23/11: só rejeita no Ativa quando tem certeza: serial com cara de serial, num formato que existe na IQ09, e IQ09 atualizada
            if not re.fullmatch(r'[A-Z0-9]{8,24}', x['sn'].upper()):
                motivos.append('Serial "%s" do WFM não parece um serial (tem caractere estranho) — conferir no WFM' % x['sn'])
                return None, 'lista', motivos, '', '', ''
            if (len(x['sn']), x['sn'].upper()[:4]) not in getattr(iq, 'formatos', {(len(x['sn']), x['sn'].upper()[:4])}):
                motivos.append('Serial %s não está na IQ09 e nenhum serial da IQ09 tem esse formato — conferir que equipamento é' % x['sn'])
                return None, 'lista', motivos, '', '', ''
            if getattr(iq, 'velha', False):
                motivos.append('Serial %s não está na IQ09 de %s — a IQ09 está velha: atualize a IQ09 antes de rejeitar' % (x['sn'], iq.data))
                return None, 'lista', motivos, '', '', ''
            motivos.append('%s: %s' % (x['sn'], MSG_REJEITA_IQ09))
            rejeitar = True
            continue
        if situ == 'outro_deposito':
            motivos.append('Serial %s está no depósito %s (polo é %s) — precisa transferência' % (sn, dep_iq, dep))
            return None, 'lista', motivos, '', '', ''
        if situ == 'digitacao':
            motivos.append('Serial corrigido %s -> %s (digitação, achado na IQ09)' % (x['sn'], sn))
        cod = mat or x['cod']
        if mat and mat != x['cod']:
            motivos.append('Código %s do WFM trocado por %s (IQ09)' % (x['cod'], mat))
        l = linha_livre(cod)
        if not l:
            motivos.append('Não existe linha M.%sB livre no Ativa para o serial %s' % (cod, sn))
            return None, 'lista', motivos, '', '', ''
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '1', 'sn': sn})
        lancado.append('%s=1 %s' % (l['cod'], sn))
        eh_mesh = bool(re.search(r'MESH|K562|ROTEADOR', x['tipo'] + ' ' + x['modelo'], re.I))
        if not eh_mesh and not ont_header:
            ont_header, linha_ont = sn, l
    if rejeitar:
        return None, 'rejeitar', motivos, '', ont_header, ''
    if not ont_header:
        return None, 'lista', motivos + ['Sem ONT com serial no inventário do WFM'], '', '', ''

    # ── retirados (coluna vermelha) ──
    for x in wfm.get('D', []):
        if x['cod'] in FORA_DO_ATIVA or RE_FORA.search(x['modelo']):
            continue
        l = linha_livre(x['cod'])
        if not l:
            l = linha_ont  # sem linha própria -> na mesma linha da instalada
        sn = x['sn'] if x['sn'] and 'SEM SERIAL' not in x['sn'].upper() else ''
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'desinstalado', 'q': '%g' % (x['q'] or 1), 'sn': sn})
        lancado.append('retirada %s=%g %s' % (l['cod'], x['q'] or 1, sn))

    # ── cabo ──
    cabo = sum(x['q'] or 0 for x in wfm['I'] if x['cod'] == COD_CABO)
    if cabo > 0:
        l = (por_base.get(COD_CABO) or [None])[0]
        if not l:
            return None, 'lista', motivos + ['Sem a linha M.%sB no Ativa' % COD_CABO], '', '', ''
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % cabo, 'sn': ''})
        lancado.append('cabo %gm' % cabo)
        usadas.add(l['id'])
    elif RE_CABO_EXISTENTE.search(wfm.get('obs') or ''):
        motivos.append('Sem cabo — obs do WFM: "%s"' % (wfm.get('obs') or '')[:80])
    else:
        return None, 'lista', motivos + ['Sem cabo no WFM e a obs não diz que foi usado cabo existente / morador antigo já tinha Ligga'], '', '', ''

    # ── conectores: 1 ou 2 ──
    conns = [(c, sum(x['q'] or 0 for x in wfm['I'] if x['cod'] == c)) for c in CONECTORES]
    conns = [(c, q) for c, q in conns if q > 0]
    total = sum(q for _, q in conns)
    if total == 0:   # regra do Luiz (12/11): sem conector no WFM → lança 2 no M.15022859B
        conns, total = [('15022859', 2)], 2
        motivos.append('Sem conector no WFM — lançado 2 no M.15022859B (padrão)')
    if total > 2:
        motivos.append('WFM tinha %g conectores — lançado no máximo 2' % total)
        sobra, novos = 2, []
        for c, q in conns:
            u = min(q, sobra)
            if u > 0:
                novos.append((c, u))
            sobra -= u
        conns = novos
    # 24/11: conector é conector — se o código do WFM (ex.: 15022997) não tem linha no item, lança na linha de conector
    # que o item TEM (ex.: M.15022859B no MAT). Junta tudo numa linha só, no máximo 2.
    por_linha = {}
    for c, q in conns:
        alvo = c if por_base.get(c) else (CONECTOR_EQUIV.get(c) if por_base.get(CONECTOR_EQUIV.get(c, '')) else None)
        if not alvo:
            return None, 'lista', motivos + ['Sem a linha M.%sB (conector) no Ativa' % c], '', '', ''
        if alvo != c:
            motivos.append('Conector %s do WFM lançado na linha M.%sB (a do item)' % (c, alvo))
        por_linha[alvo] = min(2, por_linha.get(alvo, 0) + q)
    for c, q in por_linha.items():
        l = por_base[c][0]
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % q, 'sn': ''})
        lancado.append('conector %s=%g' % (c, q))
        usadas.add(l['id'])

    # ── itens que não estão no Ativa ──
    fora = [x for x in wfm['I'] if x['cod'] not in FORA_DO_ATIVA and not RE_FORA.search(x['modelo']) and x['cod'] != COD_CABO
            and x['cod'] not in CONECTORES and not x['sn']]
    for x in fora:
        motivos.append('Material %s não lançado (não faz parte da regra): %s' % (x['cod'], x['modelo'][:40]))

    # ── serviço AT.08 ──
    # contrato antigo (BDX-CIP): AT.08 · contrato novo de 11/2026 (BDX-ELEVIE): AT.01 "Ativação GPON Cliente" (regra do Luiz, 12/11)
    serv = [l for l in form['linhas'] if l['cod'] == 'AT.08'] or [l for l in form['linhas'] if l['cod'] == 'AT.01']
    if not serv:
        return None, 'lista', motivos + ['Sem a linha AT.08 nem AT.01 no Ativa'], '', '', ''
    cod_serv = serv[0]['cod']
    linhas_plano.append({'id': serv[0]['id'], 'cod': cod_serv, 'lado': 'instalado', 'q': '1', 'sn': ont_header})
    lancado.insert(0, '%s=1' % cod_serv)

    # ── zera as linhas que o módulo controla (para não sobrar valor errado) ──
    zerar = [l['id'] for l in form['linhas'] if l['cod'].startswith('AT.') or re.match(r'^M\.(%s)(B+)$' % '|'.join([COD_CABO] + CONECTORES), l['cod'])
             or (l['cod'].startswith('M.') and RE_EQUIP.search(l['desc']))
             or fora_do_ativa_linha(l)]   # 10/12: zera espiral tube e outros sem estoque

    if form.get('wfm') and form['wfm'].upper() != ont_header.upper():
        motivos.append('Atenção: "Digitado no WFM" no Ativa é %s, o inventário tem %s (usado o do inventário)' % (form['wfm'], ont_header))
    plano = {'zerar': zerar, 'linhas': linhas_plano, 'ont': ont_header, 'nap': None}
    return plano, 'ok', motivos, '; '.join(lancado), ont_header, ''


RE_MESH = re.compile(r'MESH|K562|WA8021|EDGE|ROTEADOR', re.I)
RE_ONT = re.compile(r'\bONT\b|\bONU\b', re.I)


def qtd_mesh_contratada(produtos):
    """'Ligga Wi-Fi Mesh 1 un' -> 1 (soma se tiver mais de um produto de Mesh). None se não achar."""
    achados = re.findall(r'mesh[^0-9]{0,15}(\d+)\s*un', produtos or '', re.I)
    return sum(int(x) for x in achados) if achados else None


def montar_plano_mesh(form, wfm, iq, polo_lote, ont_olt=None):
    """01/12 (regra do Luiz) — Ativação MESH:
    - AT.03 quantidade 1, sempre, com o serial do 1º MESH.
    - "Ligga Wi-Fi Mesh X un" (Produtos Adicionais do WFM) = quantos MESH; o inventário tem que ter exatamente X, seriais diferentes.
    - cada MESH na linha do SAP que a IQ09 dá para o serial; mais de um do mesmo SAP vai B → BB → BBB; o resto das linhas fica vazio.
    - ONT igual ativação/reparo: sem ONT no inventário → serial do OLT Cloud no campo de cima (ont_olt = (sn, motivo));
      com troca (1 instalada + 1 retirada) → lança as duas e a nova vai no campo de cima.
    - cabo e conectores só se estiverem no inventário da MESH. Sem NAP.
    -> (plano | None, resultado, motivos[], resumo_lancado, ont)"""
    motivos = []
    dep = DEPOSITO_POLO.get(polo_lote, '')
    if any(l['travado'] for l in form['linhas']) or not any(l['novo'] for l in form['linhas']):
        return None, 'lista', ['Item travado no Ativa (campos bloqueados)'], '', ''
    if not re.search(r'MESH', wfm.get('tarefa') or '', re.I):
        return None, 'lista', ['A atividade do WFM não é "Roteador MESH" (tarefa: %s)' % (wfm.get('tarefa') or '?')], '', ''
    x_un = qtd_mesh_contratada(wfm.get('produtos'))
    if not x_un:
        return None, 'lista', ['Produtos Adicionais do WFM sem "Mesh X un" (%s)' % ((wfm.get('produtos') or 'vazio')[:60])], '', ''

    por_base = _linhas_por_cod(form['linhas'])
    usadas, linhas_plano, lancado = set(), [], []

    def linha_livre(cod):
        for l in por_base.get(cod, []):
            if l['id'] not in usadas:
                usadas.add(l['id'])
                return l
        return None

    def na_iq09(sn):
        situ, sn2, mat, dep_iq = iq.procurar(sn, dep)
        if situ == 'nao_achou':
            return None, 'Serial %s não está na IQ09 de %s' % (sn, getattr(iq, 'data', '?'))
        if situ == 'outro_deposito':
            return None, 'Serial %s está no depósito %s (polo é %s) — precisa transferência' % (sn2, dep_iq, dep)
        if situ == 'digitacao':
            motivos.append('Serial corrigido %s -> %s (digitação, achado na IQ09)' % (sn, sn2))
        return (sn2, mat), ''

    inst = [x for x in wfm.get('I', []) if x.get('sn')]
    meshes = [x for x in inst if RE_MESH.search(x['tipo'] + ' ' + x['modelo'])]
    onts_i = [x for x in inst if not RE_MESH.search(x['tipo'] + ' ' + x['modelo']) and (RE_ONT.search(x['tipo'] + ' ' + x['modelo']) or x['tipo'].upper() in ('ONT', 'ONU'))]
    onts_d = [x for x in wfm.get('D', []) if RE_ONT.search(x['tipo'] + ' ' + x['modelo']) or x['tipo'].upper() in ('ONT', 'ONU')]

    # ── MESH ──
    sns = [x['sn'].upper() for x in meshes]
    if len(set(sns)) != len(sns):
        return None, 'lista', ['Serial de MESH repetido no inventário do WFM (%s)' % ', '.join(sns)], '', ''
    if len(meshes) != x_un:
        return None, 'lista', ['Produtos Adicionais dizem %d MESH, mas o inventário do WFM tem %d (%s)' % (x_un, len(meshes), ', '.join(sns) or 'nenhum')], '', ''
    sn_servico = ''
    for x in meshes:
        r, erro = na_iq09(x['sn'])
        if not r:
            return None, 'lista', motivos + [erro], '', ''
        sn, mat = r
        cod = mat or x['cod']
        l = linha_livre(cod)
        if not l:
            return None, 'lista', motivos + ['Não existe linha M.%sB livre no Ativa para o MESH %s (SAP da IQ09)' % (cod, sn)], '', ''
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '1', 'sn': sn})
        lancado.append('%s=1 %s' % (l['cod'], sn))
        sn_servico = sn_servico or sn   # 01/12 (Luiz): o serial do 1º MESH vai também no serviço AT.03

    # ── ONT ──
    ont_header = ''
    if onts_i:
        if len(onts_i) != 1 or len(onts_d) > 1:
            return None, 'lista', motivos + ['Inventário com ONT mas não é troca simples (instaladas: %d, retiradas: %d)' % (len(onts_i), len(onts_d))], '', ''
        x = onts_i[0]
        if x['cod'] == '31007285' or 'PX3321' in (x.get('modelo') or '').upper():
            return None, 'lista', motivos + ['ONT Zyxel PX3321-T1: Zyxel é sempre pulado pelo Atlas (fazer à mão)'], '', ''
        r, erro = na_iq09(x['sn'])
        if not r:
            return None, 'lista', motivos + [erro], '', ''
        sn, mat = r
        l = linha_livre(mat or x['cod'])
        if not l:
            return None, 'lista', motivos + ['Não existe linha M.%sB livre no Ativa para a ONT %s' % (mat or x['cod'], sn)], '', ''
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '1', 'sn': sn})
        lancado.append('ONT nova %s=1 %s' % (l['cod'], sn))
        ont_header = sn
        if not onts_d:
            # 01/12 (Luiz OK): 31 MESH aprovados de ago-nov têm ONT instalada sem retirada → lança só a instalada.
            # Risco de o Ativa rejeitar (não faz sentido ONT nova sem retirar a velha) — fica avisado no relatório.
            motivos.append('ATENÇÃO: ONT instalada sem ONT retirada no WFM — lançada só a nova (pode ser rejeitada)')
        y = onts_d[0] if onts_d else None
    if onts_i and onts_d:
        ld = linha_livre(y['cod']) or next((k for k in por_base.get(y['cod'], [])), None)
        if not ld:
            return None, 'lista', motivos + ['Não existe linha M.%sB no Ativa para a ONT retirada %s' % (y['cod'], y.get('sn') or '')], '', ''
        sn_d = y['sn'] if y.get('sn') and 'SEM SERIAL' not in y['sn'].upper() else ''
        if not sn_d:
            return None, 'lista', motivos + ['ONT retirada sem serial no inventário do WFM'], '', ''
        linhas_plano.append({'id': ld['id'], 'cod': ld['cod'], 'lado': 'desinstalado', 'q': '1', 'sn': sn_d})
        lancado.append('ONT retirada %s=1 %s' % (ld['cod'], sn_d))
    elif not onts_i:
        if onts_d:
            return None, 'lista', motivos + ['Inventário tem ONT retirada mas nenhuma instalada — conferir'], '', ''
        sn_olt, motivo_olt = ont_olt or (None, 'OLT Cloud não consultado')
        if not sn_olt:
            return None, 'lista', motivos + ['Sem troca de ONT | ' + motivo_olt], '', ''
        ont_header = sn_olt
        motivos.append('Sem troca de ONT — serial da ONT do cliente pelo OLT Cloud')

    # ── cabo e conectores: só se estiverem no inventário ──
    cabo = sum(x['q'] or 0 for x in wfm.get('I', []) if x['cod'] == COD_CABO)
    if cabo > 0:
        l = (por_base.get(COD_CABO) or [None])[0]
        if not l:
            return None, 'lista', motivos + ['Inventário tem %g m de cabo, mas o item não tem a linha M.%sB' % (cabo, COD_CABO)], '', ''
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % cabo, 'sn': ''})
        lancado.append('cabo %gm' % cabo)
        usadas.add(l['id'])
    por_linha = {}
    for c in CONECTORES:
        q = sum(x['q'] or 0 for x in wfm.get('I', []) if x['cod'] == c)
        if q <= 0:
            continue
        alvo = c if por_base.get(c) else (CONECTOR_EQUIV.get(c) if por_base.get(CONECTOR_EQUIV.get(c, '')) else None)
        if not alvo:
            return None, 'lista', motivos + ['Sem a linha M.%sB (conector) no Ativa' % c], '', ''
        por_linha[alvo] = por_linha.get(alvo, 0) + q
    total = 0
    for c, q in por_linha.items():
        q = min(q, 2 - total)
        if q <= 0:
            motivos.append('Mais de 2 conectores no WFM — lançado no máximo 2')
            break
        total += q
        l = por_base[c][0]
        linhas_plano.append({'id': l['id'], 'cod': l['cod'], 'lado': 'instalado', 'q': '%g' % q, 'sn': ''})
        lancado.append('conector %s=%g' % (c, q))
        usadas.add(l['id'])

    fora = [x for x in wfm.get('I', []) if x['cod'] not in FORA_DO_ATIVA and not RE_FORA.search(x['modelo']) and x['cod'] != COD_CABO
            and x['cod'] not in CONECTORES and not x.get('sn')]
    for x in fora:
        motivos.append('Material %s não lançado (não faz parte da regra): %s' % (x['cod'], x['modelo'][:40]))

    # ── serviço AT.03 = 1 ──
    serv = [l for l in form['linhas'] if l['cod'] == 'AT.03']
    if not serv:
        return None, 'lista', motivos + ['Sem a linha AT.03 no Ativa'], '', ''
    linhas_plano.append({'id': serv[0]['id'], 'cod': 'AT.03', 'lado': 'instalado', 'q': '1', 'sn': sn_servico})
    lancado.insert(0, 'AT.03=1 %s' % sn_servico)

    # zera serviço, cabo/conectores e TODAS as linhas de equipamento (tira MESH repetido no BB/BBB)
    zerar = [l['id'] for l in form['linhas'] if l['cod'].startswith('AT.') or re.match(r'^M\.(%s)(B+)$' % '|'.join([COD_CABO] + CONECTORES), l['cod'])
             or (l['cod'].startswith('M.') and RE_EQUIP.search(l['desc']))
             or fora_do_ativa_linha(l)]   # 10/12: zera espiral tube e outros sem estoque
    plano = {'zerar': zerar, 'linhas': linhas_plano, 'ont': ont_header, 'nap': None}
    return plano, 'ok', motivos, '; '.join(lancado), ont_header


# ═════════════════════════════ etapa completa ═════════════════════════════
def preencher_ativacoes(cfg, drv, ativa, ofs, executadas, mes_ref, etapa_cb=lambda *a: None, checar_parada=lambda: None, olt=None):
    """mes_ref: date de qualquer dia do mês dos BMs. executadas: [(polo, reg_do_consolidado)].
    Devolve a lista de linhas do relatório."""
    modo = (cfg.get('ativacao_modo') or 'teste').lower()
    arq_iq = achar_iq09(cfg)
    if not arq_iq:
        raise RuntimeError('Não achei a IQ09 (EXPORT*.xlsx) em Downloads — baixe a IQ09 ou ponha o caminho em "arquivo_iq09" no config')
    iq = IQ09(arq_iq)
    iq.velha = iq.idade_dias > float(cfg.get('iq09_dias_para_rejeitar', 2))
    if iq.velha:
        log.warning('IQ09 de %s (%.0f dias): está velha — serial fora dela vai para "Ver com o Luiz" em vez de ser rejeitado. Atualize a IQ09.', iq.data, iq.idade_dias)
    lote_para_polo = {p['lote_ativa']: nome for nome, p in cfg['polos'].items()}

    # consolidado: contrato -> atividades de ativação concluídas
    por_contrato = defaultdict(list)
    por_contrato_mesh = defaultdict(list)   # 01/12: atividades "Roteador MESH" (BM de Ativação MESH)
    tarefas_mesh = set(cfg.get('tarefas_mesh', ['Roteador MESH']))
    # 14/12: Remanejamento Externo / Interno (remanejamento_ativa.py) — só com "resolver_remanejamentos": true
    import remanejamento_ativa as REM
    com_rem = bool(cfg.get('resolver_remanejamentos', False))
    por_rem = {t: defaultdict(list) for t in REM.TIPO_OFS_REM.values()}
    for polo, r in executadas:
        tipo = str(r.get('Tipo de Atividade') or '').strip()
        k = norm_contrato(r.get('Contrato'))
        if k and com_rem and tipo in por_rem:
            por_rem[tipo][(polo, k)].append(r)
            continue
        if not k or tipo not in ('Ativação', 'Ativação Corporativo'):
            continue
        if str(r.get('Tarefa') or '').strip() in tarefas_mesh:
            por_contrato_mesh[(polo, k)].append(r)
        else:
            por_contrato[(polo, k)].append(r)

    drv.switch_to.window(ativa.aba)
    mes = '%02d/%04d' % (mes_ref.month, mes_ref.year)
    lotes = sorted(lote_para_polo)
    descs = DESC_BMS + (['Remanejamento Externo', 'Remanejamento externo', 'Remanejamento Interno', 'Remanejamento interno'] if com_rem else [])
    r = drv.execute_async_script(JS_BMS_ATIVACAO, lotes, _integradores(cfg), mes, descs) or {'erro': 'login'}   # 01/12: janela sem resposta = sem sessão
    if r.get('erro') == 'login':
        ativa.entrar()
        r = drv.execute_async_script(JS_BMS_ATIVACAO, lotes, _integradores(cfg), mes, descs) or {'erro': 'login'}   # 01/12: janela sem resposta = sem sessão
    if r.get('erro'):
        raise RuntimeError('Ativa: erro listando os BMs de ativação: %s' % r['erro'])
    bms = r['bms']
    if cfg.get('_so_mesh'):   # 01/12: opção "Só as Ativações MESH"
        bms = [b for b in bms if b['desc'] == 'Ativação MESH']
    log.info('Ativação: BMs de %s: %s', mes, ', '.join('%s (%s %s)' % (b['num'], b['lote'], b['desc']) for b in bms) or 'nenhum')

    wfm = WFM(drv, cfg, ofs)
    rel = []
    alvo = []
    rej = Rejeitador(drv, modo, cfg.get('rejeitar_nao_resolvidos', True))
    for b in bms:
        todos = drv.execute_async_script(JS_ITENS_BM, b['num'], 'TD').get('itens', [])
        conta = defaultdict(int)
        for it in todos:
            if it['ident']:   # 01/12: na MESH a lista do Ativa não mostra o identificador (vazio) — não conta como duplicado
                conta[it['ident']] += 1
        eps = [it for it in todos if (it['status'].lower().startswith('em preench')
               or (it['status'].lower().startswith('rejeitado') and rej.nosso(it['item']))) and not rej.fora(it['item'])]
        for it in eps:
            alvo.append((b, it, conta[it['ident']] if it['ident'] else 1))
    log.info('Ativação: %d item(ns) Em Preenchimento para preencher (modo %s).', len(alvo), modo)

    seguidos = ErrosSeguidos(cfg.get('parar_apos_erros_seguidos', 8))
    travadas = 0   # 11/12: abas travadas seguidas (igual aos reparos)
    memoria = MemoriaPulados('ativacao', cfg.get('resolver_pular_dias', 3), ligado=(modo != 'teste' and not cfg.get('resolver_conferir_tudo')))
    for n, (b, it, ndup) in enumerate(alvo, 1):
        checar_parada()
        if rel and rel[-1].get('Resultado') != 'Erro':
            seguidos.ok()
            travadas = 0
        etapa_cb('rodando', '%d de %d — item %s (%s)' % (n, len(alvo), it['item'], b['lote']))
        polo = lote_para_polo.get(b['lote'], b['lote'])
        linha = {'Polo': polo, 'BM': b['num'], 'Tipo BM': b['desc'], 'Item': it['item'], 'Contrato': it['ident'],
                 'ID Atividade OFS': '', 'NAP': '', 'ONT': '', 'O que foi lançado': '', 'Resultado': '', 'Motivo / observação': ''}
        linha['_ja_rejeitado'] = it['status'].lower().startswith('rejeitado')   # 26/11: já está rejeitado por nós
        rel.append(linha)
        try:
            if not it['ident']:
                # 01/12: item sem identificador na lista (MESH) — o contrato está no próprio item (campo contrato_cliente)
                drv.switch_to.window(ativa.aba)
                drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                time.sleep(1)
                f0 = drv.execute_script(JS_LER_FORM) or {}
                it['ident'] = norm_contrato(((f0.get('contrato') or {}).get('v')) or '')
                linha['Contrato'] = it['ident']
                if not it['ident']:
                    linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'Item sem contrato no Ativa (lista e formulário)'})
                    continue
            vista = memoria.pular(it['item'])
            if vista:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': '(já conferido em %s — pulado) %s' % (vista.get('data'), vista.get('motivo'))})
                continue
            if ndup > 1:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'Contrato aparece %d vezes neste BM (duplicado) — não preenchido' % ndup})
                continue
            eh_mesh = b['desc'] == 'Ativação MESH'
            tr = REM.tipo_rem(b['desc'])   # 14/12: 'ext' | 'int' | None
            base = por_rem[REM.TIPO_OFS_REM[tr]] if tr else (por_contrato_mesh if eh_mesh else por_contrato)
            regs = base.get((polo, norm_contrato(it['ident'])), [])
            if not regs:   # 27/11: a atividade pode estar na aba de outro polo (técnico de outra fila)
                regs = [x for (p_, c_), lst in base.items() if c_ == norm_contrato(it['ident']) for x in lst]
            prefer = [x for x in regs if str(x.get('Tipo de Atividade')).strip() == (TIPOS_OFS.get(b['desc']) or [REM.TIPO_OFS_REM.get(tr)])[0]]
            regs = prefer or regs
            dados = None
            if not regs and tr:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': '%s do contrato não achado no consolidado' % REM.TIPO_OFS_REM[tr]})
                continue
            if not regs and eh_mesh:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'Atividade "Roteador MESH" do contrato não achada no consolidado'})
                continue
            if not regs:
                # 27/11 (Luiz): se está no Ativa, foi lançado em algum momento — procura no WFM pelo contrato
                achou = wfm.achar_ativacao(it['ident'])
                if not achou:
                    linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'Contrato não achado como Ativação concluída no consolidado nem no WFM'})
                    continue
                id_ofs, dados = achou
                linha['ID Atividade OFS'] = id_ofs
                linha['Motivo / observação'] = 'Ativação achada no WFM pelo contrato (não estava no consolidado)'
            elif len({str(x.get('ID Atividade')) for x in regs}) > 1:
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': 'Mais de uma ativação no consolidado para o contrato: %s' % ', '.join(sorted({str(x.get('ID Atividade')) for x in regs}))})
                continue
            else:
                id_ofs = re.sub(r'\.0$', '', str(regs[0].get('ID Atividade') or '').strip())
                linha['ID Atividade OFS'] = id_ofs

            dados = dados or wfm.ler(id_ofs, it['ident'])
            ont_olt = None
            if tr and (tr == 'int' or not any(RE_ONT.search(x['tipo'] + ' ' + x['modelo']) and not RE_MESH.search(x['tipo'] + ' ' + x['modelo'])
                                               for x in dados.get('I', []) if x.get('sn'))):
                # 14/12: remanejamento sem ONT no inventário — a ONT do cliente vem do OLT Cloud
                if olt is None:
                    ont_olt = (None, 'OLT Cloud não disponível nesta rodada')
                else:
                    sn_o, mot_o, _ = olt.ont_do_cliente(it['ident'])
                    ont_olt = (sn_o, mot_o)
            if eh_mesh and not any(RE_ONT.search(x['tipo'] + ' ' + x['modelo']) and not RE_MESH.search(x['tipo'] + ' ' + x['modelo'])
                                   for x in dados.get('I', []) if x.get('sn')):
                # MESH sem troca de ONT: o serial da ONT do cliente vem do OLT Cloud (igual ao reparo sem troca)
                if olt is None:
                    ont_olt = (None, 'OLT Cloud não disponível nesta rodada')
                else:
                    sn_o, mot_o, _ = olt.ont_do_cliente(it['ident'])
                    ont_olt = (sn_o, mot_o)
            drv.switch_to.window(ativa.aba)
            drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
            time.sleep(1)
            form = drv.execute_script(JS_LER_FORM)
            if form.get('erro'):
                if not ativa._logado():
                    ativa.entrar()
                    drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                    time.sleep(1)
                    form = drv.execute_script(JS_LER_FORM)
                if form.get('erro'):
                    raise RuntimeError('Não abriu o formulário de edição do item')

            if tr == 'ext':
                plano, res, motivos, lancado, ont = REM.montar_plano_rem_ext(form, dados, iq, b['lote'], ont_olt)
            elif tr == 'int':
                plano, res, motivos, lancado, ont = REM.montar_plano_rem_int(form, dados, iq, b['lote'], ont_olt)
            elif eh_mesh:
                plano, res, motivos, lancado, ont = montar_plano_mesh(form, dados, iq, b['lote'], ont_olt)
            else:
                plano, res, motivos, lancado, ont, _ = montar_plano(form, dados, iq, b['lote'])
            # histórico ago–out/2026: as únicas reprovações da Copel nas ativações foram DUPLICIDADE (mesmo item em 2 BMs)
            dup = [e for e in (form.get('erros') or []) if re.search(r'DUPLICIDADE.*tipos\s+iguais', e, re.I)]
            if dup and res in ('ok', 'rejeitar'):
                res, motivos = 'lista', motivos + ['Duplicado em outro BM (a Copel reprova) — ver qual dos dois fica: %s' % dup[0].split('::')[-1].strip()[:120]]
            motivos = list(motivos) + list((dados or {}).get('avisos_site') or [])   # 14/12: WFM × site / material do site
            # 14/12 (Luiz): serial repetido em outro contrato (site do inventário + registro do Atlas) e quantidade absurda
            if plano and res == 'ok':
                import inventario_site as IS
                trava = IS.guarda(cfg).conferir(plano, it['ident'], dados.get('I'))
                if trava:
                    res, motivos = 'lista', motivos + trava
            # NAP
            sem_nap = eh_mesh or tr == 'int'   # 14/12: Rem. Interno fica na mesma caixa
            nap = (dados.get('nap') or '').strip() if not sem_nap else ''
            if not nap and plano and not sem_nap:
                nap = nap_do_cob(drv, cfg, it['ident'])
                if nap:
                    motivos.append('NAP pega no COB')
            if not nap and plano and not sem_nap and (dados.get('splitter') or '').strip():
                # regra do Luiz (17/11): sem NAP no WFM e no COB, usa o Splitter do WFM no lugar da NAP
                nap = dados['splitter'].strip()
                motivos.append('Sem NAP — usado o Splitter do WFM (%s)' % nap)
            linha.update({'NAP': nap, 'ONT': ont, 'O que foi lançado': lancado})
            if res == 'ok' and not nap and not sem_nap:
                res, motivos = 'lista', motivos + ['Sem NAP no WFM, no COB e sem Splitter no WFM']
            if res == 'lista':
                linha.update({'Resultado': 'Ver com o Luiz', 'Motivo / observação': ' | '.join(motivos)})
                continue
            if res == 'rejeitar':
                if modo == 'submeter':
                    rr = drv.execute_async_script(JS_REPROVAR, it['item'], MSG_REJEITA_IQ09)
                    linha.update({'Resultado': 'Rejeitado' if rr.get('ok') else 'Erro ao rejeitar', 'Motivo / observação': ' | '.join(motivos)})
                else:
                    linha.update({'Resultado': 'Rejeitaria (modo %s)' % modo, 'Motivo / observação': ' | '.join(motivos)})
                continue
            plano['nap'] = nap if not sem_nap else None
            if modo == 'teste':
                linha.update({'Resultado': 'OK — preencheria (modo teste)', 'Motivo / observação': ' | '.join(motivos)})
                continue
            ap = drv.execute_script(JS_APLICAR, plano)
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
            drv.execute_script(JS_LIBERAR_BOTAO, botao)
            drv.execute_script('arguments[0].click();', bt[0])
            time.sleep(2.5)
            st = drv.execute_async_script(JS_STATUS_ITEM, b['num'], it['item']).get('status', '')
            if modo == 'submeter' and st.lower().startswith(('em preench', 'rejeitado')):
                # o Ativa salvou, mas a verificação nova criou avisos que pedem justificativa: preenche e submete de novo
                drv.get(cfg['url_ativa'] + 'contratos/boletim_itens_editar.php?num_item_boletim=%s' % it['item'])
                time.sleep(1.5)
                novas = drv.execute_script(JS_JUSTIFICAR)
                bt2 = drv.find_elements('css selector', '[name="submeter_para_aprovacao"]')
                if bt2:
                    time.sleep(0.5)
                    drv.execute_script(JS_LIBERAR_BOTAO, 'submeter_para_aprovacao')
                    drv.execute_script('arguments[0].click();', bt2[0])
                    time.sleep(2.5)
                    st = drv.execute_async_script(JS_STATUS_ITEM, b['num'], it['item']).get('status', '')
                    motivos.append('Submetido na 2ª tentativa (justificativas novas: %s)' % (', '.join(novas) or 'nenhuma'))
            ok = (modo == 'submeter' and not st.lower().startswith(('em preench', 'rejeitado'))) or (modo == 'salvar')
            if ok:
                import inventario_site as IS
                IS.guarda(cfg).registrar(plano, it['ident'], it['item'], b['num'])
            linha.update({'Resultado': ('Submetido' if modo == 'submeter' else 'Salvo (não submetido)') if ok else 'Não submeteu — conferir',
                          'Motivo / observação': ' | '.join(motivos + (['Status agora: %s' % st] if st else []))})
        except Exception as e:
            log.warning('Ativação item %s: %s', it['item'], e)
            linha.update({'Resultado': 'Erro', 'Motivo / observação': str(e)[:200]})
            if 'crash' in str(e).lower() or 'from renderer' in str(e).lower():
                travadas += 1   # 11/12: mesma trava dos reparos — passou de 2 abas travadas seguidas, para
                if travadas > 2:
                    log.error('Ativação: parei — o Chrome travou %d vezes seguidas (memória do PC?). Faltaram %d item(ns); rode de novo depois.',
                              travadas, len(alvo) - n)
                    break
                _recuperar_abas(drv, cfg, ativa, ofs)
            elif tratar_sessao_ativa(drv, ativa, 'Ativação'):
                linha['Motivo / observação'] = 'Sessão do Ativa caiu — item não feito, rode de novo'
            elif seguidos.registrar(e):
                log.error('Ativação: parei — o mesmo erro %d vezes seguidas (%s). Faltaram %d item(ns); rode de novo depois de conferir.',
                          seguidos.n, str(e)[:120], len(alvo) - n)
                break
    memoria.registrar(rel)
    rej.processar(rel)
    return rel, modo, os.path.basename(arq_iq)


def _recuperar_abas(drv, cfg, ativa, ofs):
    """Uma aba do Chrome travou ("tab crashed"): fecha as abas mortas e abre de novo o Ativa e o WFM, para não perder o resto."""
    log.warning('Uma aba do Chrome travou — reabrindo o Ativa e o WFM e seguindo.')
    # 23/11: antes fechava todas as abas mortas e, se fossem todas, matava a janela inteira. Agora acha uma viva (ou "ressuscita"
    # uma travada mandando ela pra about:blank) antes de fechar as outras.
    vivas, mortas = [], []
    for h in list(drv.window_handles):
        try:
            drv.switch_to.window(h)
            drv.execute_script('return 1')
            vivas.append(h)
        except Exception:
            mortas.append(h)
    if not vivas:
        for h in mortas:
            try:
                drv.switch_to.window(h)
                drv.get('about:blank')
                vivas.append(h)
                mortas.remove(h)
                break
            except Exception:
                pass
    for h in mortas:
        try:
            drv.switch_to.window(h)
            drv.close()
        except Exception:
            pass
    if vivas:
        try:
            drv.switch_to.window(vivas[0])
        except Exception:
            pass
    try:
        drv.switch_to.new_window('tab')
        drv.get(cfg['url_ativa'] + 'contratos/boletim_escolher_contrato.php')
        ativa.aba = drv.current_window_handle
        drv.switch_to.new_window('tab')
        drv.get(cfg['url_ofs'])
        ofs.aba = drv.current_window_handle
        time.sleep(5)
    except Exception as e:
        log.warning('Não consegui reabrir as abas: %s', e)


def salvar_relatorio_ativacao(pasta, rel, modo, arq_iq):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from collections import Counter
    os.makedirs(pasta, exist_ok=True)
    nome = os.path.join(pasta, 'ativacao_%s.xlsx' % dt.datetime.now().strftime('%Y%m%d_%H%M'))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Resumo'
    ws.append(['Preenchimento das Ativações — %s (modo %s, IQ09 %s)' % (dt.datetime.now().strftime('%d/%m/%Y %H:%M'), modo, arq_iq)])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    for k, v in sorted(Counter(l['Resultado'].split(' (')[0].split(' —')[0] for l in rel).items()):
        ws.append([k, v])
    ws.column_dimensions['A'].width = 40
    cores = {'Submetido': 'E2EFDA', 'Salvo': 'E2EFDA', 'OK': 'E2EFDA', 'Rejeit': 'F8CBAD', 'Ver com': 'FFF2CC', 'Erro': 'F4B084', 'Não sub': 'F4B084'}
    for titulo, filtro in [('Itens', lambda l: True), ('Ver com o Luiz', lambda l: not l['Resultado'].startswith(('Submetido', 'Salvo', 'OK')))]:
        det = wb.create_sheet(titulo)
        det.append(COLS_REL_ATV)
        for c in det[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='1F4E78')
            c.alignment = Alignment(horizontal='center')
        for l in filter(filtro, rel):
            det.append([l.get(c, '') for c in COLS_REL_ATV])
            cor = next((v for k, v in cores.items() if l['Resultado'].startswith(k)), None)
            if cor:
                for c in det[det.max_row]:
                    c.fill = PatternFill('solid', fgColor=cor)
        for col, w in zip('ABCDEFGHIJK', [11, 8, 20, 10, 11, 12, 12, 18, 50, 24, 80]):
            det.column_dimensions[col].width = w
        det.freeze_panes = 'A2'
        det.auto_filter.ref = det.dimensions
    wb.save(nome)
    return nome
