# -*- coding: utf-8 -*-
"""14/12 (Luiz): inventário do Oracle pelo site CIP Platform (ciptelecom.site/inventario) + trava de serial repetido.

O site mostra todo material aplicado/retirado por contrato. O Atlas usa isso como mais um lugar de consulta:
  1. ONT/equipamento com serial que já aparece em OUTRO contrato (no site ou num lançamento anterior do próprio
     Atlas) → a atividade NÃO é submetida, vai para "Ver com o Luiz".
  2. Quantidade absurda no inventário da atividade (mais de 1 ONT instalada, mais de 4 conectores, ou o site
     mostrando 3+ ONTs no mesmo contrato — o "estoque do técnico" gravado na atividade)
     → também vai para o Luiz.
Se o site não abrir, o Atlas segue só com o registro local (C:\\CIP\\dados\\seriais_lancados.json) e avisa no log.
"""
import datetime as dt
import json
import logging
import os
import re
import threading
import time

log = logging.getLogger('orquestrador')

URL_PADRAO = 'https://ciptelecom.site'
ARQ_REGISTRO = r'C:\CIP\dados\seriais_lancados.json'
MAX_CONECTORES = 4
MAX_SERIAIS_SITE = 3          # 3+ ONTs no mesmo contrato no período = bloco de estoque do técnico

RE_ONT = re.compile(r'\bONT\b|\bONU\b|EG8145|HG8245|HG8\d\d|ZNID|F670|PX3321|TLSC|AN5506', re.I)
RE_MESH = re.compile(r'MESH|K562|WA8021|EDGE|ROTEADOR', re.I)
CONECTORES = ('15022859', '31002111', '31007337', '15022997')

JS_GET = r"""
var url = arguments[0], feito = arguments[arguments.length - 1];
fetch(url, {credentials: 'include'})
  .then(function (r) { return r.text().then(function (t) { feito({status: r.status, txt: t}); }); })
  .catch(function (e) { feito({status: 0, txt: String(e)}); });
"""

_lock = threading.Lock()
_GUARDA = None


def norm_sn(sn):
    s = re.sub(r'\s+', '', str(sn or '')).upper()
    m = re.fullmatch(r'HWTC([0-9A-F]{8})', s)
    return ('48575443' + m.group(1)) if m else s


def norm_contrato(c):
    s = re.sub(r'\D', '', str(c or ''))
    return s.lstrip('0') or s


def _tipo_norm(t):
    import unicodedata
    t = unicodedata.normalize('NFKD', str(t or '')).encode('ascii', 'ignore').decode().lower().strip()
    return re.sub(r'\s+', ' ', t)


def completar_wfm(cfg, dados, contrato, erro_wfm=None):
    """14/12 (Luiz, opção 1): o WFM continua sendo a fonte do material. O site só entra:
      - quando o WFM não trouxe o inventário (vazio ou não carregou) → usa o do site, com aviso;
      - quando os dois têm → compara e avisa as diferenças no relatório (não trava).
    Devolve os dados (o mesmo dict, com 'avisos_site'). Sem nada no site e com erro_wfm, devolve None."""
    g = guarda(cfg)
    dados = dados if dados is not None else {}
    dados.setdefault('avisos_site', [])
    vazio = erro_wfm is not None or not dados.get('tem_inventario') or not (dados.get('I') or dados.get('D'))
    if vazio:
        inv = g.inventario_da_atividade(contrato, dados.get('tipo'))
        if not inv:
            return None if erro_wfm is not None else dados
        dados.update({'I': inv['I'], 'D': inv['D'], 'tem_inventario': True, 'inventario_do_site': True})
        dados['avisos_site'].append('Material do inventário do SITE (atividade %s) — o WFM %s' %
                                    (inv['ativ'], 'não carregou (%s)' % str(erro_wfm)[:60] if erro_wfm is not None else 'veio sem inventário'))
        return dados
    try:
        dados['avisos_site'] += g.comparar(dados, contrato)
    except Exception as e:
        log.warning('Inventário do site: comparação falhou (%s)', str(e)[:80])
    return dados


def _so_data(v):
    return str(v or '')[:10]


class Guarda:
    """Junta o inventário do site e o registro local do Atlas. Uma só por rodada; segura entre as 2 janelas (lock)."""

    def __init__(self, cfg):
        self.cfg = cfg or {}
        self.arq = self.cfg.get('arq_seriais_lancados') or ARQ_REGISTRO
        self.site_ok = False
        self.motivo_site = 'site não consultado'
        # serial -> {contrato: {'apl': data, 'ret': data, 'ativ': set()}}
        self.site = {}
        # contrato -> nº de seriais aplicados no site
        self.seriais_por_contrato = {}
        self.itens_por_contrato = {}   # contrato -> itens do site (aplicado e retirado)
        self.registro = self._ler_registro()
        self.reservas = {}      # serial -> contrato (nesta rodada, antes do submeter)

    # ── registro local ──
    def _ler_registro(self):
        try:
            with open(self.arq, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {}

    def _gravar_registro(self):
        try:
            os.makedirs(os.path.dirname(self.arq), exist_ok=True)
            tmp = self.arq + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(self.registro, f, ensure_ascii=False, indent=1)
            os.replace(tmp, self.arq)
        except Exception as e:
            log.warning('Seriais lançados: não consegui gravar %s (%s)', self.arq, str(e)[:100])

    # ── site ──
    def carregar_json(self, dados_por_tipo):
        """dados_por_tipo: {'APPLIED': [json da API, ...], 'REMOVED': [...]} — separado para dar para testar sem o Chrome."""
        site, por_ct, itens_ct = {}, {}, {}
        for tipo, lista in dados_por_tipo.items():
            for j in lista:
                if (j.get('summary') or {}).get('truncado'):
                    log.warning('Inventário do site: a resposta veio cortada (truncado) — pode faltar serial.')
                for c in j.get('contratos') or []:
                    for i in c.get('itens') or []:
                        ct_i = norm_contrato(i.get('contract') or c.get('contract'))
                        itens_ct.setdefault(ct_i, []).append(dict(i, movementType=i.get('movementType') or tipo))
                        sn = norm_sn(i.get('serialNumber'))
                        if not sn or 'SEM SERIAL' in sn:
                            continue
                        ct = norm_contrato(i.get('contract') or c.get('contract'))
                        e = site.setdefault(sn, {}).setdefault(ct, {'apl': '', 'ret': '', 'ativ': set(), 'cliente': ''})
                        e['cliente'] = i.get('customerName') or c.get('customerName') or ''
                        e['ativ'].add(str(i.get('activityExternalId') or ''))
                        d = _so_data(i.get('movementAt'))
                        if (i.get('movementType') or tipo) == 'REMOVED':
                            e['ret'] = max(e['ret'], d)
                        else:
                            e['apl'] = max(e['apl'], d)
                            nome = '%s %s' % (i.get('materialName') or '', i.get('unit') or '')
                            if RE_ONT.search(nome) and not RE_MESH.search(nome):   # só ONT (mesh com 2 unidades é normal)
                                por_ct.setdefault(ct, set()).add(sn)
        self.site = site
        self.itens_por_contrato = itens_ct
        self.seriais_por_contrato = {k: len(v) for k, v in por_ct.items()}
        self.site_ok = True
        self.motivo_site = ''
        log.info('Inventário do site: %d serial(is) em %d contrato(s).', len(site), len(por_ct))

    def carregar_do_site(self, drv, esperar_login, meses=2):
        """Abre o site numa aba do Chrome do Atlas (pede o login, se precisar) e baixa aplicado + retirado
        do mês passado e deste mês, um mês por vez."""
        base = (self.cfg.get('url_inventario_site') or URL_PADRAO).rstrip('/')
        antes = drv.current_window_handle
        try:
            drv.switch_to.new_window('tab')
            drv.get(base + '/inventario')
            time.sleep(3)
            drv.set_script_timeout(120)

            def logado():
                try:
                    r = drv.execute_async_script(JS_GET, '/api/auth/me')
                    return r.get('status') == 200
                except Exception:
                    return False
            esperar_login('CIP Platform', 'Entre no site ciptelecom.site nessa aba do Chrome (o inventário do Oracle) e clique em "OK — já estou logado".',
                          logado, recarregar=lambda: drv.get(base + '/inventario'), drv=drv)
            hoje = dt.date.today()
            ini = hoje.replace(day=1)
            janelas = []
            for _ in range(meses):
                fim = (ini.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
                janelas.append((ini, min(fim, hoje)))
                ini = (ini - dt.timedelta(days=1)).replace(day=1)
            dados = {'APPLIED': [], 'REMOVED': []}
            for tipo in dados:
                for a, b in janelas:
                    url = '/api/inventory/medicao?from=%s&to=%s&type=%s' % (a.isoformat(), b.isoformat(), tipo)
                    r = drv.execute_async_script(JS_GET, url)
                    if r.get('status') != 200:
                        raise RuntimeError('API respondeu %s em %s' % (r.get('status'), url))
                    dados[tipo].append(json.loads(r['txt']))
            self.carregar_json(dados)
        except Exception as e:
            if type(e).__name__ == 'Parado':   # o Parar do Atlas passa direto
                raise
            self.site_ok = False
            self.motivo_site = str(e).split('\n')[0][:120]
            log.warning('Inventário do site não carregou (%s) — sigo só com o registro local de seriais.', self.motivo_site)
        finally:
            try:
                drv.close()
            except Exception:
                pass
            try:
                drv.switch_to.window(antes)
            except Exception:
                pass

    # ── inventário do site no formato do WFM (14/12, opção 1 do Luiz: WFM principal, site completa) ──
    def inventario_da_atividade(self, contrato, tipo_atividade):
        """{'I': [...], 'D': [...], 'ativ': id} da atividade desse contrato e tipo no site, no formato do parse_inventario
        do WFM ({tipo, cod, modelo, sn, q}). None se o site não tem, ou tem mais de uma atividade desse tipo (ambíguo)."""
        if not self.site_ok:
            return None
        itens = self.itens_por_contrato.get(norm_contrato(contrato)) or []
        alvo = _tipo_norm(tipo_atividade)
        if alvo:
            itens = [i for i in itens if _tipo_norm(i.get('tipoAtividade')) == alvo]
        ativs = {str(i.get('activityExternalId') or '') for i in itens}
        if not itens or len(ativs) != 1:
            return None
        out = {'I': [], 'D': [], 'ativ': ativs.pop()}
        for i in itens:
            x = {'tipo': i.get('unit') or '', 'cod': str(i.get('materialCode') or ''), 'modelo': i.get('materialName') or '',
                 'sn': norm_sn(i.get('serialNumber')), 'q': i.get('quantity') or 0}
            out['D' if i.get('movementType') == 'REMOVED' else 'I'].append(x)
        return out

    def comparar(self, dados, contrato):
        """Avisos (não trava) quando o WFM e o site discordam na mesma atividade: seriais, cabo e conectores."""
        inv = self.inventario_da_atividade(contrato, dados.get('tipo'))
        if not inv:
            return []
        av = []
        for lado, nome in (('I', 'instalado'), ('D', 'retirado')):
            w = {norm_sn(x.get('sn')) for x in dados.get(lado) or [] if x.get('sn') and 'SEM SERIAL' not in str(x.get('sn')).upper()}
            st = {x['sn'] for x in inv[lado] if x['sn']}
            if w != st:
                av.append('WFM × site: serial %s diferente (WFM: %s · site: %s)' % (nome, ', '.join(sorted(w)) or 'nenhum', ', '.join(sorted(st)) or 'nenhum'))
        soma = lambda lst, cods: sum(x.get('q') or 0 for x in lst if str(x.get('cod')) in cods)
        for nome, cods in (('cabo (m)', ('20014434',)), ('conectores', CONECTORES)):
            a, b = soma(dados.get('I') or [], cods), soma(inv['I'], cods)
            if abs(a - b) > 0.01:
                av.append('WFM × site: %s diferente (WFM %g · site %g)' % (nome, a, b))
        return av

    # ── conferência ──
    @staticmethod
    def seriais_do_plano(plano):
        out = []
        if not plano:
            return out
        if plano.get('ont'):
            out.append(norm_sn(plano['ont']))
        for l in plano.get('linhas') or []:
            if l.get('sn') and l.get('lado', 'instalado') == 'instalado':
                out.append(norm_sn(l['sn']))
        return [s for s in dict.fromkeys(out) if s and 'SEM SERIAL' not in s]

    def conferir(self, plano, contrato, inv_i=None, eh_rdm=False):
        """Devolve a lista de motivos para NÃO submeter (vazia = pode seguir). Reserva os seriais nesta rodada."""
        ct = norm_contrato(contrato)
        motivos = []
        # quantidade absurda no inventário do WFM da atividade
        if inv_i:
            onts = [x for x in inv_i if RE_ONT.search('%s %s' % (x.get('tipo', ''), x.get('modelo', ''))) and not RE_MESH.search('%s %s' % (x.get('tipo', ''), x.get('modelo', '')))]
            if len(onts) > 1:
                motivos.append('Inventário com %d ONTs instaladas na mesma atividade (%s) — parece o estoque do técnico, conferir'
                               % (len(onts), ', '.join(x.get('sn') or x.get('cod', '') for x in onts)[:120]))
            q_con = sum(x.get('q') or 0 for x in inv_i if x.get('cod') in CONECTORES)
            if q_con > MAX_CONECTORES and not eh_rdm:
                motivos.append('Inventário com %g conectores (máx. %d) — conferir' % (q_con, MAX_CONECTORES))
        if self.site_ok and self.seriais_por_contrato.get(ct, 0) >= MAX_SERIAIS_SITE:
            motivos.append('No inventário do site o contrato tem %d ONTs aplicadas — parece o estoque do técnico, conferir'
                           % self.seriais_por_contrato[ct])
        with _lock:
            for sn in self.seriais_do_plano(plano):
                # 1) site: aplicado em outro contrato e não retirado de lá depois
                for outro, e in (self.site.get(sn) or {}).items():
                    if outro == ct or not e['apl']:
                        continue
                    if e['ret'] and e['ret'] >= e['apl']:
                        continue
                    motivos.append('SERIAL REPETIDO: %s também está no contrato %s (%s, atividade %s, %s) no inventário do site'
                                   % (sn, outro, e['cliente'][:30], '/'.join(sorted(a for a in e['ativ'] if a))[:60], e['apl']))
                # 2) registro do Atlas: já submetido para outro contrato
                r = self.registro.get(sn)
                if r and norm_contrato(r.get('contrato')) != ct:
                    motivos.append('SERIAL REPETIDO: %s já foi lançado pelo Atlas no contrato %s (item %s, BM %s, %s)'
                                   % (sn, r.get('contrato'), r.get('item'), r.get('bm'), r.get('data')))
                # 3) nesta mesma rodada (as 2 janelas)
                res = self.reservas.get(sn)
                if res and res != ct:
                    motivos.append('SERIAL REPETIDO: %s está em outro item desta rodada (contrato %s)' % (sn, res))
            if not motivos:
                for sn in self.seriais_do_plano(plano):
                    self.reservas[sn] = ct
        return motivos

    def registrar(self, plano, contrato, item='', bm=''):
        """Depois de submetido/salvo: guarda os seriais no registro local."""
        with _lock:
            for sn in self.seriais_do_plano(plano):
                self.registro[sn] = {'contrato': norm_contrato(contrato), 'item': str(item), 'bm': str(bm),
                                     'data': dt.datetime.now().strftime('%d/%m/%Y %H:%M')}
            self._gravar_registro()


def iniciar(cfg, drv=None, esperar_login=None):
    """Chamado pelo orquestrador antes do Resolver. Sem drv (ou com a opção desligada): só o registro local."""
    global _GUARDA
    g = Guarda(cfg)
    if drv is not None and esperar_login is not None and cfg.get('usar_inventario_site', True):
        g.carregar_do_site(drv, esperar_login)
    _GUARDA = g
    return g


def guarda(cfg=None):
    """A guarda da rodada; se o orquestrador não iniciou (teste avulso), cria uma só com o registro local."""
    global _GUARDA
    if _GUARDA is None:
        _GUARDA = Guarda(cfg or {})
    return _GUARDA
