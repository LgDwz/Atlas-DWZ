# -*- coding: utf-8 -*-
"""
OLT Cloud (volt.liggatelecom.com.br) — 23/11: de onde vem o serial da ONT do cliente nos reparos SEM troca de ONT
(o técnico não baixa a ONT no inventário porque ela não foi trocada). Precisa da VPN (FortiClient) e do login do Luiz.

Só lê. A busca é feita pelo filtro da tela, como a pessoa faz (a busca "por trás" desloga o site).
O filtro aceita vários contratos de uma vez com "||".
"""
import re
import time
import logging

log = logging.getLogger('orquestrador')

URL_PADRAO = 'https://volt.liggatelecom.com.br/onu/device/buscar'
MODELOS_PULAR = ('PX3321-T1',)   # Zyxel: o OLT Cloud mostra um serial "HWTC…" que não tem nada a ver com o da IQ09 (S254E/S264E)

JS_LER = r"""
var t = document.querySelector('#table-wrapper'); if (!t) return {sem_tabela: true};
var lin = Array.from(t.querySelectorAll('tr'));
var cab = null, out = [];
for (var i = 0; i < lin.length; i++) {
  var c = Array.from(lin[i].cells).map(function (x) { return x.textContent.replace(/\s+/g, ' ').trim(); });
  if (!cab && c.indexOf('SN ONU') >= 0) { cab = c; continue; }
  if (!cab || c.length < cab.length - 1) continue;
  var o = {};
  cab.forEach(function (h, j) { if (h) o[h] = c[j] || ''; });
  var st = lin[i].querySelector('[title]'), cor = '';
  Array.from(lin[i].querySelectorAll('*')).forEach(function (e) { var k = String(e.className || ''); if (/green|online|red|loss|inativ|offline|energia/i.test(k)) cor += ' ' + k; });
  o._status = ((st && st.getAttribute('title')) || '') + cor;
  if (o['SN ONU']) out.push(o);
}
return {linhas: out, cab: cab};
"""

# 30/11: pesquisa sem digitar na tela — manda o mesmo formulário de filtro que a página manda (POST) e lê a tabela
# que volta. Testado com 290 contratos em segundos; não sofre com a tela se redesenhando.
JS_FETCH = r"""
var campo = arguments[0], valor = arguments[1], feito = arguments[arguments.length - 1];
try {
  var ref = document.querySelector('input[name=alias]');
  var form = ref && ref.form;
  if (!form) { feito({erro: 'sem formulário'}); return; }
  var fd = new FormData(form);
  ['cliente','cliente_login','alias','cto_nome_porta','sn_onu','modelo','s_p_o','status','rx_onu','rx_olt','equipment_modelo','last_status_change'].forEach(function (k) { if (fd.has(k)) fd.set(k, ''); });
  fd.set(campo, valor);
  fetch(form.getAttribute('action') || location.pathname, {method: 'POST', body: fd, credentials: 'include'})
    .then(function (r) { return r.text(); })
    .then(function (h) {
      var d = new DOMParser().parseFromString(h, 'text/html');
      var t = d.querySelector('#table-wrapper'); if (!t) { feito({erro: 'sem tabela', login: /senha|login/i.test(h.slice(0, 3000))}); return; }
      var lin = Array.from(t.querySelectorAll('tr')), cab = null, out = [];
      for (var i = 0; i < lin.length; i++) {
        var c = Array.from(lin[i].cells).map(function (x) { return x.textContent.replace(/\s+/g, ' ').trim(); });
        if (!cab && c.indexOf('SN ONU') >= 0) { cab = c; continue; }
        if (!cab || c.length < cab.length - 1) continue;
        var o = {}, stt = '';
        cab.forEach(function (hh, j) { if (hh) { o[hh] = c[j] || ''; if (/^Status/.test(hh)) stt = c[j] || ''; } });
        var st = lin[i].querySelector('[title]'), cor = '';
        Array.from(lin[i].querySelectorAll('*')).forEach(function (e) { var k = String(e.className || ''); if (/green|online|red|loss|inativ|offline|energia/i.test(k)) cor += ' ' + k; });
        o._status = stt + ' ' + ((st && st.getAttribute('title')) || '') + cor;
        if (o['SN ONU']) out.push(o);
      }
      feito({linhas: out});
    })
    .catch(function (e) { feito({erro: String(e)}); });
} catch (e) { feito({erro: String(e)}); }
"""


def serial_ativa(sn):
    """HWTC2A018AB9 -> 485754432A018AB9 (Huawei: o vendor "HWTC" em hexa). Outros fabricantes ficam como estão."""
    s = (sn or '').strip().upper()
    m = re.fullmatch(r'HWTC([0-9A-F]{8})', s)
    return ('48575443' + m.group(1)) if m else s


class OLTCloud:
    def __init__(self, drv, cfg, esperar_login, checar_parada=lambda: None):
        self.drv, self.cfg, self.esperar_login, self.checar = drv, cfg, esperar_login, checar_parada
        self.url = cfg.get('url_olt_cloud') or URL_PADRAO
        self.aba = None
        self.cache = {}
        self.indisponivel = ''

    def _logado(self):
        try:
            return bool(self.drv.find_elements('css selector', 'input[name="cliente_login"]'))
        except Exception:
            return False

    def _pagina_de_erro(self):
        try:
            u = self.drv.current_url or ''
            return u.startswith('chrome-error') or 'ERR_' in (self.drv.page_source or '')[:5000]
        except Exception:
            return True

    def entrar(self):
        """Abre o OLT Cloud numa aba. Sem VPN: abre o FortiClient e pede para conectar. Sem login: pede o login."""
        d = self.drv
        if self.aba is None:
            d.switch_to.new_window('tab')
            self.aba = d.current_window_handle
        d.switch_to.window(self.aba)
        try:
            d.get(self.url)
        except Exception as e:      # 24/11: sem VPN o Chrome dá ERR_NAME_NOT_RESOLVED e o get estoura — é o mesmo caso da página de erro
            log.warning('OLT Cloud não abriu (%s) — VPN desligada?', str(e).split('\n')[0][:80])
        time.sleep(2)
        if self._pagina_de_erro() and self.cfg.get('ligar_vpn_sozinho', True):
            # 15/12 (Luiz): o Atlas abre o FortiClient e clica em Conectar sozinho ("VPN Ligga" já cadastrada)
            try:
                import vpn_forti
                if vpn_forti.ligar():
                    try:
                        d.get(self.url)
                    except Exception:
                        pass
                    time.sleep(3)
            except Exception as e:
                log.warning('VPN: não consegui ligar sozinho (%s).', str(e)[:100])
        if self._pagina_de_erro():
            try:
                import os
                for p in (r'C:\Program Files\Fortinet\FortiClient\FortiClient.exe', r'C:\Program Files (x86)\Fortinet\FortiClient\FortiClient.exe'):
                    if os.path.isfile(p):
                        os.startfile(p)
                        break
            except Exception:
                pass
            def _recarregar():
                try:
                    d.get(self.url)
                except Exception:
                    pass
            self.esperar_login('VPN', 'O OLT Cloud precisa da VPN: no FortiClient (já abri) clique em Conectar. Depois entre no OLT Cloud se pedir e clique em "OK — já estou logado".',
                               lambda: not self._pagina_de_erro() and self._logado(), recarregar=_recarregar)
        if not self._logado():
            self.esperar_login('OLT Cloud', 'Entre no OLT Cloud (volt.liggatelecom.com.br) nessa aba do Chrome até aparecer a lista de ONUs.',
                               self._logado, recarregar=lambda: d.get(self.url), drv=d)

    def buscar(self, contratos, lote=25):
        """{contrato: [ {sn, sn_ativa, modelo, cto, status, rx_onu, alteracao} ]} — busca em lotes com "||"."""
        falta = [c for c in dict.fromkeys(str(x).strip() for x in contratos if str(x).strip()) if c not in self.cache]
        if not falta:
            return self.cache
        if self.indisponivel:
            return self.cache
        try:
            if self.aba is None or not self._logado():
                self.entrar()
        except Exception as e:
            self.indisponivel = 'OLT Cloud não abriu (%s)' % str(e)[:80]
            log.warning(self.indisponivel)
            return self.cache
        t0 = time.time()
        log.info('OLT Cloud: buscando %d contrato(s) em lotes de %d…', len(falta), lote)
        # 30/11 (Luiz): pesquisa primeiro pela DESCRIÇÃO (onde o contrato sempre aparece) e só o que não achar
        # vai de novo pelo Login. A Descrição aceita "||" (testado 27/11).
        for i in range(0, len(falta), lote):
            self.checar()
            grupo = falta[i:i + lote]
            for c in grupo:
                self.cache.setdefault(c, [])
            self._guardar(grupo, self._filtrar('alias', '||'.join(grupo), grupo))
        faltou = [c for c in falta if not self.cache.get(c)]
        if faltou:
            log.info('OLT Cloud: %d contrato(s) não achados pela Descrição — pesquisando pelo Login…', len(faltou))
            for i in range(0, len(faltou), lote):
                self.checar()
                grupo = faltou[i:i + lote]
                self._guardar(grupo, self._filtrar('cliente_login', '||'.join(grupo), grupo))
        achou = sum(1 for c in falta if self.cache.get(c))
        log.info('OLT Cloud: %d de %d contrato(s) achados em %.0f s.', achou, len(falta), time.time() - t0)
        # 30/11: trava de segurança — se quase nada foi achado, o problema é o OLT Cloud (tela/sessão/VPN), não os
        # contratos. Não marca ninguém como "não achado": deixa os itens para a próxima rodada.
        if len(falta) >= 10 and achou < len(falta) * 0.2:
            self.indisponivel = 'OLT Cloud não respondeu direito (só %d de %d contratos achados)' % (achou, len(falta))
            log.warning(self.indisponivel + ' — esses reparos ficam para a próxima rodada.')
            for c in falta:
                if not self.cache.get(c):
                    self.cache.pop(c, None)
        return self.cache

    def _guardar(self, grupo, linhas):
        for x in linhas or []:
            login = re.sub(r'\D', '', x.get('Login', ''))
            if login not in grupo:
                desc = set(re.findall(r'\d{5,}', x.get('Descrição', '') + ' ' + x.get('Cliente', '')))
                login = next((c for c in grupo if c in desc), '')
            if not login or any(a['sn'] == x.get('SN ONU', '') for a in self.cache.get(login, [])):
                continue
            self.cache.setdefault(login, []).append({'sn': x.get('SN ONU', ''), 'sn_ativa': serial_ativa(x.get('SN ONU', '')),
                                                     'modelo': x.get('Modelo de Hardware', ''), 'cto': x.get('CTO : Porta', ''),
                                                     'status': x.get('_status', ''), 'rx_onu': x.get('RX ONU', ''),
                                                     'alteracao': x.get('Alteração Status', '')})

    def _filtrar(self, campo, valor, grupo):
        """30/11: primeiro pelo formulário (sem digitar na tela); se não der, cai no jeito antigo (digitando)."""
        d = self.drv
        try:
            d.switch_to.window(self.aba)
            if not self._logado():
                d.get(self.url)
                time.sleep(2)
                if not self._logado():
                    self.entrar()
            d.set_script_timeout(90)
            r = d.execute_async_script(JS_FETCH, campo, valor)
            if r and r.get('linhas') is not None:
                return r['linhas']
            log.info('OLT Cloud: pesquisa pelo formulário não deu (%s) — tentando pela tela.', (r or {}).get('erro'))
        except Exception as e:
            log.info('OLT Cloud: pesquisa pelo formulário falhou (%s) — tentando pela tela.', str(e)[:80])
        return self._filtrar_tela(campo, valor, grupo)

    def _filtrar_tela(self, campo, valor, grupo):
        """Preenche UM filtro da tela (limpando os outros), dá Enter e devolve as linhas da tabela.
        30/11: limpar um filtro faz a tela redesenhar os campos (stale element) — agora limpa tudo por JS,
        espera a tabela assentar e procura o campo de novo a cada tentativa."""
        from selenium.webdriver.common.keys import Keys
        d = self.drv
        ultimo = None
        for _tentativa in range(3):
            try:
                d.switch_to.window(self.aba)
                if not self._logado():
                    d.get(self.url)
                    time.sleep(2)
                    if not self._logado():
                        self.entrar()
                sujo = d.execute_script("""
                    var n = 0, alvo = arguments[0];
                    document.querySelectorAll('#table-wrapper input[name], input[name=cliente_login], input[name=alias], input[name=cto_nome_porta], input[name=sn_onu]').forEach(function (e) {
                        if (e.name !== alvo && e.type !== 'hidden' && e.value) { e.value = ''; e.dispatchEvent(new Event('input', {bubbles: true})); e.dispatchEvent(new Event('change', {bubbles: true})); n++; }
                    });
                    return n;""", campo)
                if sujo:
                    time.sleep(2)
                caixas = [e for e in d.find_elements('css selector', 'input[name="%s"]' % campo) if e.is_displayed()]
                if not caixas:
                    log.warning('OLT Cloud: não achei o filtro "%s" na tela.', campo)
                    return []
                caixa = caixas[0]
                caixa.click()
                caixa.send_keys(Keys.CONTROL, 'a')
                caixa.send_keys(Keys.DELETE)
                caixa.send_keys(valor)
                caixa.send_keys(Keys.RETURN)
                fim = time.time() + 30
                r = None
                while time.time() < fim:
                    time.sleep(1.5)
                    try:
                        r = d.execute_script(JS_LER)
                    except Exception:
                        r = None
                    if r and not r.get('sem_tabela') and self._logado():
                        txt = ' '.join(x.get('Login', '') + ' ' + x.get('Descrição', '') for x in r.get('linhas', []))
                        if any(c in txt for c in grupo) or time.time() > fim - 20:
                            break
                try:   # deixa o campo limpo para a próxima pesquisa (sem Enter)
                    d.execute_script("var e=document.querySelector('input[name=\"'+arguments[0]+'\"]'); if(e){e.value='';}", campo)
                except Exception:
                    pass
                return (r or {}).get('linhas', [])
            except Exception as e:
                ultimo = e
                time.sleep(2)
        log.warning('OLT Cloud: erro pesquisando %s=%s: %s', campo, valor[:40], str(ultimo)[:120])
        return []

    def ont_do_cliente(self, contrato):
        """-> (serial para o Ativa | None, motivo se None, info)"""
        c = str(contrato or '').strip()
        if self.indisponivel:
            return None, self.indisponivel + ' — rodar de novo com a VPN ligada', {}
        achados = self.buscar([c]).get(c, [])
        if not achados:
            return None, 'Contrato %s não achado no OLT Cloud' % c, {}
        if len(achados) > 1:
            return None, 'Contrato %s tem %d ONUs no OLT Cloud (%s) — ver qual é' % (c, len(achados), ', '.join(a['sn'] for a in achados)), {}
        a = achados[0]
        if any(m in a['modelo'].upper().replace(' ', '') for m in MODELOS_PULAR):
            return None, 'ONT Zyxel PX3321-T1: Zyxel é sempre pulado pelo Atlas (fazer à mão)', a
        if re.search(r'LOSS|inativ|sem energia|offline', a['status'] or '', re.I):
            return None, 'ONU do contrato %s não está online no OLT Cloud (%s)' % (c, a['status'].strip()[:40]), a
        if not re.fullmatch(r'[A-Z0-9]{8,24}', a['sn_ativa']):
            return None, 'Serial "%s" do OLT Cloud com formato estranho' % a['sn'], a
        return a['sn_ativa'], '', a
