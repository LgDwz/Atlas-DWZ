# -*- coding: utf-8 -*-
"""15/12 (Luiz): preenche sozinho as telas de login com o usuário/senha do Bitwarden (cofre_bitwarden).

Segurança:
- só preenche se a página aberta for de um endereço esperado para aquele sistema (lista abaixo + os endereços
  cadastrados no próprio item do cofre) — nunca digita senha num site estranho;
- tenta UMA vez por sistema por rodada: se a senha estiver errada, não fica insistindo (evita bloquear a conta);
- se não conseguir, devolve False e o Atlas pede o login manual, como antes.
"""
import logging
import re
import time
from urllib.parse import urlparse

import cofre_bitwarden as BW

log = logging.getLogger('orquestrador')

HOSTS = {   # endereços onde cada sistema pede login
    'WFM': ['etadirect.com', 'oraclecloud.com', 'oracle.com'],
    'Ativa': ['login.microsoftonline.com', 'login.live.com', 'msappproxy.net'],
    'COB': ['cob.liggatelecom.com.br'],
    'OLT Cloud': ['volt.liggatelecom.com.br'],
    'CIP Platform': ['ciptelecom.site'],
    'CRM': ['212.85.22.151'],
}

_tentados = set()


def nova_rodada():
    _tentados.clear()


def sistema_do_nome(nome):
    """Nome que o Atlas usa no esperar_login -> chave do cofre."""
    n = (nome or '').lower()
    if n.startswith('ativa'):
        return 'Ativa'
    if n.startswith('ofs') or 'wfm' in n:
        return 'WFM'
    if n.startswith('cob'):
        return 'COB'
    if n.startswith('olt'):
        return 'OLT Cloud'
    if 'cip platform' in n or 'inventário' in n:
        return 'CIP Platform'
    if n.startswith('crm'):
        return 'CRM'
    return None


def _host_ok(drv, sistema, it):
    try:
        h = (urlparse(drv.current_url).hostname or '').lower()
    except Exception:
        return False
    hosts = list(HOSTS.get(sistema, []))
    for u in it.get('uris') or []:
        try:
            hu = urlparse(u if '://' in u else 'https://' + u).hostname
            if hu:
                hosts.append(hu.lower())
        except Exception:
            pass
    return any(h == x or h.endswith('.' + x) for x in hosts)


JS_ESTADO = r"""
function vis(e){ if(!e) return false; var r=e.getBoundingClientRect(); var s=getComputedStyle(e);
  return r.width>0 && r.height>0 && s.visibility!='hidden' && s.display!='none' && !e.disabled && !e.readOnly; }
var ins=[].slice.call(document.querySelectorAll('input')).filter(vis);
var pw=ins.filter(function(e){return e.type=='password';});
var otp=ins.filter(function(e){var a=((e.name||'')+' '+(e.id||'')+' '+(e.autocomplete||'')+' '+(e.placeholder||'')).toLowerCase();
  return e.type!='password' && (/one-time-code|otc|otp|totp|token|c[oó]digo|code/.test(a));});
var us=ins.filter(function(e){var t=(e.type||'text').toLowerCase();
  return (t=='text'||t=='email'||t=='tel') && otp.indexOf(e)<0;});
var kmsi=document.querySelector('#KmsiCheckboxField, #KmsiDescription, [data-report-event="Signin_Submit"]');
var conta=document.querySelector('#tilesHolder [data-test-id], #tilesHolder .table[role=button]');
return {pw: pw.length, us: us.length, otp: otp.length, kmsi: !!kmsi, conta: !!conta,
        usVazio: us.length? !us[0].value : false};
"""


def _el(drv, css_js):
    return drv.execute_script(css_js)


def _preencher(drv, el, valor):
    try:
        el.clear()
    except Exception:
        pass
    try:
        el.send_keys(valor)
    except Exception:
        drv.execute_script("arguments[0].value=arguments[1];arguments[0].dispatchEvent(new Event('input',{bubbles:true}));"
                           "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));", el, valor)


def _enviar(drv, el):
    from selenium.webdriver.common.keys import Keys
    btn = drv.execute_script(r"""
var f=arguments[0].form||document;
var bs=[].slice.call(f.querySelectorAll('button,input[type=submit],input[type=button]')).filter(function(b){
  var r=b.getBoundingClientRect(); return r.width>0&&r.height>0&&!b.disabled;});
var bom=bs.filter(function(b){return /entrar|acessar|login|log in|sign in|next|pr[oó]xim|avan[cç]|continuar|enviar|verificar|submit|ok/i.test((b.innerText||b.value||b.id||'')+' '+(b.type||''));});
return (document.querySelector('#idSIButton9')) || bom[0] || null;""", el)
    try:
        if btn is not None:
            drv.execute_script('arguments[0].click();', btn)
        else:
            el.send_keys(Keys.ENTER)
    except Exception:
        try:
            el.send_keys(Keys.ENTER)
        except Exception:
            pass


def tentar(drv, nome, logado, segundos=90):
    """Tenta entrar sozinho. True = ficou logado."""
    sistema = sistema_do_nome(nome)
    if drv is None or not sistema or not BW.ativo():
        return False
    chave = (sistema, id(drv))
    if chave in _tentados:
        return False
    it = BW.item(sistema)
    if not it or not it.get('senha'):
        return False
    _tentados.add(chave)
    log.info('Bitwarden: entrando sozinho no %s…', sistema)
    fim = time.time() + segundos
    usei_senha = usei_otp = False
    passos = 0
    while time.time() < fim and passos < 12:
        try:
            if logado():
                log.info('Bitwarden: %s logado.', sistema)
                return True
        except Exception:
            pass
        try:
            if not _host_ok(drv, sistema, it):
                time.sleep(2)
                continue
            st = drv.execute_script(JS_ESTADO) or {}
            ins = lambda filtro: drv.execute_script(r"""
var ins=[].slice.call(document.querySelectorAll('input')).filter(function(e){var r=e.getBoundingClientRect();
  var s=getComputedStyle(e); return r.width>0&&r.height>0&&s.visibility!='hidden'&&!e.disabled&&!e.readOnly;});
return ins.filter(function(e){""" + filtro + "});")
            if st.get('kmsi'):                       # Microsoft: "Continuar conectado?" -> Sim
                b = drv.execute_script("return document.querySelector('#idSIButton9');")
                if b is not None:
                    drv.execute_script('arguments[0].click();', b)
                    passos += 1
                    time.sleep(3)
                    continue
            if st.get('conta'):                      # Microsoft: escolher a conta
                drv.execute_script("var t=document.querySelector('#tilesHolder [data-test-id], #tilesHolder .table[role=button]'); if(t) t.click();")
                passos += 1
                time.sleep(3)
                continue
            if st.get('pw'):
                if usei_senha:                       # a senha já foi e voltou a pedir: senha errada — não insiste
                    log.warning('Bitwarden: o %s pediu a senha de novo (senha do cofre errada?) — login manual.', sistema)
                    return False
                us = ins("var t=(e.type||'text').toLowerCase(); return (t=='text'||t=='email'||t=='tel') && !/otc|otp|token|code|c[oó]digo/i.test((e.name||'')+(e.id||''));")
                if us and it.get('usuario') and not us[0].get_attribute('value'):
                    _preencher(drv, us[0], it['usuario'])
                pw = ins("return e.type=='password';")[0]
                _preencher(drv, pw, it['senha'])
                _enviar(drv, pw)
                usei_senha = True
                passos += 1
                time.sleep(4)
                continue
            if st.get('otp'):
                if usei_otp or not it.get('tem_totp'):
                    log.info('Bitwarden: o %s pediu o código de 2 fatores — esse passo fica com você.', sistema)
                    return False
                cod = BW.totp(it)
                if not cod:
                    return False
                el = ins("var a=((e.name||'')+' '+(e.id||'')+' '+(e.autocomplete||'')+' '+(e.placeholder||'')).toLowerCase(); return e.type!='password' && /one-time-code|otc|otp|totp|token|c[oó]digo|code/.test(a);")[0]
                _preencher(drv, el, cod)
                _enviar(drv, el)
                usei_otp = True
                passos += 1
                time.sleep(4)
                continue
            if st.get('us') and st.get('usVazio') and it.get('usuario') and not usei_senha:
                us = ins("var t=(e.type||'text').toLowerCase(); return t=='text'||t=='email'||t=='tel';")
                _preencher(drv, us[0], it['usuario'])        # 1º passo da Microsoft: só o e-mail
                _enviar(drv, us[0])
                passos += 1
                time.sleep(3)
                continue
        except Exception as e:
            log.info('Bitwarden: %s — passo do login falhou (%s).', sistema, str(e).split('\n')[0][:100])
        time.sleep(2)
    try:
        return bool(logado())
    except Exception:
        return False
