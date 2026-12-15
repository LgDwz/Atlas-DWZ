# -*- coding: utf-8 -*-
"""15/12 (Luiz): logins automáticos pelo Bitwarden (programa de linha de comando "bw").

- O Bitwarden NÃO é obrigatório: sem ele (ou com a opção desligada) o Atlas pede os logins como sempre.
- A senha mestra é pedida numa janelinha a cada rodada e NUNCA é gravada: vai para o "bw unlock" por variável de
  ambiente e o que fica na memória é só a chave da sessão, que morre no "bw lock" do fim da rodada.
- Cada sistema é um item do cofre com o nome "Atlas - <sistema>" (usuário, senha, e o código 2FA se tiver).
- Preparação, uma vez por PC (o Luiz faz no PowerShell): bw login   (e-mail, senha mestra e o código que chega no e-mail)
"""
import json
import logging
import os
import shutil
import subprocess
import threading

log = logging.getLogger('orquestrador')

ITENS = {   # sistema do Atlas -> nome do item no cofre
    'WFM': 'Atlas - WFM',
    'Ativa': 'Atlas - Ativa',
    'COB': 'Atlas - COB',
    'OLT Cloud': 'Atlas - OLT Cloud',
    'CIP Platform': 'Atlas - CIP Platform',
    'CRM': 'Atlas - CRM',
}

# o Atlas recarrega os módulos a cada etapa do "Fazer tudo": guarda o estado entre os recarregamentos
_lock = globals().get('_lock') or threading.Lock()
_sessao = globals().get('_sessao')         # chave da sessão do bw (só na memória)
_itens = globals().get('_itens') or {}     # cache dos itens da rodada
_motivo = globals().get('_motivo') or ''   # por que o cofre não está disponível


def _exe():
    for c in (shutil.which('bw'), shutil.which('bw.cmd'),
              os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Microsoft', 'WinGet', 'Links', 'bw.exe'),
              os.path.join(os.environ.get('APPDATA', ''), 'npm', 'bw.cmd'),
              r'C:\Program Files\Bitwarden CLI\bw.exe'):
        if c and os.path.isfile(c):
            return c
    return None


def instalado():
    return _exe() is not None


def _rodar(args, env_extra=None, timeout=90):
    exe = _exe()
    if not exe:
        raise RuntimeError('o programa do Bitwarden (bw) não está instalado')
    env = dict(os.environ)
    env['BW_NOINTERACTION'] = 'true'
    if _sessao:
        env['BW_SESSION'] = _sessao
    env.update(env_extra or {})
    flags = 0x08000000 if os.name == 'nt' else 0   # CREATE_NO_WINDOW
    r = subprocess.run([exe] + args, capture_output=True, text=True, encoding='utf-8', errors='replace',
                       env=env, timeout=timeout, creationflags=flags)
    if r.returncode != 0:
        raise RuntimeError((r.stderr or r.stdout or 'erro %d' % r.returncode).strip().split('\n')[0][:200])
    return r.stdout.strip()


def status():
    """'unauthenticated' (falta o bw login neste PC), 'locked' ou 'unlocked'."""
    try:
        return json.loads(_rodar(['status'], timeout=30)).get('status', '?')
    except Exception as e:
        return 'erro: %s' % e


def ativo():
    return _sessao is not None


def motivo():
    return _motivo


def desbloquear(senha_mestra):
    """Desbloqueia o cofre. A senha vai por variável de ambiente (não aparece na linha de comando) e é descartada."""
    global _sessao, _motivo
    with _lock:
        _itens.clear()
        if not senha_mestra:
            _motivo = 'senha mestra não informada'
            return False
        st = status()
        if st == 'unauthenticated':
            _motivo = 'este PC ainda não entrou na conta do Bitwarden (rode "bw login" uma vez no PowerShell)'
            return False
        try:
            _sessao = _rodar(['unlock', '--passwordenv', 'ATLAS_BW_SENHA', '--raw'], env_extra={'ATLAS_BW_SENHA': senha_mestra}) or None
        except Exception as e:
            _sessao = None
            _motivo = 'não desbloqueou (%s)' % str(e)[:120]
            return False
        try:
            _rodar(['sync'], timeout=60)
        except Exception as e:
            log.warning('Bitwarden: não sincronizou (%s) — uso o que já está no PC.', str(e)[:100])
        _motivo = ''
        return _sessao is not None


def item(sistema):
    """{'usuario','senha','tem_totp','id','uris'} do item 'Atlas - <sistema>', ou None."""
    nome = ITENS.get(sistema)
    if not nome or not ativo():
        return None
    with _lock:
        if nome in _itens:
            return _itens[nome]
        it = None
        try:
            lista = json.loads(_rodar(['list', 'items', '--search', nome]) or '[]')
            achados = [x for x in lista if (x.get('name') or '').strip().lower() == nome.lower() and x.get('login')]
            if len(achados) > 1:
                log.warning('Bitwarden: tem %d itens com o nome "%s" — uso o primeiro.', len(achados), nome)
            if achados:
                lg = achados[0]['login']
                it = {'id': achados[0]['id'], 'usuario': lg.get('username') or '', 'senha': lg.get('password') or '',
                      'tem_totp': bool(lg.get('totp')), 'uris': [u.get('uri') or '' for u in lg.get('uris') or []]}
            else:
                log.info('Bitwarden: não tem o item "%s" no cofre — esse login fica manual.', nome)
        except Exception as e:
            log.warning('Bitwarden: erro ao buscar "%s" (%s).', nome, str(e)[:100])
        _itens[nome] = it
        return it


def totp(it):
    """Código 2FA de agora (o cofre calcula), ou ''."""
    if not it or not it.get('tem_totp'):
        return ''
    try:
        return _rodar(['get', 'totp', it['id']], timeout=30)
    except Exception as e:
        log.warning('Bitwarden: não peguei o código 2FA (%s).', str(e)[:100])
        return ''


def trancar():
    global _sessao
    with _lock:
        _itens.clear()
        if _sessao:
            try:
                _rodar(['lock'], timeout=30)
            except Exception:
                pass
        _sessao = None
