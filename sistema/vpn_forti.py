# -*- coding: utf-8 -*-
"""15/12 (Luiz): o Atlas liga a VPN sozinho para o OLT Cloud.

O FortiClient VPN do PC já tem a "VPN Ligga" cadastrada: basta abrir o programa e clicar em "Conectar".
O Atlas abre o FortiClient, acha o botão Conectar (pela acessibilidade do Windows, com o pywinauto) e clica.
Se não achar o botão, clica no lugar dele na janela. Confere a VPN tentando chegar no OLT Cloud.
Se nada der certo, o Atlas volta a pedir para você conectar, como antes.
"""
import logging
import os
import socket
import subprocess
import time

log = logging.getLogger('orquestrador')

FORTI = [r'C:\Program Files\Fortinet\FortiClient\FortiClient.exe',
         r'C:\Program Files (x86)\Fortinet\FortiClient\FortiClient.exe']
HOST_TESTE = 'volt.liggatelecom.com.br'


def vpn_ok(host=HOST_TESTE, timeout=3):
    """A VPN está ligada se o endereço do OLT Cloud resolve e responde na porta 443."""
    try:
        ip = socket.gethostbyname(host)
        with socket.create_connection((ip, 443), timeout=timeout):
            return True
    except Exception:
        return False


def _abrir_forticlient():
    for p in FORTI:
        if os.path.isfile(p):
            try:
                subprocess.Popen([p], close_fds=True)
                return True
            except Exception:
                try:
                    os.startfile(p)
                    return True
                except Exception:
                    pass
    return False


def _clicar_conectar(espera=40):
    """Acha a janela do FortiClient e clica em Conectar. True se clicou."""
    try:
        from pywinauto import Desktop
    except Exception:
        # 15/12: instala sozinho na 1ª vez (pip do mesmo Python do Atlas)
        try:
            import sys
            py = sys.executable.replace('pythonw.exe', 'python.exe')
            log.info('VPN: instalando o pywinauto (só na 1ª vez)…')
            subprocess.run([py, '-m', 'pip', 'install', '--quiet', 'pywinauto'], timeout=300,
                           creationflags=0x08000000 if os.name == 'nt' else 0)
            from pywinauto import Desktop
        except Exception as e:
            log.warning('VPN: falta o pywinauto e não consegui instalar (%s) — não consigo clicar no Conectar.', str(e)[:80])
            return False
    fim = time.time() + espera
    while time.time() < fim:
        try:
            wins = [w for w in Desktop(backend='uia').windows() if 'forticlient' in (w.window_text() or '').lower()]
        except Exception:
            wins = []
        for w in wins:
            try:
                if w.is_minimized():
                    w.restore()
                w.set_focus()
            except Exception:
                pass
            # já conectado?
            try:
                for b in w.descendants(control_type='Button'):
                    t = (b.window_text() or '').strip().lower()
                    if t in ('desconectar', 'disconnect'):
                        return True
                for b in w.descendants(control_type='Button'):
                    t = (b.window_text() or '').strip().lower()
                    if t in ('conectar', 'connect'):
                        try:
                            b.invoke()
                        except Exception:
                            b.click_input()
                        log.info('VPN: cliquei em Conectar no FortiClient.')
                        return True
            except Exception:
                pass
            # não achou pela acessibilidade: clica onde o botão fica (meio da janela, ~2/3 da altura)
            try:
                r = w.rectangle()
                if r.width() > 400 and r.height() > 400:
                    w.click_input(coords=(int(r.width() * 0.49), int(r.height() * 0.675)))
                    log.info('VPN: cliquei no lugar do botão Conectar (não achei o botão pelo nome).')
                    return True
            except Exception:
                pass
        time.sleep(2)
    return False


def ligar(espera_conexao=60):
    """Liga a VPN. True se ficou ligada."""
    if vpn_ok():
        return True
    log.info('VPN desligada: abrindo o FortiClient e clicando em Conectar…')
    if not _abrir_forticlient():
        log.warning('VPN: não achei o FortiClient instalado.')
        return False
    time.sleep(4)
    if not _clicar_conectar():
        return False
    fim = time.time() + espera_conexao
    while time.time() < fim:
        if vpn_ok():
            log.info('VPN: conectada.')
            return True
        time.sleep(3)
    log.warning('VPN: cliquei em Conectar, mas em %d s ela não ligou.', espera_conexao)
    return False
