# -*- coding: utf-8 -*-
"""
Leitor de boletins do Ativa para o CRM — feito pelo Orquestrador CIP (não depende do script_ativa_new da CIP).

O que ele faz:
  1. Dentro da aba do Ativa (já logada), lê a lista de BMs ABERTOS e de BMs FECHADOS de cada polo.
     - Abertos: todos.
     - Fechados: só os do mês atual e do mês anterior.
  2. Para os BMs do mês atual e do anterior, soma o valor pelo CSV de itens (tudo menos Rejeitado).
     Linhas de aviso do servidor ("Notice", "Warning") que às vezes vêm no CSV são descartadas antes da conta.
     Se mesmo assim o número de linhas não bater com o total de itens, o valor NÃO é usado (fica null).
  3. Monta o JSON no formato que o CRM importa (formato 1), salva em arquivo e importa no CRM
     (tela /boletins/ativa/importar, com a sessão do CRM que estiver no Chrome).

Não grava nada no Ativa: só lê.
"""
import os
import json
import time
import datetime as dt

POLOS_PADRAO = ['CEL', 'CTA', 'LNA', 'MAT', 'MGA']

JS_LEITOR = r"""
(function () {
  'use strict';
  var limpar = function (s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); };
  var semAcento = function (s) { var t = String(s == null ? '' : s); return t.normalize ? t.normalize('NFD').replace(/[̀-ͯ]/g, '') : t; };
  var pausa = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
  var arred = function (n) { return Math.round(n * 100) / 100; };
  var numBR = function (s) { var t = limpar(s); if (!/^(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$/.test(t)) return null; var n = parseFloat(t.replace(/\./g, '').replace(',', '.')); return isFinite(n) ? n : null; };
  var parseItens = function (t) { var o = {}; t = limpar(t); if (!t || /boletim vazio/i.test(t)) return o; var re = /([^:]+?):\s*(\d+)/g, m;
    while ((m = re.exec(t)) !== null) { var k = limpar(m[1]); if (k) o[k] = (o[k] || 0) + parseInt(m[2], 10); } return o; };
  var somar = function (o) { var n = 0; for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) n += o[k]; return n; };
  var chaveMes = function (ma) { var m = /^(\d{2})\/(\d{4})$/.exec(ma || ''); return m ? parseInt(m[2], 10) * 100 + parseInt(m[1], 10) : 0; };

  function decodificar(buf, ct) {
    var m = /charset=([\w-]+)/i.exec(ct || ''), nomes = [m ? m[1].toLowerCase() : 'utf-8', 'utf-8'];
    for (var i = 0; i < nomes.length; i++) { try { return new TextDecoder(nomes[i], {fatal: true}).decode(buf); } catch (e) { /* próximo */ } }
    return new TextDecoder('windows-1252').decode(buf);
  }
  async function baixar(url) {
    var r = await fetch(url, {credentials: 'same-origin', cache: 'no-store', redirect: 'follow'});
    if (!r.ok) throw new Error('HTTP ' + r.status);
    if (r.redirected && /index\.php|erro=/i.test(r.url)) throw new Error('sessao');
    return decodificar(await r.arrayBuffer(), r.headers.get('content-type'));
  }

  /* Tabela de boletins (aberta ou fechada). Acha o cabeçalho pelo "#" e "Itens" e pega as colunas pelo nome. */
  function lerLista(html) {
    var doc = new DOMParser().parseFromString(String(html).replace(/<br\s*\/?>/gi, ' '), 'text/html');
    var trs = doc.querySelectorAll('tr');
    for (var i = 0; i < trs.length; i++) {
      var cab = Array.from(trs[i].children).map(function (x) { return limpar(x.textContent); });
      if (cab[0] !== '#' || cab.indexOf('Itens') < 0) continue;
      var col = function (nomes, reserva) { for (var a = 0; a < nomes.length; a++) { var p = cab.indexOf(nomes[a]); if (p >= 0) return p; } return reserva; };
      var c = {contrato: col(['Contrato'], 1), lote: col(['Lote'], 2), contratada: col(['Contratada'], 3), tipo: col(['Tipo', 'Tipo de Boletim'], 5),
               mes: col(['Mês/Ano', 'Mes/Ano', 'Mês', 'Referência'], 6), desc: col(['Descrição', 'Descricao'], 7), itens: col(['Itens'], 8)};
      var out = [];
      for (var j = i + 1; j < trs.length; j++) {
        var v = Array.from(trs[j].children).map(function (x) { return limpar(x.textContent); });
        if (!/^\d+$/.test(v[0] || '') || v.length <= c.itens) continue;
        var itens = parseItens(v[c.itens]);
        out.push({numero: parseInt(v[0], 10), contrato: v[c.contrato] || '', lote: v[c.lote] || '', contratada: v[c.contratada] || '', tipo: v[c.tipo] || '',
                  mes_ano: v[c.mes] || '', descricao: v[c.desc] || '', itens: itens, itens_total: somar(itens), valor_total: null, valor_unit: null, valor_ok: false});
      }
      return out;
    }
    return null;
  }

  /* CSV da Ativa: ';' como separador; a aspa só abre campo no começo dele. */
  function parseCsv(txt) {
    var L = [], row = [], cur = '', q = false, ini = true;
    for (var i = 0; i < txt.length; i++) { var ch = txt[i];
      if (q) { if (ch === '"') { if (txt[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; }
      if (ch === '"' && ini) { q = true; ini = false; continue; }
      if (ch === ';') { row.push(cur); cur = ''; ini = true; continue; }
      if (ch === '\r') continue;
      if (ch === '\n') { row.push(cur); L.push(row); row = []; cur = ''; ini = true; continue; }
      cur += ch; ini = false; }
    if (cur !== '' || row.length) { row.push(cur); L.push(row); }
    return L;
  }
  /* Tira os avisos do PHP ("<br /><b>Notice</b>: ... <br />") que o servidor às vezes mistura no CSV. */
  function tirarAvisosPhp(txt) {
    var antes = txt.length;
    txt = txt.replace(/<br\s*\/?>\s*<b>\s*(Notice|Warning|Deprecated|Strict Standards)\s*<\/b>\s*:[\s\S]*?<br\s*\/?>/gi, '');
    txt = txt.replace(/(^|\n)[ \t]*(PHP )?(Notice|Warning|Deprecated):[^\n]*(?=\n|$)/g, '$1');
    txt = txt.replace(/(^|\n)[ \t]*<br\s*\/?>[ \t]*(?=\n|$)/gi, '$1');
    return {txt: txt, mexeu: txt.length !== antes};
  }
  function valorCsv(txt, esperados) {
    var t = tirarAvisosPhp(txt), L = parseCsv(t.txt), h = -1;
    for (var i = 0; i < L.length; i++) { var l = L[i]; if (l.length >= 3 && limpar(l[0]).toLowerCase() === 'atividade' && limpar(l[l.length - 1]).toLowerCase() === 'valor') { h = i; break; } }
    if (h < 0) return {ok: false, motivo: 'CSV sem cabeçalho'};
    var n = L[h].length, iS = L[h].map(function (x) { return limpar(x).toLowerCase(); }).indexOf('status'); if (iS < 0) iS = 3;
    var reg = 0, ruins = 0, semValor = 0, soma = 0, conta = 0, uni = null, unif = true;
    for (var j = h + 1; j < L.length; j++) { var r = L[j];
      if (r.length === 1 && !limpar(r[0])) continue;
      if (r.length !== n) { ruins++; continue; }
      reg++;
      if (semAcento(r[iS]).toLowerCase().trim() === 'rejeitado') continue;
      var v = numBR(r[n - 1]); if (v === null) { semValor++; continue; }
      soma += v; conta++; if (uni === null) uni = v; else if (Math.abs(uni - v) > 0.004) unif = false; }
    if (reg !== esperados || ruins || semValor) return {ok: false, motivo: 'linhas do CSV: ' + reg + ' de ' + esperados + (ruins ? ', ' + ruins + ' quebradas' : '') + (semValor ? ', ' + semValor + ' sem valor' : '')};
    return {ok: true, valor_total: arred(soma), valor_unit: (unif && conta) ? arred(uni) : null, limpou: t.mexeu};
  }

  window.OrqLeitor = {
    estado: null,
    /* 23/11: passos curtos, chamados um a um pelo Python — se a página do Ativa recarregar no meio, só o passo é repetido */
    lerPolo: async function (polo, integrador, meses) {
      var ints = [].concat(integrador), info = {polo: polo, ok: false, boletins: 0, motivo: ''}, abertos = [], fechados = [], avisos = [], caiu = false;
      for (var k = 0; k < ints.length; k++) {
        try {
          var ab = lerLista(await baixar('/contratos/boletim_escolher_contrato.php?polo=' + encodeURIComponent(polo) + '&integrador=' + encodeURIComponent(ints[k]) + '&contrato=%25'));
          if (ab === null) { if (!info.ok) info.motivo = 'layout'; }
          else { info.ok = true; info.motivo = ''; abertos = abertos.concat(ab); }
        } catch (e) { if (!info.ok) info.motivo = String((e && e.message) || e).slice(0, 60); if (String(e && e.message) === 'sessao') caiu = true; }
      }
      if (info.ok) {
        for (var k2 = 0; k2 < ints.length; k2++) try {
          var fe = lerLista(await baixar('/contratos/boletins_fechados.php?polo=' + encodeURIComponent(polo) + '&integrador=' + encodeURIComponent(ints[k2]) + '&contrato='));
          (fe || []).forEach(function (b) { if (meses.indexOf(chaveMes(b.mes_ano)) >= 0) fechados.push(b); });
          if (fe === null) avisos.push('Polo ' + polo + ': não consegui ler a lista de BMs fechados.');
        } catch (e3) { avisos.push('Polo ' + polo + ': não consegui ler os BMs fechados (' + String((e3 && e3.message) || e3).slice(0, 40) + ').');
                       if (String(e3 && e3.message) === 'sessao') caiu = true; }
      }
      return {info: info, abertos: abertos, fechados: fechados, avisos: avisos, caiu: caiu};
    },
    valorBM: async function (numero, total) {
      try {
        return valorCsv(await baixar('/contratos/boletim_itens.csv.php?num_boletim=' + numero + '&filtro=TD&ordem=padrao&erros=0&completo&tipo=TD'), total);
      } catch (e) { var m = String((e && e.message) || e); return {ok: false, motivo: m.slice(0, 40), caiu: m === 'sessao'}; }
    },
    _t: {valorCsv: valorCsv, tirarAvisosPhp: tirarAvisosPhp, parseItens: parseItens},
    ler: async function (polos, integrador, meses) {
      var ints = [].concat(integrador);
      var est = {texto: 'Começando…', feito: 0, total: polos.length * 2}; this.estado = est;
      var boletins = [], infoPolos = [], avisos = [], vistos = {}, fechados = [], caiu = false;
      for (var p = 0; p < polos.length; p++) {
        var polo = polos[p];
        est.texto = 'Lendo os BMs abertos de ' + polo + '…';
        var info = {polo: polo, ok: false, boletins: 0, motivo: ''};
        for (var k = 0; k < ints.length; k++) {
          try {
            var abertos = lerLista(await baixar('/contratos/boletim_escolher_contrato.php?polo=' + encodeURIComponent(polo) + '&integrador=' + encodeURIComponent(ints[k]) + '&contrato=%25'));
            if (abertos === null) { if (!info.ok) info.motivo = 'layout'; }
            else {
              info.ok = true; info.motivo = '';
              abertos.forEach(function (b) { if (!vistos[b.numero]) { vistos[b.numero] = 1; boletins.push(b); info.boletins++; } });
            }
          } catch (e) { if (!info.ok) info.motivo = String((e && e.message) || e).slice(0, 60); if (String(e && e.message) === 'sessao') caiu = true; }
        }
        est.feito++;
        if (info.ok) {
          est.texto = 'Lendo os BMs fechados de ' + polo + '…';
          for (var k2 = 0; k2 < ints.length; k2++) try {
            var fe = lerLista(await baixar('/contratos/boletins_fechados.php?polo=' + encodeURIComponent(polo) + '&integrador=' + encodeURIComponent(ints[k2]) + '&contrato='));
            (fe || []).forEach(function (b) {
              if (vistos[b.numero] || meses.indexOf(chaveMes(b.mes_ano)) < 0) return;
              vistos[b.numero] = 1; boletins.push(b); info.boletins++; fechados.push(b.numero);
            });
            if (fe === null) avisos.push('Polo ' + polo + ': não consegui ler a lista de BMs fechados.');
          } catch (e3) { avisos.push('Polo ' + polo + ': não consegui ler os BMs fechados (' + String((e3 && e3.message) || e3).slice(0, 40) + ').'); }
        }
        est.feito++;
        infoPolos.push(info);
        await pausa(150);
      }
      if (!infoPolos.some(function (x) { return x.ok; }))
        throw new Error(caiu ? 'A sessão do Ativa expirou. Entre de novo no Ativa e rode outra vez.' : 'Nenhum polo foi lido. Confira se o Ativa está logado.');
      var alvo = boletins.filter(function (b) { return meses.indexOf(chaveMes(b.mes_ano)) >= 0; });
      est.total = est.feito + alvo.length;
      for (var q = 0; q < alvo.length; q++) {
        var b = alvo[q];
        est.feito++;
        if (b.itens_total === 0) { b.valor_total = 0; b.valor_unit = null; b.valor_ok = true; continue; }
        est.texto = 'Somando o valor do BM ' + b.numero + ' (' + b.lote + ')…';
        try {
          var r = valorCsv(await baixar('/contratos/boletim_itens.csv.php?num_boletim=' + b.numero + '&filtro=TD&ordem=padrao&erros=0&completo&tipo=TD'), b.itens_total);
          if (r.ok) { b.valor_total = r.valor_total; b.valor_unit = r.valor_unit; b.valor_ok = true;
            if (r.limpou) avisos.push('Boletim ' + b.numero + ': o CSV veio com avisos do servidor (Notice), descartados; as linhas conferem.'); }
          else avisos.push('Boletim ' + b.numero + ': valor não usado (' + r.motivo + ').');
        } catch (e2) { avisos.push('Boletim ' + b.numero + ': não consegui ler o valor (' + String((e2 && e2.message) || e2).slice(0, 40) + ').'); }
        await pausa(120);
      }
      if (fechados.length) avisos.push('Incluídos ' + fechados.length + ' BMs FECHADOS do mês atual/anterior: ' + fechados.join(', '));
      est.texto = 'Leitura concluída.';
      return {formato: 1, leitor: 'robo', versao_leitor: '1.0', lido_em: new Date().toISOString(), polos: infoPolos, boletins: boletins, avisos: avisos};
    }
  };
})();
"""


MES_ANTERIOR_ATE_DIA = 0


def meses_alvo(hoje=None):
    """O mês atual e o anterior, como AAAAMM (os mesmos em que o valor é somado e os fechados entram)."""
    hoje = hoje or dt.date.today()
    # 26/11 (Luiz): só o mês atual vai para o CRM. O anterior só entra nos primeiros dias do mês, se o config pedir
    # ("crm_mes_anterior_ate_dia": N) — senão vinham os BMs fechados do mês passado junto.
    if hoje.day <= (MES_ANTERIOR_ATE_DIA or 0):
        ant = hoje.replace(day=1) - dt.timedelta(days=1)
        return [hoje.year * 100 + hoje.month, ant.year * 100 + ant.month]
    return [hoje.year * 100 + hoje.month]


class _PaginaMudou(Exception):
    pass


_CHAMAR = ('var cb = arguments[arguments.length - 1], f = window.OrqLeitor && window.OrqLeitor[arguments[0]];'
           'if (!f) { cb({__sumiu: true}); return; }'
           'f.apply(window.OrqLeitor, Array.prototype.slice.call(arguments, 1, arguments.length - 1))'
           '.then(cb, function (e) { cb({__erro: String((e && e.message) || e)}); });')


def _passo(drv, nome, args, reabrir, log=None, tentativas=4):
    """Roda um passo do leitor. Se a página do Ativa recarregou (ou a sessão caiu), reabre o Ativa e repete só esse passo."""
    ultimo = ''
    for t in range(1, tentativas + 1):
        try:
            if not drv.execute_script('return !!(window.OrqLeitor && window.OrqLeitor.lerPolo);'):
                drv.execute_script(JS_LEITOR)
            r = drv.execute_async_script(_CHAMAR, nome, *args)
            if isinstance(r, dict) and r.get('__sumiu'):
                raise _PaginaMudou('o leitor sumiu da página')
            if isinstance(r, dict) and r.get('__erro'):
                raise _PaginaMudou(r['__erro'])
            if isinstance(r, dict) and r.get('caiu') and t < tentativas:
                raise _PaginaMudou('sessão do Ativa caiu')
            return r
        except Exception as e:
            try:
                url = drv.current_url
            except Exception:
                url = '?'
            ultimo = '%s (página: %s)' % (str(e).split('\n')[0][:120], url[:120])
            if log:
                log('Leitura: a página do Ativa mudou no passo "%s" (%s) — tentativa %d de %d.' % (nome, ultimo, t, tentativas))
            if t == tentativas:
                break
            if reabrir:
                reabrir()
            time.sleep(1.5)
    raise RuntimeError('O Ativa ficou recarregando a página na leitura e eu desisti (%s). Entre de novo no Ativa e rode outra vez.' % ultimo)


def ler(drv, polos=None, integrador=('BDX-ELEVIE',), progresso=None, checar=None, limite_s=900, reabrir=None, log=None):
    """Lê os BMs no Ativa (a aba atual tem que ser a do Ativa, logada) e devolve o dicionário da leitura.
    23/11: em vez de um script só de vários minutos (que morria quando a página do Ativa recarregava), roda um passo por vez:
    um polo, depois um BM. Se a página mudar, chama reabrir() e repete só aquele passo."""
    polos = polos or POLOS_PADRAO
    ints = list(integrador) if not isinstance(integrador, str) else [integrador]
    meses = meses_alvo()
    try:
        drv.set_script_timeout(180)
    except Exception:
        pass
    inicio = time.time()
    boletins, info_polos, avisos, vistos, fechados = [], [], [], set(), []
    caiu = False

    def prog(txt, feito, total):
        if checar:
            checar()
        if time.time() - inicio > limite_s:
            raise RuntimeError('A leitura passou de %d minutos e foi interrompida.' % (limite_s // 60))
        if progresso:
            progresso('%s (%s/%s)' % (txt, feito, total))

    for n, polo in enumerate(polos, 1):
        prog('Lendo os BMs de %s…' % polo, n, len(polos))
        r = _passo(drv, 'lerPolo', [polo, ints, meses], reabrir, log)
        info = r['info']
        caiu = caiu or bool(r.get('caiu'))
        for b in r.get('abertos', []):
            if b['numero'] not in vistos:
                vistos.add(b['numero'])
                boletins.append(b)
                info['boletins'] += 1
        for b in r.get('fechados', []):
            if b['numero'] not in vistos:
                vistos.add(b['numero'])
                boletins.append(b)
                info['boletins'] += 1
                fechados.append(b['numero'])
        avisos.extend(r.get('avisos', []))
        info_polos.append(info)
    if not any(x['ok'] for x in info_polos):
        raise RuntimeError('A sessão do Ativa expirou. Entre de novo no Ativa e rode outra vez.' if caiu
                           else 'Nenhum polo foi lido. Confira se o Ativa está logado.')

    def chave(ma):
        try:
            mm, aa = (ma or '').split('/')
            return int(aa) * 100 + int(mm)
        except ValueError:
            return 0
    alvo = [b for b in boletins if chave(b.get('mes_ano')) in meses]
    for q, b in enumerate(alvo, 1):
        if not b.get('itens_total'):
            b.update({'valor_total': 0, 'valor_unit': None, 'valor_ok': True})
            continue
        prog('Somando o valor do BM %s (%s)…' % (b['numero'], b.get('lote')), q, len(alvo))
        r = _passo(drv, 'valorBM', [b['numero'], b['itens_total']], reabrir, log)
        if r.get('ok'):
            b.update({'valor_total': r['valor_total'], 'valor_unit': r['valor_unit'], 'valor_ok': True})
            if r.get('limpou'):
                avisos.append('Boletim %s: o CSV veio com avisos do servidor (Notice), descartados; as linhas conferem.' % b['numero'])
        else:
            avisos.append('Boletim %s: valor não usado (%s).' % (b['numero'], r.get('motivo')))
        time.sleep(0.1)
    if fechados:
        # 26/11: o CRM recusa aviso comprido ("O campo aviso está maior do que o permitido") — lista em pedaços curtos
        avisos.append('Incluídos %d BMs FECHADOS do mês.' % len(fechados))
        for i in range(0, len(fechados), 10):
            avisos.append('BMs fechados incluídos: %s' % ', '.join(map(str, fechados[i:i + 10])))
    avisos = [a if len(a) <= 150 else a[:147] + '...' for a in avisos]
    return {'formato': 1, 'leitor': 'robo', 'versao_leitor': '1.1', 'lido_em': dt.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%S.000Z'),
            'polos': info_polos, 'boletins': boletins, 'avisos': avisos}


def resumo_por_polo(leitura):
    """{polo: {itens, aprovados, enviados, pct_aprovado, pct_enviado}} só com os BMs do mês atual e do anterior."""
    alvo = meses_alvo()
    out = {}
    for b in leitura.get('boletins', []):
        try:
            mm, aa = b.get('mes_ano', '').split('/')
            if int(aa) * 100 + int(mm) not in alvo:
                continue
        except ValueError:
            continue
        p = out.setdefault(b.get('lote'), {'itens': 0, 'aprovados': 0, 'pendentes': 0})
        it = b.get('itens', {})
        p['itens'] += b.get('itens_total', 0)
        p['aprovados'] += it.get('Aprovado', 0) + it.get('Aprovação Condicional', 0)
        p['pendentes'] += it.get('Rejeitado', 0) + it.get('Em Preenchimento', 0)
    for p in out.values():
        t = p['itens'] or 1
        p['pct_aprovado'] = round(100.0 * p['aprovados'] / t, 1)
        p['pct_enviado'] = round(100.0 * (p['itens'] - p['pendentes']) / t, 1)
    return out


def salvar(leitura, pasta):
    os.makedirs(pasta, exist_ok=True)
    arq = os.path.join(pasta, 'leitura_ativa_%s.json' % dt.datetime.now().strftime('%Y%m%d_%H%M%S'))
    with open(arq, 'w', encoding='utf-8') as f:
        json.dump(leitura, f, ensure_ascii=False)
    return arq


def importar_crm(drv, crm, texto, pedir_login=None, checar=None):
    """Abre <crm>/boletins/ativa/importar numa aba nova, cola a leitura e envia. Devolve o aviso do CRM (texto) ou None.
    Se a tela de importar não abrir (CRM sem login), chama pedir_login(mensagem) e tenta de novo (até 3 vezes)."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    url = crm.rstrip('/') + '/boletins/ativa/importar'
    drv.switch_to.new_window('tab')
    for tentativa in range(1, 4):
        drv.get(url)
        time.sleep(1)
        if drv.find_elements(By.ID, 'form-importar'):
            break
        if not pedir_login:
            return None
        pedir_login('O CRM não abriu a tela de importar. Entre no CRM (supervisor, administrador ou master) na aba que abriu (tentativa %d de 3).' % tentativa)
    else:
        return None
    drv.execute_script("window.__velho = 1; document.getElementById('leitura').value = arguments[0];"
                       "document.getElementById('form-importar').requestSubmit();", texto)

    def nova(d):
        try:
            return d.execute_script("return window.__velho === undefined && document.readyState === 'complete';")
        except Exception:
            return False
    try:
        WebDriverWait(drv, 60).until(nova)
    except Exception:
        return None
    for _ in range(20):
        if checar:
            checar()
        msgs = [e.text.strip() for e in drv.find_elements(By.CSS_SELECTOR, '.alert') if e.text.strip()]
        if msgs:
            return ' | '.join(msgs)
        time.sleep(0.5)
    return None
