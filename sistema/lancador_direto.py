# -*- coding: utf-8 -*-
"""Lançador direto no Ativa (sem a automação da CIP) para os tipos que antes ficavam "lançar à mão".

  • Ativação MESH          → BM "Ativação MESH"          · tipo de serviço REMINTCONV (43)
                              (a opção está quebrada no HTML do Ativa — "<ption" — por isso não dava para escolher na tela)
  • Ativação Corporativo   → BM "Ativação Corporativo"   · mesmo processo da ativação normal (FTTHTK, 13)
  • Remanejamento Interno  → BM "Remanejamento Interno"  · formulário próprio (RI): só o contrato, o resto o Ativa preenche

  • 24/11 — Ativação (GPON), Reparo e Remanejamento Externo, do MESMO jeito que a automação da CIP clica:
      abre "Adicionar Serviço" do BM, cola o valor (Reparo = GOS / ID Sistema Externo; os outros = contrato),
      segue cada "Continuar" com o que a tela já traz e clica em Salvar. Só entram se estiverem ligados no config
      ("lancar_direto_tipos_novos": ["ativação", "reparo", "remanejamento externo"]). Se der erro, o item volta para a CIP.

Faz o mesmo que a automação da CIP: cola o contrato, segue as telas e SALVA (fica Em Preenchimento, não submete).
Usa o Chrome que já está logado no Ativa (as chamadas rodam dentro da página, com o login da Microsoft).
"""
import time
import unicodedata

# tipo (como o orquestrador chama, em minúsculas) → (modo, texto procurado na Descrição Adicional do BM)
TIPOS_DIRETOS = {
    'ativação mesh': ('mesh', 'ativacao mesh'),
    'ativação corporativo': ('corp', 'ativacao corporativo'),
    'remanejamento interno': ('ri', 'remanejamento interno'),
    # 24/11: os tipos que hoje vão pela CIP (texto do BM igual ao config_polos.json da CIP)
    'ativação': ('geral', 'ativacao gpon'),
    'reparo': ('geral', 'manutencao gpon'),
    'remanejamento externo': ('geral', 'remanejamento externo'),
    # 24/11: cidades de contingência (ex.: Maringá) → BM "Contingência" do polo, um só para todos os tipos
    # BM de serviço OUTROS: Tipo 21, Cidade, Identificador (GOS completo ou contrato) e Observação
    #   "MARINGA - Reparo - SAMUEL SANTOS - 09/11/2026" (igual o Luiz lança à mão)
    'contingência': ('outros', 'contingencia'),
    # 14/12 (Luiz): RDM entra no BM de Manutenção GPON com o ID da atividade (o único item sem GOS) — só com "lancar_rdm": true
    'rdm': ('geral', 'manutencao gpon'),
}
TIPOS_NOVOS = ('ativação', 'reparo', 'remanejamento externo')


def _norm(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode()
    return ' '.join(s.lower().split())


def eh_direto(tipo, cfg):
    t = str(tipo or '').strip().lower()
    if t not in TIPOS_DIRETOS:
        return False
    if t == 'rdm' and not cfg.get('lancar_rdm', False):
        return False
    desligados = {x.lower() for x in (cfg.get('lancar_direto_desligado') or [])}
    if t in TIPOS_NOVOS and t not in {x.lower() for x in (cfg.get('lancar_direto_tipos_novos') or [])}:
        return False   # ainda pela CIP até ser ligado no config
    return cfg.get('lancar_direto', True) and t not in desligados


def eh_novo(tipo):
    return str(tipo or '').strip().lower() in TIPOS_NOVOS


JS_BMS = r"""
var lote = arguments[0], integ = arguments[1], done = arguments[arguments.length - 1];
(async function () {
  try {
    var t = await fetch('/contratos/boletim_escolher_contrato.php?polo=' + encodeURIComponent(lote) + '&integrador=' + encodeURIComponent(integ) + '&contrato=%25', {credentials: 'include'}).then(function (r) { return r.text(); });
    if (/login\.microsoftonline|Usuario_expirado/i.test(t.slice(0, 3000))) { done({erro: 'login'}); return; }
    var d = new DOMParser().parseFromString(t, 'text/html');
    var out = [];
    Array.from(d.querySelectorAll('tr')).forEach(function (tr) {
      var c = Array.from(tr.cells).map(function (x) { return x.textContent.trim().replace(/\s+/g, ' '); });
      var m = tr.innerHTML.match(/boletim_itens_novo\.php\?contrato_id=(\d+)&(?:amp;)?num_boletim=(\d+)/);
      if (c.length >= 9 && /^\d+$/.test(c[0]) && m) out.push({num: c[0], contrato_id: m[1], lote: c[2], integrador: c[3], mes: c[6], desc: c[7], situacao: c[8] || ''});
    });
    done({bms: out});
  } catch (e) { done({erro: String(e)}); }
})();
"""

JS_LANCAR = r"""
var bm = arguments[0], cid = arguments[1], modo = arguments[2], contrato = arguments[3], done = arguments[arguments.length - 1];
var EX = (arguments.length > 5 && arguments[4]) ? arguments[4] : {};   // 25/11: lido aqui fora (dentro da async o 'arguments' é outro)
(async function () {
  var D = function (t) { return new DOMParser().parseFromString(t, 'text/html'); };
  var P = function (u, body) { return fetch('/contratos/' + u, {method: 'POST', body: body, credentials: 'include'}).then(function (r) { return r.text(); }); };
  var achar = function (d, re) { return Array.from(d.forms).find(function (f) { return re.test(f.getAttribute('action') || ''); }); };
  var txt = function (d) { var s = (d.body ? d.body.innerText : '').replace(/\s+/g, ' '); var i = s.indexOf('Sair'); s = (i >= 0 ? s.slice(i + 4) : s).replace(/\.hidden \{[^}]*\}/, ''); var j = s.search(/ (Cancelar|Voltar) \. AtivaTelecom|\$\(document\)/); return (j > 0 ? s.slice(0, j) : s).trim().slice(0, 220); };
  var ps = function (o) { var x = new URLSearchParams(); Object.keys(o).forEach(function (k) { x.append(k, o[k]); }); return x; };
  var fd = function (f) { var x = new URLSearchParams(); new FormData(f).forEach(function (v, k) { x.append(k, v); }); return x; };
  try {
    var d, f, x;
    var aviso = function (d) {
      var s = (d.body ? d.body.innerText : '');
      if (/N[ÃA]O EXISTE ATIVA[ÇC][ÃA]O PARA ESTE CONTRATO/i.test(s)) return 'nao_existe';
      if (/Contrato j[áa] foi inserido/i.test(s)) return 'ja_inserido';
      if (/GatewayTimeout|Gateway Time-?out/i.test(s)) return 'gateway';
      if (/^\s*Not Found/i.test(s)) return 'not_found';
      return '';
    };
    if (modo === 'outros') {
      var ex = EX;
      d = D(await P('boletim_itens_dados_02_OUTROS.php', ps({contrato_id: cid, num_boletim: bm})));
      f = achar(d, /dados_04/); if (!f) { done({ok: false, passo: 1, msg: aviso(d) || txt(d)}); return; }
      x = fd(f);
      var sc = f.querySelector('[name=cidade]');
      var cids = sc ? Array.from(sc.options).map(function (o) { return o.value; }) : [];
      if (cids.indexOf(ex.cidade) < 0) { done({ok: false, passo: 1, msg: 'cidade ' + ex.cidade + ' não existe no BM'}); return; }
      x.set('cidade', ex.cidade); x.set('id_outros', contrato);
      d = D(await P('boletim_itens_dados_04.php', x));
      var av0 = aviso(d); if (av0) { done({ok: false, passo: 2, aviso: av0, msg: txt(d)}); return; }
      f = achar(d, /dados_gravar/); if (!f) { done({ok: false, passo: 2, msg: txt(d)}); return; }
      var ob = f.querySelector('[name=observacoes]'); if (ob) ob.value = ex.obs || '';
    } else if (modo === 'geral') {
      // igual ao clique da CIP: Opções → Adicionar Serviço → cola o valor → Continuar… → Salvar
      d = D(await fetch('/contratos/boletim_itens_novo.php?contrato_id=' + cid + '&num_boletim=' + bm, {credentials: 'include'}).then(function (r) { return r.text(); }));
      var ins = d.querySelector('#inputs') || d;
      f = ins.querySelector('form');
      if (!f) { done({ok: false, passo: 1, msg: aviso(d) || txt(d)}); return; }
      var campo = Array.from(f.querySelectorAll('input')).find(function (i) { return !/hidden|submit|button|checkbox|radio/i.test(i.type || 'text'); });
      if (!campo) { done({ok: false, passo: 1, msg: 'sem campo para o valor: ' + txt(d)}); return; }
      x = fd(f); x.set(campo.name, contrato);
      d = D(await P(f.getAttribute('action').replace(/^.*\//, ''), x));
      for (var k = 0; k < 6; k++) {
        var av = aviso(d); if (av) { done({ok: false, passo: 2 + k, aviso: av, msg: txt(d)}); return; }
        if (achar(d, /dados_gravar/)) break;
        f = d.querySelector('form#form_dados') || achar(d, /boletim_itens_dados_\d/);
        if (!f) { done({ok: false, passo: 2 + k, msg: txt(d)}); return; }
        // 25/11: Rem. Externo vai com o tipo REMFTTHTK (não o FTTHTK que a tela traz marcado)
        var sel = f.querySelector('select[name=num_tipo_servico]');
        if (sel && EX.tipo_re) {
          var re = new RegExp(EX.tipo_re, 'i');
          var op = Array.from(sel.options).find(function (o) { return re.test(o.text); });
          if (!op) { done({ok: false, passo: 2 + k, msg: 'tipo ' + EX.tipo_re + ' não existe no item'}); return; }
          Array.from(sel.options).forEach(function (o) { o.selected = (o === op); });
        }
        d = D(await P(f.getAttribute('action').replace(/^.*\//, ''), fd(f)));
      }
    } else if (modo === 'ri') {
      d = D(await P('boletim_itens_dados_01_RI.php', ps({contrato_id: cid, num_boletim: bm, id_remanejamento: '', contrato_cliente: contrato})));
      f = achar(d, /dados_03_RI/); if (!f) { done({ok: false, passo: 1, msg: txt(d)}); return; }
      d = D(await P('boletim_itens_dados_03_RI.php', fd(f)));
      f = achar(d, /dados_04/); if (!f) { done({ok: false, passo: 2, msg: txt(d)}); return; }
      d = D(await P('boletim_itens_dados_04.php', fd(f)));
    } else {
      d = D(await P('boletim_itens_dados_01.php', ps({contrato_id: cid, num_boletim: bm, contrato_cliente: contrato})));
      f = achar(d, /dados_02/); if (!f) { done({ok: false, passo: 1, msg: txt(d)}); return; }
      d = D(await P('boletim_itens_dados_02.php', fd(f)));
      f = achar(d, /dados_04/); if (!f) { done({ok: false, passo: 2, msg: txt(d)}); return; }
      x = fd(f);
      x.set('num_tipo_servico', modo === 'mesh' ? '43' : '13');
      x.set('id_manutencao', '');
      d = D(await P('boletim_itens_dados_04.php', x));
    }
    f = achar(d, /dados_gravar/); if (!f) { done({ok: false, passo: 3, aviso: aviso(d), msg: txt(d)}); return; }
    var tipo = (f.querySelector('[name=num_tipo_servico]') || {}).value || '';
    var t = await P('boletim_itens_dados_gravar.php', new FormData(f));
    var m = t.match(/ID\s*=\s*(\d+)/);
    if (/Registro inserido/i.test(t) && m) { done({ok: true, id: m[1], tipo: tipo}); return; }
    done({ok: false, passo: 4, aviso: aviso(D(t)), msg: txt(D(t))});
  } catch (e) { done({ok: false, passo: 0, msg: String(e)}); }
})();
"""


def _bms(drv, lote, integ):
    r = drv.execute_async_script(JS_BMS, lote, integ)
    if r.get('erro'):
        raise RuntimeError(r['erro'])
    return r['bms']


def achar_bm(drv, cfg, lote, mes, tipo, integradores_ok, log):
    """Acha o BM aberto do polo (lote) + mês + tipo, na empreiteira de lançamento do mês."""
    modo, alvo = TIPOS_DIRETOS[tipo.lower()]
    for integ in integradores_ok:
        cands = [b for b in _bms(drv, lote, integ) if b['mes'] == mes and _norm(b['lote']) == _norm(lote) and alvo in _norm(b['desc'])
                 and 'fechad' not in _norm(b['situacao'])]
        if cands:
            if len(cands) > 1:
                log.info('Lançador direto: %d BMs de "%s" em %s %s (%s): usando o %s.', len(cands), tipo, lote, mes, integ, cands[0]['num'])
            return cands[0], modo
    return None, modo


def lancar_grupos(drv, cfg, grupos, integrador_do_mes, log, checar_parada=None, avisar=None, progresso=None):
    """grupos: lista de (polo, tipo, mes, regs). Devolve {_idh: {'status': 'processado'|'erro', 'mensagem': ...}}."""
    res = {}
    try:
        drv.set_script_timeout(240)
    except Exception:
        pass
    total = sum(len(g[3]) for g in grupos)
    feitos = 0
    for polo, tipo, mes, regs in grupos:
        lote = cfg['polos'][polo]['lote_ativa']
        integ = integrador_do_mes(mes)
        bm, modo = achar_bm(drv, cfg, lote, mes, tipo, [integ], log)
        if not bm:
            msg = 'Não achei BM aberto de "%s" em %s %s (%s)' % (tipo, lote, mes, integ)
            log.warning('Lançador direto: %s — %d atividade(s) ficam para depois.', msg, len(regs))
            for r in regs:
                res[r['_idh']] = {'status': 'erro', 'mensagem': msg}
            feitos += len(regs)
            continue
        log.info('── Lançador direto: %s / %s / %s → BM %s (%s) — %d atividade(s) ──', polo, tipo, mes, bm['num'], bm['desc'], len(regs))
        ok = err = 0
        for r in regs:
            if checar_parada:
                checar_parada()
            # Reparo vai pelo GOS (o orquestrador põe em _valor_ativa); o resto pelo contrato
            contrato = str(r.get('_valor_ativa') or r.get('Contrato') or '').strip()
            if contrato.endswith('.0'):
                contrato = contrato[:-2]
            if not contrato:
                res[r['_idh']] = {'status': 'erro', 'mensagem': 'Sem contrato'}
                err += 1
                continue
            out = None
            for _tent in range(2):
                try:
                    extra = {'cidade': r.get('_cidade_ativa') or 'CURITIBA', 'obs': r.get('_obs_ativa') or ''}
                    if str(tipo).strip().lower() == 'remanejamento externo':
                        extra['tipo_re'] = '^\\s*REMFTTHTK'   # 25/11 (Luiz): Rem. Externo = REMFTTHTK
                    elif str(tipo).strip().lower() == 'rdm':
                        extra['tipo_re'] = '^\\s*PREVENTIVA'   # 14/12: os RDM aprovados de nov (4045314, 4054395) estão como PREVENTIVA
                    out = drv.execute_async_script(JS_LANCAR, bm['num'], bm['contrato_id'], modo, contrato, extra)
                except Exception as e:
                    out = {'ok': False, 'passo': 0, 'msg': str(e)[:200]}
                # erro de rede/tempo (ou GatewayTimeout): tenta de novo uma vez (o Ativa às vezes demora); erro de tela: não repete
                if out.get('ok') or (out.get('passo') != 0 and out.get('aviso') != 'gateway'):
                    break
                time.sleep(30 if out.get('aviso') == 'gateway' else 3)
            feitos += 1
            if out.get('ok'):
                ok += 1
                res[r['_idh']] = {'status': 'processado', 'mensagem': 'Lançada no BM %s (item %s)' % (bm['num'], out.get('id'))}
                log.info('  ✓ %s → BM %s, item %s', contrato, bm['num'], out.get('id'))
            elif out.get('aviso') == 'ja_inserido':
                ok += 1
                res[r['_idh']] = {'status': 'aviso_contrato_ja_inserido', 'mensagem': 'Contrato já foi inserido no BM %s' % bm['num']}
                log.info('  = %s → já estava no BM %s', contrato, bm['num'])
            elif out.get('aviso') == 'nao_existe':
                err += 1
                res[r['_idh']] = {'status': 'erro_contrato_inexistente', 'mensagem': 'NÃO EXISTE ATIVAÇÃO PARA ESTE CONTRATO'}
                log.warning('  ✗ %s → não existe ativação para este contrato', contrato)
            else:
                err += 1
                # só volta para a CIP se parou ANTES de gravar (passo 1-3): erro no gravar (passo 4) ou de rede (0)
                # pode ter gravado mesmo assim — a conferência com o Ativa no fim da rodada decide, sem duplicar
                res[r['_idh']] = {'status': 'erro', 'mensagem': 'Ativa (passo %s): %s' % (out.get('passo'), out.get('msg', '')),
                                  'volta_cip': out.get('passo') in (1, 2, 3)}
                log.warning('  ✗ %s → %s', contrato, res[r['_idh']]['mensagem'])
            if progresso:
                progresso(feitos, total, '%s/%s: %d ok, %d erro' % (polo, tipo, ok, err))
        log.info('Lançador direto %s / %s: %d lançadas, %d com erro.', polo, tipo, ok, err)
    return res
