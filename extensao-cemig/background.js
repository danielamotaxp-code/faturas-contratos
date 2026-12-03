/*
 * Wisecoop – XMLs da CEMIG (service worker).
 * Usa a aba do Cemig Atende em que a pessoa já fez o login. Para cada instalação de gerador:
 *   1) troca de instalação (/EntrarPoderPublicoMTAT/TrocarIN/),
 *   2) seleciona a instalação (/EntrarPoderPublicoMTAT/ProcurarInstalacao, o mesmo da busca do topo),
 *   3) pede o Consulta Saldo GD (/ConsultaSaldoGD) – a resposta traz o zip (Relatório GD + faturas) em base64.
 * As chamadas rodam DENTRO da aba da CEMIG (mesma origem e mesmo login), como se a pessoa clicasse.
 */
var CEMIG = 'https://atende.cemig.com.br/';
var parar = false, rodando = false;

function acharAba() {
  return chrome.tabs.query({ url: CEMIG + '*' }).then(function (abas) { return abas[0] || null; });
}
function rodarNaAba(tabId, func, args) {
  return chrome.scripting.executeScript({ target: { tabId: tabId }, world: 'MAIN', func: func, args: args || [] })
    .then(function (r) { return r && r[0] ? r[0].result : null; });
}

/* ---- funções que rodam dentro da página do Cemig Atende ---- */
function cemigLogado() {
  return fetch('/Home', { credentials: 'include' }).then(function (r) { return r.text().then(function (t) { return { url: r.url, t: t }; }); })
    .then(function (x) { return { logado: /deslogar\(\)/.test(x.t) }; })
    .catch(function (e) { return { logado: false, erro: e.message }; });
}
function cemigBaixarUm(inst) {
  var XRW = { 'X-Requested-With': 'XMLHttpRequest' };
  var t0 = Date.now();
  function txt(url, op) { return fetch(url, Object.assign({ credentials: 'include' }, op || {})).then(function (r) { return r.text(); }); }
  return txt('/EntrarPoderPublicoMTAT/TrocarIN/?_=' + Date.now(), { headers: XRW })
    .then(function () { return txt('/EntrarPoderPublicoMTAT/Index/'); })
    .then(function (h) {
      var d = new DOMParser().parseFromString(h, 'text/html'), f = d.querySelector('#formCliente');
      if (!f) return { erro: 'login', msg: 'O Cemig Atende não mostrou a busca de instalação (o login pode ter caído).' };
      var fd = new URLSearchParams();
      f.querySelectorAll('input[type=hidden]').forEach(function (e) { fd.append(e.name, e.value); });
      var sel = f.querySelector('select[name=NumeroCliente]'), op = sel ? Array.prototype.find.call(sel.options, function (o) { return o.value; }) : null;
      fd.append('NumeroCliente', op ? op.value : '');
      fd.append('NumeroInstalacao', inst);
      return txt('/EntrarPoderPublicoMTAT/ProcurarInstalacao', { method: 'POST', headers: Object.assign({ 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8' }, XRW), body: fd.toString() })
        .then(function (p) {
          var j = null; try { j = JSON.parse(p); } catch (e) { /* resposta em HTML */ }
          if (j && j.sucesso === false) return { erro: 'instalacao', msg: j.errorMsg || j.mensagem || 'A CEMIG não aceitou essa instalação.' };
          return txt('/ConsultaSaldoGD?subservico=Consulta%20Saldo%20GD&_=' + Date.now(), { headers: XRW }).then(function (c) {
            var m = /"Arquivo":"([^"]+)"/.exec(c);
            if (!m) {
              var o = /"Orientacao":"([^"]*)"/.exec(c), al = /id="spnAlertasPagina"[^>]*>([^<]+)</.exec(c);
              return { erro: 'sem-arquivo', msg: (o && o[1]) || (al && al[1]) || 'O Consulta Saldo GD não devolveu arquivo para essa instalação.' };
            }
            return { ok: true, b64: m[1], seg: Math.round((Date.now() - t0) / 1000) };
          });
        });
    })
    .catch(function (e) { return { erro: 'rede', msg: e.message }; });
}

/* ---- conversa com a plataforma ---- */
chrome.runtime.onConnect.addListener(function (porta) {
  if (porta.name !== 'cemig') return;
  function enviar(m) { try { porta.postMessage(m); } catch (e) { /* plataforma fechou */ } }
  porta.onMessage.addListener(function (msg) {
    if (msg.acao === 'abrir') {
      acharAba().then(function (aba) {
        if (aba) return chrome.tabs.update(aba.id, { active: true }).then(function () { return chrome.windows.update(aba.windowId, { focused: true }); });
        return chrome.tabs.create({ url: CEMIG });
      }).then(function () { enviar({ acao: 'aberto' }); });
    } else if (msg.acao === 'verificar') {
      acharAba().then(function (aba) {
        if (!aba) return enviar({ acao: 'status', aba: false });
        return rodarNaAba(aba.id, cemigLogado).then(function (r) { enviar({ acao: 'status', aba: true, logado: !!(r && r.logado) }); });
      }).catch(function (e) { enviar({ acao: 'status', aba: false, erro: e.message }); });
    } else if (msg.acao === 'parar') {
      parar = true;
    } else if (msg.acao === 'baixar') {
      if (rodando) return enviar({ acao: 'erro', msg: 'Já há um download em andamento.' });
      var lista = (msg.geradores || []).slice();
      parar = false; rodando = true;
      acharAba().then(function (aba) {
        if (!aba) { enviar({ acao: 'fim', motivo: 'sem-aba' }); return; }
        var i = 0;
        function proximo() {
          if (parar) return enviar({ acao: 'fim', motivo: 'parado' });
          if (i >= lista.length) return enviar({ acao: 'fim', motivo: 'ok' });
          var g = lista[i++];
          enviar({ acao: 'comecou', inst: g.inst, n: i, total: lista.length });
          return rodarNaAba(aba.id, cemigBaixarUm, [g.inst]).then(function (r) {
            r = r || { erro: 'rede', msg: 'Sem resposta da aba da CEMIG.' };
            if (r.erro === 'rede') return rodarNaAba(aba.id, cemigBaixarUm, [g.inst]).then(function (r2) { return r2 || r; }); // tenta de novo uma vez
            return r;
          }).then(function (r) {
            enviar(Object.assign({ acao: 'item', inst: g.inst, n: i, total: lista.length }, r));
            if (r.erro === 'login') return enviar({ acao: 'fim', motivo: 'login', parouEm: i - 1 });
            return proximo();
          });
        }
        return proximo();
      }).catch(function (e) { enviar({ acao: 'fim', motivo: 'erro', msg: e.message }); })
        .then(function () { rodando = false; });
    }
  });
});
