/*
 * Wisecoop – XMLs da CEMIG (service worker).
 * Usa a aba do Cemig Atende em que a pessoa já fez o login. Para cada instalação de gerador:
 *   1) seleciona a instalação (/EntrarPoderPublicoMTAT/ProcurarInstalacao, o mesmo da busca do topo),
 *   2) pede o Consulta Saldo GD (/ConsultaSaldoGD) – a resposta traz o zip (Relatório GD + faturas) em base64.
 * As chamadas rodam DENTRO da aba da CEMIG (mesma origem e mesmo login), como se a pessoa clicasse.
 */
var CEMIG = 'https://atende.cemig.com.br/';
var parar = false, rodando = false;

var abaBoa = null; // a aba do Cemig Atende em que o login foi confirmado
function acharAba() {
  return chrome.tabs.query({ url: CEMIG + '*' }).then(function (abas) {
    var a = abas.filter(function (x) { return x.id === abaBoa; })[0];
    return a || abas[0] || null;
  });
}
// com várias abas do Cemig Atende abertas, usa a que está logada (1.0.3)
function acharAbaLogada() {
  return chrome.tabs.query({ url: CEMIG + '*' }).then(function (abas) {
    if (!abas.length) return { aba: null, logado: false };
    return abas.reduce(function (p, aba) {
      return p.then(function (achou) {
        if (achou.logado) return achou;
        return rodarNaAba(aba.id, cemigLogado).then(function (r) { return r && r.logado ? { aba: aba, logado: true } : { aba: achou.aba || aba, logado: false, erro: (r && r.erro) || achou.erro }; },
          function (e) { return { aba: achou.aba || aba, logado: false, erro: e.message }; });
      });
    }, Promise.resolve({ aba: null, logado: false })).then(function (x) { if (x.logado) abaBoa = x.aba.id; return x; });
  });
}
function rodarNaAba(tabId, func, args) {
  return chrome.scripting.executeScript({ target: { tabId: tabId }, world: 'MAIN', func: func, args: args || [] })
    .then(function (r) { return r && r[0] ? r[0].result : null; });
}

/* ---- funções que rodam dentro da página do Cemig Atende ---- */
function cemigLogado() {
  // 1.0.5: primeiro olha a própria aba (o topo mostra "Olá, <nome>" e o menu Sair quando há login; vale também para o login automático)
  try {
    var topo = (document.body && document.body.innerText) || '';
    if (/Ol[áa],\s*\S/.test(topo) || document.querySelector('[onclick*="deslogar"], a[href*="Logout" i], a[href*="Sair" i]')) return Promise.resolve({ logado: true, url: location.href, como: 'tela' });
  } catch (e) { /* segue para a conferência pela /Home */ }
  return fetch('/Home', { credentials: 'include' }).then(function (r) { return r.text().then(function (t) { return { url: r.url, t: t }; }); })
    // logado: a página inicial tem o "Sair" (deslogar) ou não voltou para a tela de login
    .then(function (x) { var naLogin = /\/(login|acesso)/i.test(x.url) || /type=["']password["']/i.test(x.t); return { logado: /deslogar\(\)/.test(x.t) || (!naLogin && /sair/i.test(x.t)), url: x.url }; })
    .catch(function (e) { return { logado: false, erro: e.message }; });
}
function cemigBaixarUm(inst) {
  // Roda dentro da aba do Cemig Atende. Reaproveita o formulário de busca (token) entre os geradores e confere
  // se o zip devolvido é mesmo do gerador pedido (o Relatório GD traz a instalação no nome).
  var XRW = { 'X-Requested-With': 'XMLHttpRequest' };
  var t0 = Date.now();
  function txt(url, op) { return fetch(url, Object.assign({ credentials: 'include' }, op || {})).then(function (r) { return r.text(); }); }
  function lerForm() {
    return txt('/EntrarPoderPublicoMTAT/Index/').then(function (h) {
      var f = new DOMParser().parseFromString(h, 'text/html').querySelector('#formCliente'); if (!f) return null;
      var fd = {}; f.querySelectorAll('input[type=hidden]').forEach(function (e) { fd[e.name] = e.value; });
      var sel = f.querySelector('select[name=NumeroCliente]'), op = sel ? Array.prototype.find.call(sel.options, function (o) { return o.value; }) : null;
      fd.NumeroCliente = op ? op.value : ''; return fd;
    });
  }
  function form(novo) {
    if (window.__wcForm && !novo) return Promise.resolve(window.__wcForm);
    return lerForm().then(function (fd) {
      if (fd) return fd;
      return txt('/EntrarPoderPublicoMTAT/TrocarIN/?_=' + Date.now(), { headers: XRW }).then(lerForm);
    }).then(function (fd) { window.__wcForm = fd; return fd; });
  }
  function procurar(fd) {
    var b = new URLSearchParams(Object.assign({}, fd, { NumeroInstalacao: inst }));
    return txt('/EntrarPoderPublicoMTAT/ProcurarInstalacao', { method: 'POST', headers: Object.assign({ 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8' }, XRW), body: b.toString() })
      .then(function (p) { var j = null; try { j = JSON.parse(p); } catch (e) { /* HTML */ } return j; });
  }
  function relatorioDo(b64) {
    var bin = atob(b64), b = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) b[i] = bin.charCodeAt(i);
    var dv = new DataView(b.buffer);
    for (var k = 0; k < b.length - 46; k++) {
      if (dv.getUint32(k, true) === 0x02014b50) {
        var n = dv.getUint16(k + 28, true), nome = new TextDecoder('latin1').decode(b.slice(k + 46, k + 46 + n)), m = /Relat.{1,3}rio_GD_(\d+)_/.exec(nome);
        if (m) return m[1]; k += 45 + n;
      }
    }
    return '';
  }
  return form(false).then(function (fd) {
    if (!fd) {
      // logado, mas a tela de busca da instalação (acesso da cooperativa / poder público) não existe nesse acesso
      var logadoTela = /Ol[áa],\s*\S/.test((document.body && document.body.innerText) || '');
      return logadoTela ? { erro: 'perfil', msg: 'O Cemig Atende está logado, mas esse acesso não tem a tela de busca de instalação da cooperativa (/EntrarPoderPublicoMTAT). Entre com o acesso da cooperativa.', url: location.href }
        : { erro: 'login', msg: 'O Cemig Atende não mostrou a busca de instalação (o login pode ter caído).' };
    }
    return procurar(fd).then(function (j) {
      if (j && j.sucesso) return j;
      return form(true).then(function (fd2) { // token vencido: lê o formulário de novo e tenta uma vez
        if (!fd2) return { sucesso: false, login: true };
        return procurar(fd2).then(function (j2) { return j2 || { sucesso: false }; });
      });
    }).then(function (j) {
      if (j.login) return { erro: 'login', msg: 'O login do Cemig Atende caiu.' };
      if (!j.sucesso) return { erro: 'instalacao', msg: j.errorMsg || j.mensagem || 'A CEMIG não aceitou essa instalação.' };
      return txt('/ConsultaSaldoGD?subservico=Consulta%20Saldo%20GD&_=' + Date.now(), { headers: XRW }).then(function (c) {
        var m = /"Arquivo":"([^"]+)"/.exec(c);
        if (!m) {
          var o = /"Orientacao":"([^"]*)"/.exec(c), al = /id="spnAlertasPagina"[^>]*>([^<]+)</.exec(c);
          return { erro: 'sem-arquivo', msg: (o && o[1]) || (al && al[1]) || 'O Consulta Saldo GD não devolveu arquivo para essa instalação.' };
        }
        var de = relatorioDo(m[1]);
        if (de && de !== inst) return { erro: 'rede', msg: 'A CEMIG devolveu o arquivo de outra instalação (' + de + ').' }; // o background tenta de novo
        return { ok: true, b64: m[1], seg: Math.round((Date.now() - t0) / 1000) };
      });
    });
  }).catch(function (e) { return { erro: 'rede', msg: e.message }; });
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
      acharAbaLogada().then(function (x) {
        enviar({ acao: 'status', aba: !!x.aba, logado: !!x.logado, erro: x.erro || '' });
      }).catch(function (e) { enviar({ acao: 'status', aba: false, erro: e.message }); });
    } else if (msg.acao === 'parar') {
      parar = true;
    } else if (msg.acao === 'baixar') {
      if (rodando) return enviar({ acao: 'erro', msg: 'Já há um download em andamento.' });
      var lista = (msg.geradores || []).slice();
      parar = false; rodando = true;
      acharAbaLogada().then(function (x) {
        var aba = x.aba;
        if (!aba) { enviar({ acao: 'fim', motivo: 'sem-aba' }); return; }
        if (!x.logado) { enviar({ acao: 'fim', motivo: 'login', parouEm: 0 }); return; }
        // se a aba mudar de página no meio (ex.: a CEMIG recarregou), acha de novo a aba logada e tenta outra vez
        function naAba(inst) {
          return rodarNaAba(aba.id, cemigBaixarUm, [inst]).catch(function (e) {
            return acharAbaLogada().then(function (y) {
              if (!y.aba || !y.logado) return { erro: 'login', msg: 'A aba do Cemig Atende saiu do login (' + e.message + ').' };
              aba = y.aba; return rodarNaAba(aba.id, cemigBaixarUm, [inst]);
            });
          });
        }
        var i = 0;
        function proximo() {
          if (parar) return enviar({ acao: 'fim', motivo: 'parado' });
          if (i >= lista.length) return enviar({ acao: 'fim', motivo: 'ok' });
          var g = lista[i++];
          enviar({ acao: 'comecou', inst: g.inst, n: i, total: lista.length });
          return naAba(g.inst).then(function (r) {
            r = r || { erro: 'rede', msg: 'Sem resposta da aba da CEMIG.' };
            if (r.erro === 'rede') return naAba(g.inst).then(function (r2) { return r2 || r; }); // tenta de novo uma vez
            return r;
          }).then(function (r) {
            enviar(Object.assign({ acao: 'item', inst: g.inst, n: i, total: lista.length }, r));
            if (r.erro === 'login') return enviar({ acao: 'fim', motivo: 'login', parouEm: i - 1 });
            if (r.erro === 'perfil') return enviar({ acao: 'fim', motivo: 'perfil', msg: r.msg, parouEm: i - 1 });
            return proximo();
          });
        }
        return proximo();
      }).catch(function (e) { enviar({ acao: 'fim', motivo: 'erro', msg: e.message }); })
        .then(function () { rodando = false; });
    }
  });
});
