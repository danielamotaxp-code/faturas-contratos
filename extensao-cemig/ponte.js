/*
 * Ponte entre a plataforma Faturas e Contratos e a extensão.
 * A página manda window.postMessage({ para: 'ext-cemig', acao, ... }) e recebe { de: 'ext-cemig', ... }.
 * Os zips chegam em base64 do background e são entregues à página como bytes (Uint8Array).
 */
(function () {
  var VERSAO = chrome.runtime.getManifest().version;
  document.documentElement.setAttribute('data-ext-cemig', VERSAO);
  var porta = null;
  function conectar() {
    if (porta) return porta;
    porta = chrome.runtime.connect({ name: 'cemig' });
    porta.onMessage.addListener(function (m) {
      if (m && m.b64) {
        var bin = atob(m.b64), bytes = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        m.bytes = bytes; delete m.b64;
      }
      window.postMessage(Object.assign({ de: 'ext-cemig' }, m), location.origin);
    });
    porta.onDisconnect.addListener(function () { porta = null; window.postMessage({ de: 'ext-cemig', acao: 'desconectou' }, location.origin); });
    return porta;
  }
  window.addEventListener('message', function (e) {
    if (e.source !== window || !e.data || e.data.para !== 'ext-cemig') return;
    if (e.data.acao === 'versao') { window.postMessage({ de: 'ext-cemig', acao: 'versao', versao: VERSAO }, location.origin); return; }
    var d = Object.assign({}, e.data); delete d.para;
    conectar().postMessage(d);
  });
})();
