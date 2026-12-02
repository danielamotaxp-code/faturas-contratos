/*
 * Verificação das ouvidorias (aba de Faturas e Contratos).
 * Recebe uma planilha da Auditoria XML, lê o Registro de protocolos da plataforma Ouvidorias Cemig
 * (repositório ouvidorias-cemig-dados, registros.json) e marca na coluna A as ouvidorias que já foram
 * abertas para a mesma instalação, a mesma reclamação e o mesmo mês de referência.
 * O arquivo é alterado direto no XML do Excel (as cores e o resto da planilha ficam iguais).
 */
(function () {
  'use strict';

  var MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'];
  var MESES_LONGOS = ['janeiro', 'fevereiro', 'marco', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  var est = { montado: false, arquivo: null, bytes: null, res: null };
  function $(s, el) { return (el || document).querySelector(s); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function norm(v) { return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim(); }
  function digitos(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }
  function APP() { return window.FaturasApp; }
  function dataBR(iso) { var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || ''); return m ? m[3] + '/' + m[2] + '/' + m[1] : ''; }
  function rotMes(k) { var p = String(k).split('-'); return MESES[+p[1] - 1] + '/' + p[0]; }

  /** Mês de referência de uma ouvidoria registrada ('AAAA-MM'). */
  function mesDoRegistro(r) {
    if (r.mesRef) return r.mesRef;
    var i = MESES_LONGOS.indexOf(norm(r.mes));
    if (i >= 0) {
      var ab = /^(\d{4})-(\d{2})/.exec(r.dataAbertura || r.criadoEm || ''), ano = ab ? +ab[1] : new Date().getFullYear();
      if (ab && i + 1 > +ab[2]) ano--; // mês depois da abertura = ano anterior
      return ano + '-' + ('0' + (i + 1)).slice(-2);
    }
    if (+r.reclamacao === 6) return '2026-10';
    return '';
  }

  function montar() {
    var el = $('[data-painel="verif-ouv"]');
    el.innerHTML =
      '<div class="card">' +
        '<div class="card-titulo"><span class="selo">✔</span><h2>Verificação das ouvidorias</h2></div>' +
        '<p class="ajuda">Envie a planilha atual da <b>Auditoria XML</b> (Faturas Pendentes ou Contratos sem Faturas). A plataforma confere no <b>Registro de protocolos</b> da plataforma Ouvidorias quais ouvidorias indicadas na coluna A <b>já foram abertas</b> para o mesmo cliente, a mesma reclamação e o mesmo mês de referência, e marca na própria coluna A: <b>"✔ JÁ ABERTA em DD/MM/AAAA – protocolo X"</b>. O resto da planilha (cores, colunas, filtros) fica igual.</p>' +
        '<div class="filtros"><input type="file" id="vo-arq" accept=".xlsx"><button class="btn btn-primario" type="button" id="vo-verificar" disabled>Verificar</button><span class="dica" id="vo-prog" style="margin:0"></span></div>' +
        '<div id="vo-res"></div>' +
      '</div>';
    $('#vo-arq').addEventListener('change', function () {
      var f = this.files[0]; est.arquivo = f || null; est.res = null; $('#vo-res').innerHTML = '';
      $('#vo-verificar').disabled = !f;
    });
    $('#vo-verificar').addEventListener('click', verificar);
    est.montado = true;
  }

  function lerRegistros() {
    var app = APP();
    if (!app || !app.registrosOuvidorias) return Promise.reject(new Error('Entre na plataforma primeiro.'));
    return app.registrosOuvidorias();
  }

  function verificar() {
    var f = est.arquivo; if (!f) return;
    var X = window.XLSX, prog = function (t) { $('#vo-prog').textContent = t; };
    $('#vo-verificar').disabled = true; prog('Lendo a planilha…');
    var bytes, wb, aba, mesRef, registros;
    f.arrayBuffer().then(function (b) {
      bytes = new Uint8Array(b);
      wb = X.read(bytes, { type: 'array' });
      var titulo = String(((wb.Sheets['Resumo XML'] || {}).A1 || {}).v || '');
      var mm = /\(([A-Z]{3})\/(\d{4})\)/.exec(titulo);
      if (!mm) throw new Error('Não achei o mês na aba "Resumo XML". Essa planilha é da Auditoria XML?');
      mesRef = mm[2] + '-' + ('0' + (MESES.indexOf(mm[1]) + 1)).slice(-2);
      aba = wb.SheetNames.filter(function (n) { return /faturas (nao|não) geradas|faturas pendentes/i.test(n); })[0];
      if (!aba) throw new Error('Não achei a aba de dados da auditoria.');
      prog('Lendo o Registro de protocolos da plataforma Ouvidorias…');
      return lerRegistros();
    }).then(function (regs) {
      registros = regs || [];
      prog('Conferindo…');
      var m = X.utils.sheet_to_json(wb.Sheets[aba], { header: 1, raw: false, defval: '', blankrows: true });
      var cab = (m[0] || []).map(norm);
      if (!/^legenda 3/.test(cab[0] || '')) throw new Error('Essa planilha não tem a coluna A "Legenda 3 – Ouvidoria indicada". Gere a auditoria de novo na plataforma.');
      var ci = cab.findIndex(function (h) { return /^instalacao$|^numero instalacao|^n.? ?instala/.test(h); });
      var cn = cab.findIndex(function (h) { return /^titular|^cliente$|^nome/.test(h); });
      // ouvidorias abertas por instalação
      var porInst = {};
      registros.forEach(function (r) { var i = digitos(r.instalacao); if (i) (porInst[i] = porInst[i] || []).push(r); });
      var marcas = {}, lista = [], cont = { abertas: 0, aAbrir: 0, outras: 0 };
      m.slice(1).forEach(function (l, k) {
        var leg = String(l[0] || ''); if (!leg) return;
        var codigos = (leg.match(/(^|\+ )(\d)\s*[–-]/g) || []).map(function (x) { return +x.replace(/\D/g, ''); });
        if (!codigos.length) return;
        var inst = digitos(l[ci]); if (!inst) return;
        var doMes = (porInst[inst] || []).filter(function (r) { return mesDoRegistro(r) === mesRef; });
        var achadas = doMes.filter(function (r) { return codigos.indexOf(+r.reclamacao) >= 0; });
        var linhaExcel = k + 2, base = leg.replace(/\s*✔ JÁ ABERTA.*$/, '').replace(/\s*• Outra ouvidoria.*$/, '');
        if (achadas.length) {
          var r = achadas.sort(function (a, b) { return String(b.dataAbertura || '').localeCompare(String(a.dataAbertura || '')); })[0];
          marcas[linhaExcel] = base + ' ✔ JÁ ABERTA em ' + (dataBR(r.dataAbertura || r.criadoEm) || '?') + (r.protocolo ? ' – protocolo ' + r.protocolo : '') + ' (Reclamação ' + r.reclamacao + ')';
          cont.abertas++; lista.push({ nome: l[cn], inst: inst, leg: base, sit: 'Já aberta', r: r });
        } else if (doMes.length) {
          var o = doMes[0];
          marcas[linhaExcel] = base + ' • Outra ouvidoria aberta no mês: Reclamação ' + o.reclamacao + ' em ' + (dataBR(o.dataAbertura || o.criadoEm) || '?') + (o.protocolo ? ' – protocolo ' + o.protocolo : '');
          cont.outras++; lista.push({ nome: l[cn], inst: inst, leg: base, sit: 'Outra reclamação aberta', r: o });
        } else if (/ja pode abrir|^9|^6|\+ 9|\+ 6/.test(norm(leg))) { cont.aAbrir++; }
      });
      prog('Marcando na planilha…');
      return marcarColunaA(bytes, wb, aba, marcas).then(function (novo) {
        est.res = { bytes: novo, nome: f.name.replace(/\.xlsx$/i, '') + ' - verificada.xlsx', cont: cont, lista: lista, mesRef: mesRef, aba: aba, total: registros.length };
        mostrar();
        prog('');
      });
    }).catch(function (e) { prog(''); $('#vo-res').innerHTML = '<p class="erro">' + esc(e.message) + '</p>'; })
      .then(function () { $('#vo-verificar').disabled = !est.arquivo; });
  }

  /** Troca o texto da coluna A nas linhas marcadas, mexendo só no XML da aba (estilos e o resto ficam iguais). */
  function marcarColunaA(bytes, wb, aba, marcas) {
    return window.JSZip.loadAsync(bytes).then(function (z) {
      return z.file('xl/workbook.xml').async('string').then(function (wbx) {
        return z.file('xl/_rels/workbook.xml.rels').async('string').then(function (rels) {
          var nomeEsc = aba.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
          var sm = new RegExp('<sheet[^>]*name="' + nomeEsc.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*r:id="([^"]+)"').exec(wbx) ||
            new RegExp('<sheet[^>]*r:id="([^"]+)"[^>]*name="' + nomeEsc.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"').exec(wbx);
          if (!sm) throw new Error('Não achei a aba "' + aba + '" dentro do arquivo.');
          var rm = new RegExp('<Relationship[^>]*Id="' + sm[1] + '"[^>]*Target="([^"]+)"').exec(rels) || new RegExp('<Relationship[^>]*Target="([^"]+)"[^>]*Id="' + sm[1] + '"').exec(rels);
          var alvo = rm[1].replace(/^\//, ''); if (!/^xl\//.test(alvo)) alvo = 'xl/' + alvo;
          return z.file(alvo).async('string').then(function (xml) {
            var xesc = function (t) { return t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
            Object.keys(marcas).forEach(function (lin) {
              var ref = 'A' + lin;
              var re = new RegExp('<c r="' + ref + '"([^>]*?)(/>|>[\\s\\S]*?</c>)');
              xml = xml.replace(re, function (_, attrs) {
                var s = (/ s="(\d+)"/.exec(attrs) || [])[0] || '';
                return '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + xesc(marcas[lin]) + '</t></is></c>';
              });
            });
            z.file(alvo, xml);
            return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
          });
        });
      });
    });
  }

  function mostrar() {
    var r = est.res;
    $('#vo-res').innerHTML =
      '<div class="card" style="margin-top:14px">' +
        '<p><b>' + esc(r.nome) + '</b> · mês de referência ' + esc(rotMes(r.mesRef)) + ' · ' + r.total + ' ouvidorias no Registro de protocolos.</p>' +
        '<div class="ax-chips"><span class="ax-chip" style="background:#C6EFCE"><b>' + r.cont.abertas + '</b> já abertas (marcadas ✔ na coluna A)</span>' +
          '<span class="ax-chip" style="background:#FFE699"><b>' + r.cont.outras + '</b> com outra reclamação aberta no mês</span>' +
          '<span class="ax-chip" style="background:#F8CBAD"><b>' + r.cont.aAbrir + '</b> ainda para abrir</span></div>' +
        '<div class="filtros" style="margin-top:8px"><button class="btn btn-primario" type="button" id="vo-baixar">⬇ Baixar a planilha verificada</button></div>' +
        (r.lista.length ? '<details style="margin-top:8px"><summary>Ver as já abertas</summary><table class="tabela"><thead><tr><th>Cliente</th><th>Instalação</th><th>Indicada</th><th>Situação</th><th>Aberta em</th><th>Protocolo</th></tr></thead><tbody>' +
          r.lista.map(function (x) { return '<tr><td>' + esc(x.nome) + '</td><td>' + esc(x.inst) + '</td><td>' + esc(x.leg) + '</td><td>' + esc(x.sit) + ' (Recl. ' + esc(x.r.reclamacao) + ')</td><td>' + esc(dataBR(x.r.dataAbertura || x.r.criadoEm)) + '</td><td>' + esc(x.r.protocolo || '') + '</td></tr>'; }).join('') +
          '</tbody></table></details>' : '') +
        '<p class="dica">Na planilha, filtre a coluna A por <b>"JÁ ABERTA"</b> (Filtros de Texto → Contém) para ver as que já foram abertas.</p>' +
      '</div>';
    $('#vo-baixar').addEventListener('click', function () { APP().baixarBytes(r.bytes, r.nome); });
  }

  window.VerificacaoOuvidorias = {
    abrir: function () { if (!est.montado) montar(); },
    _mesDoRegistro: mesDoRegistro
  };
})();
