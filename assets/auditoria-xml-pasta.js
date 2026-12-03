/**
 * Auditoria XML — Parte 1: montar a pasta do mês com os arquivos baixados da CEMIG.
 *
 * A pessoa coloca a lista de geradores (planilha) e todos os arquivos baixados em "Consulta Saldo GD",
 * do jeito que vieram (zip, zip dentro de zip ou arquivos soltos). A plataforma descobre de qual gerador
 * é cada arquivo pelo conteúdo (instalação do gerador no Relatório GD) e monta a pasta:
 *
 *   Auditoria XML - OUT 2026 / <instalação> - <nome do gerador> / <relatório> / <relatório>.zip + <relatório>_AAAAMMDD.xml
 *
 * Lógica (organizar, lerGeradores) funciona também no Node, para testes.
 */
(function (raiz) {
  'use strict';

  function norm(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim(); }
  function digitos(v) { if (typeof v === 'number') v = v.toFixed(0); return String(v == null ? '' : v).replace(/\D/g, ''); }
  function base(nome) { return String(nome).split('/').pop(); }
  function semAcento(s) { return String(s).replace(/Relat.{1,3}rio/, 'Relatório'); }
  // nome de pasta aceito no Windows e pelo Chrome: sem \\ / : * ? " < > | e caracteres de controle, e sem ponto ou espaço no fim (ex.: "SPE UFV INFRA 2 S.A.")
  function nomePasta(s) { return String(s).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/[.\s]+$/, '') || 'Gerador'; }

  /* ---------------- lista de geradores ---------------- */
  /** matriz da aba -> [{inst, uc, nome, apelido, sigla, status}] */
  function lerGeradores(matriz) {
    var h = -1;
    for (var i = 0; i < Math.min(matriz.length, 20); i++) {
      var l = (matriz[i] || []).map(norm);
      if (l.some(function (c) { return /instala/.test(c); }) && l.some(function (c) { return /gerador|usina|nome/.test(c); })) { h = i; break; }
    }
    if (h < 0) return null;
    var cab = matriz[h].map(norm);
    function col(re, nao) { for (var c = 0; c < cab.length; c++) if (re.test(cab[c]) && !(nao && nao.test(cab[c]))) return c; return -1; }
    var ci = col(/instala/), cn = col(/^gerador$/); if (cn < 0) cn = col(/gerador|usina|nome/, /apelido|instala|unidade/);
    var ca = col(/apelido/), cs = col(/^sigla$/), cst = col(/^status$/), cu = col(/unidade ?consumidora|^uc$|n.? unidade/);
    var out = [], vistos = {};
    // Planilha de ordem de pagamento (uma linha por gerador e mês): fica só com os geradores dos 2 meses mais recentes.
    var cp = col(/^periodo$|^mes$|^mes de referencia$/), MESES = ['janeiro', 'fevereiro', 'marco', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
    function chavePer(v) { var m = /([a-z]+)\s*\/\s*(\d{4})/.exec(norm(v)); var k = m ? MESES.indexOf(m[1]) : -1; return k >= 0 ? m[2] + ('0' + (k + 1)).slice(-2) : ''; }
    var corte = '';
    if (cp >= 0) {
      var pers = {}; matriz.slice(h + 1).forEach(function (l) { var k = chavePer(l[cp]); if (k) pers[k] = 1; });
      var ord = Object.keys(pers).sort(); corte = ord.length > 1 ? ord[ord.length - 2] : (ord[0] || '');
    }
    matriz.slice(h + 1).forEach(function (l) {
      if (corte && chavePer(l[cp]) < corte) return;
      var inst = digitos(l[ci]); if (!inst || vistos[inst]) return; vistos[inst] = 1;
      out.push({ inst: inst, uc: cu >= 0 ? digitos(l[cu]) : '', nome: String(l[cn] == null ? '' : l[cn]).trim() || ('Gerador ' + inst),
        apelido: ca >= 0 ? String(l[ca] || '').trim() : '', sigla: cs >= 0 ? String(l[cs] || '').trim() : '', status: cst >= 0 ? String(l[cst] || '').trim() : '' });
    });
    return out;
  }

  /* ---------------- organizar os arquivos baixados ---------------- */
  function instDoRelatorio(nomeArq, texto) {
    var m = /Relat.{1,3}rio_GD_(\d{6,})_/i.exec(nomeArq || ''); if (m) return m[1];
    m = /<Modalidade>[^<]*Geradora[^<]*<\/Modalidade>(?:<Numero_uc>[^<]*<\/Numero_uc>)?<Instalacao>(\d+)</.exec(texto || '');
    return m ? m[1] : '';
  }
  function relDoNome(nome) { var m = /(\d{6,})(?:_\d{8})?\.(?:zip|xml)$/i.exec(base(nome)); return m ? m[1] : ''; }

  /**
   * entradas: [{ nome, dados (Blob/ArrayBuffer/Uint8Array) }]
   * Devolve { relatorios: { rel: { rel, inst, zip: {nome, dados}, xmlGrandeSolto, pequenos: {nome: dados}, origem } }, avisos: [] }
   */
  function organizar(entradas, JSZip, progresso) {
    var rels = {}, avisos = [];
    function rel(n) { return (rels[n] = rels[n] || { rel: n, inst: '', zip: null, xmlGrandeSolto: null, pequenos: {}, origens: {} }); }

    function tratarZipGrande(nomeZip, dados, origem) {
      // zip que tem o Relatório GD dentro
      return JSZip.loadAsync(dados).then(function (z) {
        var xmls = Object.keys(z.files).filter(function (k) { return !z.files[k].dir && /\.xml$/i.test(k); });
        return Promise.all(xmls.map(function (k) { return z.files[k].async('string').then(function (t) { return { k: k, t: t }; }); }));
      }).then(function (lista) {
        var gd = lista.filter(function (x) { return /<Relatorio_gd/i.test(x.t.slice(0, 400)); })[0];
        if (!gd) return false;
        var r = rel(relDoNome(nomeZip) || instDoRelatorio(gd.k, gd.t) || 'relatorio');
        if (r.zip) avisos.push('Relatório ' + r.rel + ' veio repetido (' + origem + '): ficou o primeiro.');
        else { r.zip = { nome: r.rel + '.zip', dados: dados }; r.inst = r.inst || instDoRelatorio(gd.k, gd.t); r.origens[origem] = 1; }
        return true;
      });
    }
    function tratarXml(nome, texto, origem, relPadrao) {
      var ini = texto.slice(0, 400);
      if (/<Relatorio_gd/i.test(ini)) {
        var r = rel(relPadrao || relDoNome(nome) || instDoRelatorio(nome, texto));
        if (!r.zip && !r.xmlGrandeSolto) { r.xmlGrandeSolto = { nome: semAcento(base(nome)), texto: texto }; r.inst = r.inst || instDoRelatorio(nome, texto); r.origens[origem] = 1; }
        return;
      }
      if (/<faturas/i.test(ini)) {
        var rn = relDoNome(nome) || relPadrao;
        if (!rn) { avisos.push('Não consegui saber de qual relatório é o arquivo ' + base(nome) + ' (' + origem + ').'); return; }
        var r2 = rel(rn); if (!r2.pequenos[base(nome)]) r2.pequenos[base(nome)] = texto; r2.origens[origem] = 1;
        return;
      }
      avisos.push('Arquivo ignorado (não é XML da CEMIG): ' + base(nome) + ' (' + origem + ').');
    }
    function tratarZip(nome, dados, origem, prof) {
      return JSZip.loadAsync(dados).then(function (z) {
        var ks = Object.keys(z.files).filter(function (k) { return !z.files[k].dir; });
        var temGd = false, relZip = relDoNome(nome);
        // 1) é o próprio zip do Relatório GD?
        return Promise.all(ks.filter(function (k) { return /\.xml$/i.test(k); }).map(function (k) {
          return z.files[k].async('string').then(function (t) { if (/<Relatorio_gd/i.test(t.slice(0, 400))) temGd = true; return { k: k, t: t }; });
        })).then(function (xmls) {
          if (temGd && !xmls.some(function (x) { return /<faturas/i.test(x.t.slice(0, 400)); })) return tratarZipGrande(nome, dados, origem);
          // 2) zip com tudo dentro (zip do relatório + XMLs do dia, em pastas ou não)
          // Zip do Consulta Saldo GD: "Relatório_GD_<instalação>_<data>.xml" solto + pasta "<relatório>/" com o zip e as faturas: o XML solto é do mesmo relatório.
          var relDentro = (ks.map(function (k) { return /^(\d{6,})\/\1\.zip$/i.exec(k); }).filter(Boolean)[0] || [])[1] || '';
          xmls.forEach(function (x) {
            var pai = x.k.split('/').slice(-2, -1)[0] || '';
            tratarXml(x.k, x.t, origem, /^\d{6,}$/.test(pai) ? pai : (relDentro || relZip));
          });
          return ks.filter(function (k) { return /\.zip$/i.test(k); }).reduce(function (p, k) {
            return p.then(function () { return z.files[k].async('uint8array'); }).then(function (b) {
              return prof < 3 ? tratarZip(k, b, origem + ' → ' + base(k), prof + 1) : null;
            });
          }, Promise.resolve());
        });
      }).catch(function (e) { avisos.push('Não consegui abrir ' + base(nome) + ' (' + e.message + ').'); });
    }

    var i = 0;
    return entradas.reduce(function (p, e) {
      return p.then(function () {
        i++; if (progresso) progresso('Abrindo ' + i + ' de ' + entradas.length + ': ' + base(e.nome));
        if (/\.zip$/i.test(e.nome)) return tratarZip(e.nome, e.dados, base(e.nome), 0);
        if (/\.xml$/i.test(e.nome)) {
          var txt = typeof e.dados.text === 'function' ? e.dados.text() : Promise.resolve(new TextDecoder().decode(e.dados));
          return txt.then(function (t) { tratarXml(e.nome, t, base(e.nome), ''); });
        }
        avisos.push('Arquivo ignorado: ' + base(e.nome) + ' (só .zip e .xml).');
      });
    }, Promise.resolve()).then(function () {
      Object.keys(rels).forEach(function (k) {
        var r = rels[k];
        if (!r.zip && !r.xmlGrandeSolto) avisos.push('O relatório ' + k + ' veio só com as faturas do dia, sem o Relatório GD (XML grande). Baixe de novo o arquivo desse gerador.');
      });
      return { relatorios: rels, avisos: avisos };
    });
  }

  /** Junta com a lista de geradores: [{gerador, rels:[...]}] + geradores sem arquivo + relatórios sem gerador na lista */
  function conferir(org, geradores) {
    var porInst = {}; (geradores || []).forEach(function (g) { porInst[g.inst] = { g: g, rels: [] }; });
    var fora = [];
    Object.keys(org.relatorios).sort().forEach(function (k) {
      var r = org.relatorios[k];
      if (r.inst && porInst[r.inst]) porInst[r.inst].rels.push(r);
      else fora.push(r);
    });
    return {
      itens: (geradores || []).map(function (g) { return porInst[g.inst]; }),
      fora: fora
    };
  }

  /** Lista de arquivos da pasta montada: [{ caminho: 'ger/rel/nome', dados }] */
  function arquivosDaPasta(conf, JSZip) {
    var lista = [], tarefas = [];
    function add(ger, r) {
      var pg = nomePasta(ger) + '/' + r.rel + '/';
      if (r.zip) lista.push({ caminho: pg + r.rel + '.zip', dados: r.zip.dados });
      else if (r.xmlGrandeSolto) {
        var z = new JSZip(); z.file(r.xmlGrandeSolto.nome, r.xmlGrandeSolto.texto);
        var item = { caminho: pg + r.rel + '.zip', dados: null }; lista.push(item);
        tarefas.push(z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }).then(function (b) { item.dados = b; }));
      }
      Object.keys(r.pequenos).sort().forEach(function (n) { lista.push({ caminho: pg + n, dados: r.pequenos[n] }); });
    }
    conf.itens.forEach(function (it) { if (it) it.rels.forEach(function (r) { add(it.g.inst + ' - ' + it.g.nome, r); }); });
    conf.fora.forEach(function (r) { add((r.inst || 'sem instalação') + ' - Gerador fora da lista', r); });
    return Promise.all(tarefas).then(function () { return lista; });
  }

  var api = { lerGeradores: lerGeradores, organizar: organizar, conferir: conferir, arquivosDaPasta: arquivosDaPasta, nomePasta: nomePasta };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.AuditoriaXMLPasta = api;
})(this);
