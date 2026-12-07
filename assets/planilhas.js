/**
 * Leitura das planilhas enviadas e geração das planilhas novas (.xlsx com cores),
 * tudo dentro do navegador.
 */
(function (raiz) {
  'use strict';
  var R = raiz.Regras || require('./regras.js');
  var X = raiz.XLSX || require('./vendor/xlsx.bundle.js');

  var COR_CABECALHO = '1F4E79';
  var BORDA = { style: 'thin', color: { rgb: 'D9DEE5' } };

  /* ---------- relatórios do sistema Origem (WeGen e SmartBen) ----------
   * O Origem exporta ".xls" que na verdade são XML (<DocumentElement><Set>…</Set></DocumentElement>).
   * Aqui viram uma planilha normal com os nomes de coluna que o resto da plataforma já entende (os mesmos da WattWise). */
  var ABREV_MES = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
  function dataBr(v) { var m = /^(\d{4})[\/\-](\d{2})[\/\-](\d{2})/.exec(v || ''); return m ? m[3] + '/' + m[2] + '/' + m[1] : (v || ''); }
  function numero(v) { var n = Number(String(v || '').replace(',', '.')); return v === '' || v == null || isNaN(n) ? (v || '') : n; }
  function mesRef(v) { var c = R.mesDaCelula(v); if (!c) return v || ''; var p = c.split('-'); return ABREV_MES[Number(p[1]) - 1] + '/' + p[0]; }
  function soDigitos(v) { return String(v || '').replace(/^'+/, '').trim(); }
  var STATUS_GERADOR_ATIVO = /^(conectado|em processo de desconexao)$/;
  // tipo: [nome da aba, [[tag, coluna, conversão]]]; o tipo é reconhecido pelas tags que só ele tem
  var ORIGEM = {
    faturas: { marca: ['idconta', 'referente'], aba: 'Faturas', cols: [
      ['idconta', 'ID conta'], ['titularconta', 'Cliente'], ['cpfcnpj', 'CPF/CNPJ'], ['numinstalacao', 'Instalação', soDigitos],
      ['unidadeconsumidora', 'Unidade consumidora', soDigitos], ['referente', 'Mês Referencia', mesRef], ['statuscontausina', 'Status da fatura'],
      ['descusina', 'Usina'], ['siglausina', 'Sigla da usina'], ['totalkwh', 'Total consumo (kWh)', numero], ['energiainjetada', 'Injeção cooperativa (kWh)', numero],
      ['rateiototalroi', 'Valor do boleto', numero], ['datavencimento', 'Data vencimento', dataBr], ['datagerada', 'Data em que foi gerada', dataBr],
      ['gatewaypgto', 'Gateway de pagamento'], ['prefrecebimento', 'Preferência de recebimento'], ['nomecaptador', 'Captador'],
      ['telefone', 'Telefone'], ['email', 'E-mail'], ['flagemailfaturaenviado', 'E-mail da fatura enviado'], ['refaturado', 'Refaturado']] },
    contratos: { marca: ['idcontrato', 'statuscontrato'], aba: 'Contratos', cols: [
      ['idcontrato', 'ID contrato'], ['titularconta', 'Titular'], ['cpf', 'CPF/CNPJ'], ['numinstalacao', 'Número instalação', soDigitos],
      ['unidadeconsumidora', 'Unidade consumidora', soDigitos], ['statuscontrato', 'Status contrato'], ['dataassinatura', 'Data de assinatura', dataBr],
      ['nomeusina', 'Nome usina'], ['usinaanterior', 'Usina anterior', function (v) { return String(v || '').trim(); }], ['percentualdesconto', 'Percentual de desconto', numero],
      ['kwh', 'kWh contratado', numero], ['valorcontrato', 'Valor do contrato', numero], ['cidade', 'Cidade'], ['uf', 'UF'],
      ['dataenvioassinatura', 'Data de envio para assinatura', dataBr], ['datageracao', 'Data de geração', dataBr], ['datamodificacao', 'Data de modificação', dataBr],
      ['gatewaypgto', 'Gateway de pagamento'], ['datapreffatura', 'Data preferencial da fatura'], ['nomeparceiro', 'Parceiro'], ['parceiromaster', 'Parceiro master'],
      ['apoioparceiro', 'Apoio do parceiro'], ['backoffice', 'Backoffice'], ['responsavelcnpj', 'Responsável (CNPJ)'],
      ['emailrecebeconta', 'E-mail que recebe a conta'], ['whatsapprecebeconta', 'WhatsApp que recebe a conta'], ['telefone', 'Telefone'],
      ['idparceiro', 'ID parceiro'], ['apelidoparceiro', 'Apelido do parceiro'], ['idparceiromaster', 'ID parceiro master']] },
    usinas: { marca: ['nomeusina', 'kwhalvo'], aba: 'Geradores', cols: [
      ['nomeusina', 'Gerador'], ['instalacao', 'Número instalação', soDigitos], ['sigla', 'Sigla'], ['statuscontrato', 'Status'],
      ['razaosocial', 'Razão social'], ['cnpj', 'CNPJ'], ['tipoconexao', 'Tipo de conexão'], ['responsavel', 'Responsável'],
      ['emailresponsavel', 'E-mail do responsável'], ['telefoneresponsavel', 'Telefone do responsável'], ['kwhalvo', 'kWh alvo', numero],
      ['kwhmedia', 'kWh média', numero], ['desctarifa', 'Desconto tarifa (%)', numero], ['custor$', 'Custo (R$)', numero],
      ['dataconexao', 'Data de conexão'], ['termino', 'Término'], ['dadospagamento', 'Dados de pagamento'], ['id', 'ID usina']] }
  };
  function desescapar(t) {
    return t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(Number(n)); })
      .replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCharCode(parseInt(n, 16)); }).replace(/&amp;/g, '&');
  }
  function tagOrigem(t) { return t.replace(/_x([0-9a-f]{4})_/gi, function (m, h) { return String.fromCharCode(parseInt(h, 16)); }).toLowerCase(); }
  /** Linhas do XML do Origem: [{ tag: valor }] ou null se não for esse formato. */
  function linhasOrigem(buffer) {
    var bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    var ini = new TextDecoder('utf-8').decode(bytes.subarray(0, 400)).replace(/^﻿/, '');
    if (!/^\s*<\?xml/.test(ini) || !/<DocumentElement[\s>]/.test(ini)) return null;
    var txt = new TextDecoder('utf-8').decode(bytes), out = [], re = /<Set>([\s\S]*?)<\/Set>/g, m;
    while ((m = re.exec(txt))) {
      var o = {}, rc = /<([A-Za-z_][\w.\-]*)>([\s\S]*?)<\/\1>/g, c;
      while ((c = rc.exec(m[1]))) o[tagOrigem(c[1])] = desescapar(c[2]).trim();
      out.push(o);
    }
    return out;
  }
  /** Mês sugerido das faturas: o mais recente com pelo menos 50 faturas (ou o que tem mais faturas). */
  function mesSugerido(linhas) {
    var n = {}; linhas.forEach(function (l) { var c = R.mesDaCelula(l.referente); if (c) n[c] = (n[c] || 0) + 1; });
    var ks = Object.keys(n).sort(), bons = ks.filter(function (k) { return n[k] >= 50; });
    if (bons.length) return bons[bons.length - 1];
    return ks.sort(function (a, b) { return n[b] - n[a]; })[0] || null;
  }
  function livroOrigem(buffer) {
    var L = linhasOrigem(buffer); if (!L) return null;
    var tags = {}; L.slice(0, 50).forEach(function (l) { Object.keys(l).forEach(function (k) { tags[k] = 1; }); });
    var tipo = Object.keys(ORIGEM).filter(function (t) { return ORIGEM[t].marca.every(function (k) { return tags[k]; }); })[0];
    if (!tipo) throw new Error('Esse arquivo do Origem não é um dos relatórios conhecidos (ContasFaturadas, RelatorioAdmin-Contrato ou RelatorioUsinas).');
    var def = ORIGEM[tipo], usadas = {};
    def.cols.forEach(function (c) { usadas[c[0]] = 1; });
    var extras = Object.keys(tags).filter(function (k) { return !usadas[k]; }); // coluna nova que o Origem passar a mandar
    var linhas = L;
    if (tipo === 'usinas') linhas = L.filter(function (l) { return /^\d{9,}$/.test(soDigitos(l.instalacao)) && !/^9+$/.test(soDigitos(l.instalacao)) && STATUS_GERADOR_ATIVO.test(R.normalizar(l.statuscontrato)); });
    var cab = def.cols.map(function (c) { return c[1]; }).concat(extras);
    var aoa = [cab].concat(linhas.map(function (l) {
      return def.cols.map(function (c) { var v = l[c[0]] == null ? '' : l[c[0]]; return c[2] ? c[2](v) : v; }).concat(extras.map(function (k) { return l[k] == null ? '' : l[k]; }));
    }));
    var wb = X.utils.book_new(), ws = X.utils.aoa_to_sheet(aoa);
    ws['!cols'] = cab.map(function (h) { return { wch: Math.min(40, Math.max(12, String(h).length + 3)) }; });
    X.utils.book_append_sheet(wb, ws, def.aba);
    wb.origem = tipo;
    if (tipo === 'faturas') wb.mesSugerido = mesSugerido(L);
    return wb;
  }

  /** Lê o arquivo enviado (.xlsx, .xls, .ods ou .csv; também os relatórios XML do Origem). */
  function lerArquivo(nome, buffer) {
    var o = livroOrigem(buffer);
    if (o) return o;
    if (/\.csv$/i.test(nome)) {
      var txt = new TextDecoder('utf-8').decode(buffer);
      var sep = (txt.split('\n')[0].match(/;/g) || []).length > (txt.split('\n')[0].match(/,/g) || []).length ? ';' : ',';
      return X.read(txt, { type: 'string', raw: true, FS: sep });
    }
    return X.read(buffer, { type: 'array', cellDates: true });
  }

  function dadosDaAba(wb, nome) {
    var ws = wb.Sheets[nome];
    if (!ws || !ws['!ref']) return { cab: [], linhas: [] };
    var aoa = X.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    var r0 = X.utils.decode_range(ws['!ref']).s.r;
    var cab = (aoa[0] || []).map(function (c) { return String(c == null ? '' : c).trim(); });
    while (cab.length && !cab[cab.length - 1]) cab.pop();
    var w = cab.length, linhas = [], indices = [];
    for (var i = 1; i < aoa.length; i++) {
      var l = aoa[i] || [];
      if (!l.some(function (c) { return c !== '' && c != null && String(c).trim() !== ''; })) continue;
      l = l.slice(0, w);
      while (l.length < w) l.push('');
      linhas.push(l);
      indices.push(r0 + i); // linha real na planilha (0 = cabeçalho)
    }
    return { cab: cab, linhas: linhas, indices: indices };
  }

  function estiloCabecalho() {
    return { fill: { patternType: 'solid', fgColor: { rgb: COR_CABECALHO } },
      font: { bold: true, color: { rgb: 'FFFFFF' } }, alignment: { vertical: 'center' },
      border: { top: BORDA, bottom: BORDA, left: BORDA, right: BORDA } };
  }

  /** Deixa CPF/CNPJ completos e instalação / unidade consumidora como texto, para nada se perder. */
  function normalizarCodigos(cab, linhas) {
    var docs = [], codigos = [];
    cab.forEach(function (h, i) {
      var n = R.normalizar(h);
      if (/cpf|cnpj/.test(n)) docs.push(i);
      else if (/instala|unid.*consum|unidade\s*consumidora|^uc$/.test(n)) codigos.push(i);
    });
    if (!docs.length && !codigos.length) return linhas;
    return linhas.map(function (l) {
      var c = l.slice();
      docs.forEach(function (i) { if (c[i] !== '' && c[i] != null) c[i] = R.corrigirDocumento(c[i]); });
      codigos.forEach(function (i) { if (c[i] !== '' && c[i] != null) c[i] = R.codigoTexto(c[i]); });
      return c;
    });
  }

  function abaDeDados(cab, linhas, cores) {
    linhas = normalizarCodigos(cab, linhas);
    var ws = X.utils.aoa_to_sheet([cab].concat(linhas), { cellDates: true });
    var nLin = linhas.length + 1, nCol = cab.length;
    for (var r = 0; r < nLin; r++) {
      for (var c = 0; c < nCol; c++) {
        var end = X.utils.encode_cell({ r: r, c: c });
        var cel = ws[end];
        if (!cel) { if (r === 0 || cores) { cel = ws[end] = { t: 's', v: '' }; } else continue; }
        if (r === 0) { cel.s = estiloCabecalho(); continue; }
        if (cel.t === 'd') cel.z = 'dd/mm/yyyy';
        if (cel.t === 'n' && Number.isInteger(cel.v) && Math.abs(cel.v) >= 1e10) cel.z = '0';
        if (cores) {
          cel.s = { fill: { patternType: 'solid', fgColor: { rgb: cores[r - 1] } },
            border: { top: BORDA, bottom: BORDA, left: BORDA, right: BORDA } };
        }
      }
    }
    ws['!ref'] = X.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(nLin - 1, 0), c: Math.max(nCol - 1, 0) } });
    ws['!autofilter'] = { ref: ws['!ref'] };
    ws['!freeze'] = 1; // cabeçalho fixo ao rolar
    ws['!cols'] = cab.map(function (h) { return { wch: Math.min(38, Math.max(12, String(h).length + 3)) }; });
    return ws;
  }

  function abaSimples(cab, linhas) {
    var ws = X.utils.aoa_to_sheet([cab].concat(linhas));
    cab.forEach(function (h, c) { ws[X.utils.encode_cell({ r: 0, c: c })].s = estiloCabecalho(); });
    ws['!freeze'] = 1;
    ws['!cols'] = cab.map(function (h, c) {
      var max = String(h).length;
      linhas.forEach(function (l) { max = Math.max(max, String(l[c] == null ? '' : l[c]).length); });
      return { wch: Math.min(70, max + 2) };
    });
    return ws;
  }

  function gravar(wb) {
    return new Uint8Array(X.write(wb, { bookType: 'xlsx', type: 'array', compression: true, cellDates: false }));
  }

  /** ABA 1: gera "Faturas Pendentes – <Mês> – gerada em <data>". */
  /** Da planilha de contratos: instalação -> { assinatura, status } (para a aba Pendentes). */
  function datasDosContratos(cwb) {
    if (!cwb) return null;
    var melhor = null;
    cwb.SheetNames.forEach(function (n) {
      var d = dadosDaAba(cwb, n);
      var ci = R.coluna(d.cab, [/numero\s*(da\s*)?instala/, /^instalacao$/, /instala/]), ca = R.coluna(d.cab, [/data de assinatura/, /assinatura/]);
      if (ci < 0 || ca < 0) return;
      if (!melhor || d.linhas.length > melhor.d.linhas.length) melhor = { d: d, ci: ci, ca: ca, cs: R.coluna(d.cab, [/^status contrato/, /situacao contrato/]), cv: R.coluna(d.cab, [/dia de vencimento/]) };
    });
    if (!melhor) throw new Error('Não encontrei as colunas "Número instalação" e "Data de assinatura" na planilha de contratos.');
    var mapa = {};
    melhor.d.linhas.forEach(function (l) {
      var k = R.chaveInstalacao(l[melhor.ci]); if (!k) return;
      var v = l[melhor.ca], txt = v instanceof Date ? ('0' + v.getDate()).slice(-2) + '/' + ('0' + (v.getMonth() + 1)).slice(-2) + '/' + v.getFullYear() : String(v == null ? '' : v).trim();
      var ant = mapa[k];
      if (!ant || (/n[aã]o\s*assinad/i.test(ant.assinatura) && !/n[aã]o\s*assinad/i.test(txt))) mapa[k] = { assinatura: txt, status: melhor.cs >= 0 ? String(l[melhor.cs] || '') : '', venc: melhor.cv >= 0 ? String(l[melhor.cv] == null ? '' : l[melhor.cv]) : '' };
    });
    return mapa;
  }

  function gerarFaturas(wb, mes, quando, contratosWb) {
    var nomeAba = R.abaFaturas(wb.SheetNames, null);
    var d = dadosDaAba(wb, nomeAba);
    var dc = datasDosContratos(contratosWb);
    // Faturas sem a coluna de status do contrato (ex.: Origem): o status vem da planilha de contratos, para os desconectados ficarem de fora igual na WattWise
    if (dc && !R.colunasStatus(d.cab).length) {
      var ciS = R.coluna(d.cab, [/^instalacao$/, /instala/]);
      if (ciS >= 0) {
        d.cab = d.cab.concat(['Status Contrato Atual']);
        d.linhas = d.linhas.map(function (l) { var c = dc[R.chaveInstalacao(l[ciS])]; return l.concat([c ? c.status : '']); });
      }
    }
    var f = R.filtrarUltimosMeses(d.cab, d.linhas, d.indices, mes.chave);
    if (!f.linhas.length) throw new Error('A planilha de faturas não tem faturas de ' + f.janela.map(R.rotuloMes).join(', ') + '.');
    var st = R.filtrarStatus(d.cab, f.linhas, f.indices); // desconectados e inativos ficam de fora
    f.linhas = st.linhas; f.indices = st.indices;
    var a = R.analisarFaturas(d.cab, f.linhas, mes.chave);
    var atual = { n: null, total: a.total, comFatura: a.comFatura, pendentes: a.pendentes, linhas: f.linhas.length, removidas: f.removidas,
      desconsiderados: st.instalacoes };
    var meses = f.janela.map(R.rotuloMes).join(', ');

    var out = X.utils.book_new();
    X.utils.book_append_sheet(out, abaSimples(['Gerada em', 'Meses considerados', 'Linhas (faturas)', 'Instalações', 'Com fatura de ' + mes.rotulo, 'Sem fatura (gerar)', 'Linhas de outros meses (fora do filtro)', 'Desconectados/inativos (desconsiderados)'],
      [[quando.texto, meses, atual.linhas, atual.total, atual.comFatura, atual.pendentes.length, atual.removidas, st.instalacoes]]), 'Resumo');
    X.utils.book_append_sheet(out, abaDeDados(d.cab, f.linhas, a.cores), 'Faturas');
    X.utils.book_append_sheet(out, dc
      ? abaSimples(['Instalação', 'Cliente', 'CPF/CNPJ', 'Data de assinatura', 'Status contrato', 'Dia de vencimento do boleto', 'Detalhes'],
        a.pendentes.map(function (p) { var c = dc[R.chaveInstalacao(p.instalacao)] || {}; return [p.instalacao, p.cliente, p.cpfCnpj, c.assinatura || 'Sem contrato na planilha', c.status || '', c.venc || '', p.info]; }))
      : abaSimples(['Instalação', 'Cliente', 'CPF/CNPJ', 'Detalhes'], a.pendentes.map(function (p) { return [p.instalacao, p.cliente, p.cpfCnpj, p.info]; })), 'Pendentes');
    return { nomeGerado: 'Faturas Pendentes' + ((window.FC && window.FC.sufixo) || '') + ' – ' + mes.rotulo + ' – gerada em ' + quando.nome, bytes: gravar(out), semanas: [atual], abaOrigem: nomeAba };
  }

  /** ABA 2: gera "Contratos sem Faturas – <Mês> – gerada em <data>". */
  function gerarContratos(wb, mes, quando) {
    var par = R.abaContratos(wb.SheetNames, null);
    var c = dadosDaAba(wb, par.c), f = dadosDaAba(wb, par.f);
    var stC = R.filtrarStatus(c.cab, c.linhas);
    var desconsiderados = stC.removidas;
    c.linhas = stC.linhas; // contratos desconectados ou inativos não entram na conferência
    var a = R.analisarContratos(c.cab, c.linhas, f.cab, f.linhas, mes.chave, par.c);
    var linhas = a.indices.map(function (i) { return c.linhas[i]; });
    var atual = { n: null, total: a.total, comFatura: a.comFatura, pendentes: a.pendentes, faturasDoMes: a.faturasDoMes, desconsiderados: desconsiderados };

    var out = X.utils.book_new();
    X.utils.book_append_sheet(out, abaSimples(['Gerada em', 'Contratos vinculados', 'Com fatura de ' + mes.rotulo, 'Sem fatura', 'Faturas de ' + mes.rotulo + ' no gateway', 'Desconectados/inativos (desconsiderados)'],
      [[quando.texto, atual.total, atual.comFatura, atual.pendentes.length, atual.faturasDoMes, desconsiderados]]), 'Resumo');
    X.utils.book_append_sheet(out, abaDeDados(c.cab, linhas, null), 'Contratos sem fatura');
    return { nomeGerado: 'Contratos sem Faturas' + ((window.FC && window.FC.sufixo) || '') + ' – ' + mes.rotulo + ' – gerada em ' + quando.nome, bytes: gravar(out), semanas: [atual], abaOrigem: par.c + ' + ' + par.f };
  }

  /** Data e hora da geração: texto para a planilha ("02/12/2026 13:33") e para o nome do arquivo ("02-12-2026 13h33"). */
  function quandoDe(d) {
    d = d || new Date();
    var p = function (n) { return ('0' + n).slice(-2); };
    var dia = p(d.getDate()) + '/' + p(d.getMonth() + 1) + '/' + d.getFullYear(), hora = p(d.getHours()) + ':' + p(d.getMinutes());
    return { texto: dia + ' ' + hora, nome: dia.replace(/\//g, '-') + ' ' + hora.replace(':', 'h') };
  }

  /**
   * Processa uma planilha já aberta. "nome" é o nome do arquivo ou o título da planilha do Google (de onde sai o mês).
   * "semana" é a semana do envio (pela data, ou a escolhida); "anteriores" são as planilhas geradas das semanas anteriores.
   */
  function processarLivro(aba, nome, wb, quando, contratosWb) {
    var mes = R.mesDoNome(nome);
    if (!mes) throw new Error('Não identifiquei o mês no nome "' + nome + '". O nome da planilha precisa ter o mês e o ano, por exemplo "OUT 2026".');
    quando = quando && quando.texto ? quando : quandoDe(quando);
    var r = aba === 'faturas' ? gerarFaturas(wb, mes, quando, contratosWb) : gerarContratos(wb, mes, quando);
    r.mes = mes; r.quando = quando;
    return r;
  }

  /** Processa o arquivo enviado. */
  function processar(aba, nomeArquivo, buffer, quando, contratosWb) {
    return processarLivro(aba, nomeArquivo, lerArquivo(nomeArquivo, buffer), quando, contratosWb);
  }

  /** Monta uma planilha a partir das abas lidas do Google (cópia fiel, guardada como "planilha enviada"). */
  function livroDeAbas(nomes, abas) {
    var wb = X.utils.book_new();
    nomes.forEach(function (n) {
      var ws = X.utils.aoa_to_sheet(abas[n] && abas[n].length ? abas[n] : [[]]);
      X.utils.book_append_sheet(wb, ws, n.slice(0, 31));
    });
    return wb;
  }

  var api = { processar: processar, processarLivro: processarLivro, livroDeAbas: livroDeAbas, gravar: gravar,
    lerArquivo: lerArquivo, livroOrigem: livroOrigem, dadosDaAba: dadosDaAba, quandoDe: quandoDe };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.Planilhas = api;
})(this);
