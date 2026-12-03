/**
 * Auditoria XML — injeção de energia CEMIG (lógica, sem tela).
 *
 * Para cada contrato da planilha de Contratos Pendentes do mês (linhas "Contrato sem faturas"),
 * procura a instalação nos XMLs da CEMIG de todos os geradores:
 *   - XML grande: Relatório GD (dentro do zip de cada gerador), uma linha por instalação × período × posto.
 *   - XMLs pequenos: faturas emitidas em cada dia (<relatório>_AAAAMMDD.xml).
 * O mês vale sempre pelo PERÍODO DE USO do Relatório GD: mês de referência (ex.: OUT/2026 = uso 2026/10)
 * e o mês seguinte (NOV/2026 = uso 2026/11).
 *
 * Classificação (cor das colunas novas):
 *   1 verde    – teve injeção no mês de referência e no seguinte
 *   2 azul     – não teve no mês de referência, teve no seguinte
 *   3 amarelo  – não teve em nenhum dos dois, mas aparece no rateio em outros meses (com justificativa)
 *   4 vermelho – não aparece em nenhum mês, em nenhum XML
 */
(function (raiz) {
  'use strict';

  var ABREV = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'];
  var NOMES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];

  /* ---------------- meses ---------------- */
  function proximoMes(chave) { // '2026-10' -> '2026-11'
    var p = chave.split('-').map(Number), a = p[0], m = p[1] + 1;
    if (m > 12) { m = 1; a++; }
    return a + '-' + ('0' + m).slice(-2);
  }
  function usoDe(chave) { return chave.replace('-', '/'); }              // '2026-10' -> '2026/10'
  function rotCurto(chave) { var p = chave.split('-'); return ABREV[Number(p[1]) - 1] + '/' + p[0]; } // OUT/2026
  function rotLongo(chave) { var p = chave.split('-'); return NOMES[Number(p[1]) - 1] + ' de ' + p[0]; }
  /** Mês escrito no nome de um arquivo/planilha: "… OUT 2026", "out/26", "10-2026". */
  function mesDoTexto(t) {
    var s = String(t || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/_/g, ' ');
    var m = /\b(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)[A-Z]*[\s._\/-]*(20\d{2}|\d{2})\b/.exec(s);
    if (m) return (m[2].length === 2 ? '20' + m[2] : m[2]) + '-' + ('0' + (ABREV.indexOf(m[1]) + 1)).slice(-2);
    m = /\b(0?[1-9]|1[0-2])[\s._\/-](20\d{2})\b/.exec(s);
    if (m) return m[2] + '-' + ('0' + Number(m[1])).slice(-2);
    return null;
  }

  /* ---------------- números e textos ---------------- */
  function digitos(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }
  function num(v) {
    var s = String(v == null ? '' : v).trim();
    if (!s) return 0;
    if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
    var n = Number(s);
    return isNaN(n) ? 0 : n;
  }
  /** Números das faturas (XMLs pequenos) vêm no formato brasileiro: ponto = milhar, vírgula = decimal ("1.125" = 1125; "-701,57"). */
  function numBR(v) {
    var t = String(v == null ? '' : v).trim();
    if (!t) return 0;
    var n = Number(t.replace(/\./g, '').replace(',', '.'));
    return isNaN(n) ? 0 : n;
  }
  function r2(n) { return Math.round(n * 100) / 100; }
  function br(n) { return Number(n).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function norm(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
  function tag(bloco, t) { var m = new RegExp('<' + t + '>([^<]*)<').exec(bloco); return m ? m[1] : ''; }
  function nomeGerador(pasta) { var i = pasta.indexOf(' - '); return i >= 0 ? pasta.slice(i + 3) : pasta; }
  function dataOrd(d) { var m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d || ''); return m ? m[3] + m[2] + m[1] : ''; }

  /* ---------------- leitura dos XMLs ---------------- */
  function tipoXml(texto) {
    var ini = texto.slice(0, 400);
    if (/<Relatorio_gd/i.test(ini)) return 'grande';
    if (/<faturas/i.test(ini)) return 'pequeno';
    return '';
  }

  /** XML grande (Relatório GD). `quer(inst, ucDigitos)` decide quais linhas guardar. */
  function lerRelatorioGD(texto, quer) {
    var out = [], re = /<Linha>([\s\S]*?)<\/Linha>/g, m;
    while ((m = re.exec(texto))) {
      var l = m[1], inst = tag(l, 'Instalacao'), uc = digitos(tag(l, 'Numero_uc'));
      if (quer && !quer(inst, uc)) continue;
      out.push({ inst: inst, uc: uc, per: tag(l, 'Periodo'), uso: tag(l, 'Periodo_uso'), mod: tag(l, 'Modalidade'),
        quota: tag(l, 'Quota'), posto: tag(l, 'Posto_horario'), comp: num(tag(l, 'Qtd_compensacao')), cons: num(tag(l, 'Qtd_consumo')), salAnt: num(tag(l, 'Qtd_saldo_ant')),
        rec: num(tag(l, 'Qtd_recebimento')), sal: num(tag(l, 'Qtd_saldo_atual')) });
    }
    return out;
  }

  /** XMLs pequenos (faturas do dia). */
  function lerFaturas(texto, quer) {
    var out = [], re = /<Fatura_\w+>([\s\S]*?)<\/Fatura_\w+>/g, m;
    while ((m = re.exec(texto))) {
      var f = m[1], inst = tag(f, 'DGV_INSTALACAO'), uc = digitos(tag(f, 'DGV_NUMERO_UC'));
      if (quer && !quer(inst, uc)) continue;
      var kwh = 0, rs = 0, ri = /<DGV_TEXTO_ITEM>([^<]*)<\/DGV_TEXTO_ITEM><DGV_QUANT>([^<]*)<\/DGV_QUANT><DGV_PRECO>[^<]*<\/DGV_PRECO><DGV_VALOR>([^<]*)</g, it;
      while ((it = ri.exec(f))) if (/compensada/i.test(it[1])) { kwh += numBR(it[2]); rs += numBR(it[3]); }
      out.push({ inst: inst, uc: uc, mes: tag(f, 'DGV_MES_CONTA'), venc: tag(f, 'DGV_DT_VENC'), emis: tag(f, 'DGV_EMISSAO'),
        tot: numBR(tag(f, 'DGV_TOTAL_FINAL')), nf: tag(f, 'DGV_NOTA_FISCAL'), kwh: r2(kwh), rs: r2(Math.abs(rs)), consumo: numBR(tag(f, 'DGV_CONSUMO_01')) });
    }
    return out;
  }

  /* ---------------- planilha de contratos ---------------- */
  /** matriz = linhas da aba (a primeira com "Instalação" é o cabeçalho). */
  function interpretarPlanilha(matriz) {
    var h = -1;
    for (var i = 0; i < Math.min(matriz.length, 20); i++) {
      if ((matriz[i] || []).some(function (c) { return /^instala|^(n|numero|no|nº)\.?\s*(da\s*)?instala/.test(norm(c)); })) { h = i; break; }
    }
    if (h < 0) return null;
    var cab = (matriz[h] || []).map(function (c) { return c == null ? '' : String(c); });
    while (cab.length && !cab[cab.length - 1]) cab.pop();
    // auditoria já gerada: a coluna A é a Legenda 3 – tira para ficar só com as colunas originais
    var ini = /^legenda 3/.test(norm(cab[0])) ? 1 : 0;
    if (ini) { cab = cab.slice(1); matriz = matriz.map(function (l, i) { return i < h ? l : (l || []).slice(1); }); }
    var gerCol = /^fatura gerada manual/.test(norm(cab[0])) ? 0 : -1; // coluna B da auditoria de faturas (caixa ☐/☑)
    var revCol = -1; cab.forEach(function (c, i) { if (/^revisao/.test(norm(c))) revCol = i; });
    // planilha que já passou por uma Auditoria XML: ignora as colunas da auditoria antiga (a partir de "Classificação" + "Justificativa")
    for (var k = 0; k < cab.length - 1; k++) {
      if (norm(cab[k]) === 'classificacao' && norm(cab[k + 1]) === 'justificativa') { cab = cab.slice(0, k); break; }
    }
    function col(teste) { for (var c = 0; c < cab.length; c++) if (teste(norm(cab[c]))) return c; return -1; }
    var idx = {
      inst: (function () { var c = col(function (n) { return /^instala/.test(n); }); return c >= 0 ? c : col(function (n) { return /^(n|numero|no|nº)\.?\s*(da\s*)?instala/.test(n); }); })(),
      uc: col(function (n) { return n === 'uc' || /unidade consumidora/.test(n); }),
      nome: col(function (n) { return /nome|titular/.test(n); }),
      mesRef: col(function (n) { return /mes de refer/.test(n); }),
      status: col(function (n) { return /status/.test(n); }),
      usina: col(function (n) { return /usina/.test(n); }),
      assin: col(function (n) { return /data de assinatura|^assinatura/.test(n); }),
      venc: col(function (n) { return /dia de vencimento/.test(n); })
    };
    var linhas = matriz.slice(h + 1).filter(function (l) { return (l || []).some(function (c) { return c != null && String(c).trim() !== ''; }); })
      .map(function (l) { var r = []; for (var c = 0; c < cab.length; c++) r.push(l[c] == null ? '' : l[c]); return r; });
    if (revCol >= 0) { cab.splice(revCol, 1); linhas.forEach(function (l) { l.splice(revCol, 1); }); }
    var geradas = null;
    if (gerCol === 0) {
      geradas = {}; cab.shift(); Object.keys(idx).forEach(function (k) { if (idx[k] >= 0) idx[k]--; });
      linhas.forEach(function (l) { var v = String(l.shift() || ''); if (/☑|^\s*gerada/i.test(v)) { var k = chaveLinha({ idx: idx }, l); if (k) geradas[k] = 1; } });
    }
    return { cab: cab, linhas: linhas, idx: idx, geradas: geradas };
  }

  /* ---------------- auditoria revisada: junta a planilha nova com a auditoria anterior ---------------- */
  var REV = { cont: 'Continua (já estava na auditoria anterior)', novo: 'Novo (não estava na auditoria anterior)', ant: 'Só na auditoria anterior (não está na planilha nova)' };
  function chaveLinha(plan, l) { var i = digitos(plan.idx.inst >= 0 ? l[plan.idx.inst] : ''); return i ? 'i' + i : (digitos(plan.idx.uc >= 0 ? l[plan.idx.uc] : '') ? 'u' + digitos(l[plan.idx.uc]) : ''); }
  /** Linhas da planilha nova + as da auditoria anterior que não estão nela; coluna "Revisão" no fim. */
  function mesclarRevisao(novo, ant) {
    var naAnt = {}, naNova = {};
    ant.linhas.forEach(function (l) { var k = chaveLinha(ant, l); if (k) naAnt[k] = 1; });
    var cab = novo.cab.concat(['Revisão (comparado com a auditoria anterior)']), cont = { cont: 0, novo: 0, ant: 0 };
    var linhas = novo.linhas.map(function (l) {
      var k = chaveLinha(novo, l); if (k) naNova[k] = 1;
      var t = k && naAnt[k] ? 'cont' : 'novo'; cont[t]++;
      return l.concat([REV[t]]);
    });
    var mapa = novo.cab.map(function (h) { var n = norm(h); for (var c = 0; c < ant.cab.length; c++) if (norm(ant.cab[c]) === n) return c; return -1; });
    ant.linhas.forEach(function (l) {
      var k = chaveLinha(ant, l); if (!k || naNova[k]) return;
      naNova[k] = 1; cont.ant++;
      linhas.push(mapa.map(function (c) { return c >= 0 ? l[c] : ''; }).concat([REV.ant]));
    });
    var geradas = {}; [ant.geradas, novo.geradas].forEach(function (g) { if (g) Object.keys(g).forEach(function (k) { geradas[k] = 1; }); });
    return { cab: cab, linhas: linhas, idx: novo.idx, revisao: cont, geradas: geradas };
  }
  function eSemFatura(plan, linha) { return plan.idx.mesRef < 0 || norm(linha[plan.idx.mesRef]) === 'contrato sem faturas'; }

  /* ---------------- auditoria ---------------- */
  var CL = {
    verde: { cor: 'C6EFCE', n: 1 }, azul: { cor: 'BDD7EE', n: 2 }, amarelo: { cor: 'FFEB9C', n: 3 }, vermelho: { cor: 'FFC7CE', n: 4 }
  };
  /** Legenda 2 (fatura no sistema da empresa) – mesmas cores da planilha de Faturas Pendentes. a = mês de referência, b = mês seguinte (ex.: OUT/2026, NOV/2026). */
  function LEGENDA2(a, b) {
    if (!b) return [ // Faturas Pendentes: o que fazer com a fatura que não foi gerada no mês a
      { nome: 'Verde forte', cor: '00B050', letra: 'FFFFFF', texto: 'Tem saldo de geração (na última fatura do sistema) e o XML tem a informação de ' + a + ': gerar a fatura manualmente com os valores do XML (colunas roxas) e depois abrir ouvidoria na CEMIG por não terem enviado a fatura.' },
      { nome: 'Verde fraco', cor: '99DFB9', letra: '000000', texto: 'Tem saldo de geração (na última fatura do sistema), mas o XML não tem a informação de ' + a + ': gerar a fatura manualmente com o mesmo valor do mês passado e depois abrir ouvidoria na CEMIG por não terem enviado a fatura.' },
      { nome: 'Azul', cor: '0070C0', letra: 'FFFFFF', texto: 'Sem saldo de geração no sistema, mas o XML mostra injeção ou saldo em ' + a + ': gerar a fatura manualmente com os valores do XML (colunas roxas) e depois abrir ouvidoria na CEMIG pedindo a fatura do cliente.' },
      { nome: 'Vermelho', cor: 'FF0000', letra: 'FFFFFF', texto: 'Sem saldo de geração e sem injeção em ' + a + ' no XML: não dá para gerar; abrir ouvidoria na CEMIG contestando o saldo.' }
    ];
    return [
      { nome: 'Verde', cor: '00B050', letra: 'FFFFFF', texto: 'Possui fatura em ' + a + ' e em ' + b + '.' },
      { nome: 'Amarelo forte', cor: 'FFFF00', letra: '000000', texto: 'Possui fatura só em ' + a + ' (não tem em ' + b + ') · com saldo de geração.' },
      { nome: 'Amarelo fraco', cor: 'FFFF99', letra: '000000', texto: 'Possui fatura só em ' + a + ' (não tem em ' + b + ') · sem saldo de geração.' },
      { nome: 'Azul forte', cor: '0070C0', letra: 'FFFFFF', texto: 'Possui fatura só em ' + b + ' (não tem em ' + a + ') · com saldo de geração.' },
      { nome: 'Azul fraco', cor: '99C6E6', letra: '000000', texto: 'Possui fatura só em ' + b + ' (não tem em ' + a + ') · sem saldo de geração.' },
      { nome: 'Roxo forte', cor: '7030A0', letra: 'FFFFFF', texto: 'Sem fatura em ' + b + ' · boleto de ' + a + ' cancelado · com saldo de geração. Pode receber boleto nas duas cooperativas.' },
      { nome: 'Lilás fraco', cor: 'C6ACD9', letra: '000000', texto: 'Sem fatura em ' + b + ' · boleto de ' + a + ' cancelado · sem saldo de geração. Poderia receber boleto nas duas cooperativas se surgir saldo.' },
      { nome: 'Laranja', cor: 'FFC000', letra: '000000', texto: 'Possui fatura em ' + a + ', em ' + b + ' ou nos dois, mas com a injeção errada e SEM saldo de geração: Injeção Cooperativa zerada, ou o sistema aponta "Inj. Operadora Errada", ou a injeção não cobriu o consumo. Quem ainda tem saldo de geração não entra aqui (o saldo cobre as próximas faturas), e a parte da Operadora "correta" (taxa mínima da CEMIG) não conta como falta.' },
      { nome: 'Vermelho', cor: 'FF0000', letra: 'FFFFFF', texto: 'Sem fatura em ambos os meses (' + a + ' e ' + b + ').' }
    ];
  }
  /** Legenda 3 – ouvidoria indicada (tipos de ouvidoria de clientes da plataforma Ouvidorias Cemig). */
  var LEGENDA3 = [
    { cod: '7', nome: '7 – Cadastro sem informações – já pode abrir', cor: 'F4B084', texto: 'Não aparece em nenhum XML (o cadastro na usina ainda não aparece). A CEMIG tem 60 dias úteis depois da assinatura para concluir o cadastro; a ouvidoria abre 30 dias antes desse prazo, e essa data já passou.' },
    { cod: '7', nome: '7 – Cadastro sem informações – aguardar', cor: 'FCE4D6', texto: 'Não aparece em nenhum XML, mas ainda não chegou a data de abrir (30 dias antes do fim dos 60 dias úteis depois da assinatura). Veja a coluna "Abrir a partir de".' },
    { cod: '8', nome: '8 – Atraso de injeção – já pode abrir', cor: 'F8CBAD', texto: 'Está no rateio do gerador, mas a injeção é zero e o consumo não foi compensado (ou não está no rateio nos meses auditados), e o prazo para começar a injeção (mês seguinte ao fim dos 60 dias úteis depois da assinatura) já passou.' },
    { cod: '8', nome: '8 – Atraso de injeção – aguardar o prazo', cor: 'FBE5D6', texto: 'Ainda sem injeção, mas o prazo para começar a injeção ainda não passou. Veja a coluna "Abrir a partir de".' },
    { cod: '9', nome: '9 – Injeção iniciou de forma parcial – já pode abrir', cor: 'FFE699', texto: 'A injeção começou, mas não cobriu o consumo do mês e o saldo acabou, e já passou o prazo que a CEMIG tem para regularizar (o mesmo da 8: fim do mês seguinte ao fim dos 60 dias úteis depois da assinatura). Usa o XML grande; se o gerador dele não está na pasta, usa a fatura do sistema ou a fatura da CEMIG (XML pequeno).' },
    { cod: '9', nome: '9 – Injeção iniciou de forma parcial – aguardar o prazo', cor: 'FFF2CC', texto: 'A injeção começou, mas ainda não cobre o consumo; a CEMIG ainda está no prazo para regularizar. Veja a coluna "Abrir a ouvidoria a partir de".' },
    { cod: '6', nome: '6 – Fatura da CEMIG em atraso – já pode abrir', cor: 'BDD7EE', texto: 'O cliente está no rateio, a fatura da CEMIG do mês não está nos XMLs pequenos e já chegou a data de cobrar: 3 dias antes do vencimento do boleto do cliente (dia de vencimento no mês seguinte). Só é avaliada quando os XMLs pequenos da pasta cobrem o mês inteiro, desde o dia 1º.' },
    { cod: '6', nome: '6 – Fatura da CEMIG em atraso – aguardar', cor: 'DDEBF7', texto: 'A fatura da CEMIG do mês ainda não está nos XMLs pequenos, mas ainda não chegou a data de cobrar (3 dias antes do vencimento). Veja a coluna "Abrir a partir de".' },
    { cod: '7 ou 8', nome: '7 ou 8 – conferir a data do cadastro', cor: 'F4B084', texto: 'Não aparece em nenhum XML e a planilha não tem a data de assinatura do contrato: conferir a data para saber se é a 7 ou a 8.' },
    { cod: '-', nome: 'Contrato cancelado – não abrir', cor: 'D9D9D9', texto: 'Status do contrato Cancelado ou Desconexão Solicitada: não se abre ouvidoria.' },
    { cod: '-', nome: 'Contrato não assinado', cor: 'EDEDED', texto: 'O contrato ainda não foi assinado: não há prazo correndo, então não se abre ouvidoria.' },
    { cod: '-', nome: 'Aguardando o consumo no XML', cor: 'D9D9D9', texto: 'Teve injeção, mas o consumo do mês ainda está zerado no XML (a leitura ainda não foi processada pela CEMIG). Conferir de novo com um XML mais novo.' },
    { cod: '', nome: 'Nenhuma', cor: 'E2EFDA', texto: 'O consumo do mês foi todo compensado (havia injeção ou saldo suficientes) e, quando já devia ter saído, a fatura da CEMIG do mês existe.' }
  ];
  /* ---------- datas dos prazos (mesma regra da plataforma Ouvidorias Cemig) ---------- */
  function dataDe(v) {
    if (v instanceof Date) return isNaN(v) ? null : new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === 'number' && v > 20000 && v < 80000) { var d0 = new Date(Math.round((v - 25569) * 864e5)); return new Date(d0.getUTCFullYear(), d0.getUTCMonth(), d0.getUTCDate()); }
    var m = /(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(v || ''));
    return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
  }
  function somaDias(d, n) { var x = new Date(d); x.setDate(x.getDate() + n); return x; }
  /* Dias úteis = sem sábado, domingo, feriados nacionais e feriados de Belo Horizonte (Lei municipal 11.397/2022: Sexta-feira da Paixão, Corpus Christi, Assunção de Nossa Senhora, Imaculada Conceição e Consciência Negra). */
  var FERIADOS_FIXOS = { '01-01': 'Confraternização Universal', '04-21': 'Tiradentes', '05-01': 'Dia do Trabalho', '08-15': 'Assunção de Nossa Senhora (BH)', '09-07': 'Independência',
    '10-12': 'Nossa Senhora Aparecida', '11-02': 'Finados', '11-15': 'Proclamação da República', '11-20': 'Consciência Negra', '12-08': 'Imaculada Conceição (BH)', '12-25': 'Natal' };
  var cachePascoa = {};
  function pascoa(a) { // algoritmo de Meeus/Jones/Butcher
    if (cachePascoa[a]) return cachePascoa[a];
    var b = a % 19, c = Math.floor(a / 100), d = a % 100, e = Math.floor(c / 4), f = c % 4, g = Math.floor((c + 8) / 25), h = Math.floor((c - g + 1) / 3),
      i = (19 * b + c - e - h + 15) % 30, k = Math.floor(d / 4), l = d % 4, m = (32 + 2 * f + 2 * k - i - l) % 7, n = Math.floor((b + 11 * i + 22 * m) / 451),
      mes = Math.floor((i + m - 7 * n + 114) / 31), dia = ((i + m - 7 * n + 114) % 31) + 1;
    return (cachePascoa[a] = new Date(a, mes - 1, dia));
  }
  function feriado(x) {
    var md = ('0' + (x.getMonth() + 1)).slice(-2) + '-' + ('0' + x.getDate()).slice(-2);
    if (FERIADOS_FIXOS[md]) return true;
    var dp = Math.round((new Date(x.getFullYear(), x.getMonth(), x.getDate()) - pascoa(x.getFullYear())) / 864e5);
    return dp === -2 || dp === 60; // Sexta-feira da Paixão e Corpus Christi (BH)
  }
  function diaUtil(x) { return x.getDay() !== 0 && x.getDay() !== 6 && !feriado(x); }
  function somaDiasUteis(d, n) { var x = new Date(d); while (n > 0) { x.setDate(x.getDate() + 1); if (diaUtil(x)) n--; } return x; }
  function fimMesSeguinte(d) { return new Date(d.getFullYear(), d.getMonth() + 2, 0); }
  function dbr(d) { return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + d.getFullYear(); }
  /** Prazos a partir da data de assinatura: fim dos 60 dias úteis, abrir a 7 (30 dias antes) e abrir a 8 (fim do mês seguinte ao fim dos 60 dias úteis). */
  function prazosDe(assin) {
    var fim = somaDiasUteis(assin, 60);
    return { fim: fim, abrir7: somaDias(fim, -30), abrir8: somaDias(fimMesSeguinte(fim), 1) };
  }
  function dataOrdXml(d) { var m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d || ''); return m ? m[3] + m[2] + m[1] : ''; }
  /**
   * Ouvidoria indicada para um cliente. classe = cor da Legenda 1; gxs = valores do XML de cada mês auditado;
   * assin = Date da assinatura, 'nao' (não assinado) ou null (planilha sem a coluna); dataXml = 'dd/mm/aaaa' (referência dos prazos).
   */
  function ouvidoriaIndicada(classe, gxs, dataXml, assin, diaVenc, inicioPeq, status) {
    var ref = dataDe(dataXml) || new Date(), pz = assin instanceof Date ? prazosDe(assin) : null;
    var ass = pz ? ' Assinatura em ' + dbr(assin) + '; 60 dias úteis (sem fins de semana, feriados nacionais e de BH) terminam em ' + dbr(pz.fim) + '.' : '';
    var st = norm(status || '');
    if (/cancelad|desconexao solicitada/.test(st)) return { cods: [], nome: 'Contrato cancelado – não abrir', texto: 'Status do contrato: ' + status + '. Não se abre ouvidoria para contrato cancelado ou com desconexão solicitada.', abrir: '' };
    // Quando o XML grande não tem o mês (o gerador que injeta nele não está na pasta), a injeção aparece na fatura do sistema (gateway) ou na fatura da CEMIG (XML pequeno).
    var alt = gxs.map(function (g) {
      if (g.tem && (g.cons > 0 || g.rec > 0)) return null;
      var s = g.sis;
      if (s && s.inj > 0) return { rot: g.rot, inj: s.inj, cons: s.cons, coberto: !injErrada(s), txt: 'no sistema, consumo ' + br0(s.cons) + ' kWh, injeção ' + br0(s.inj) + ' kWh' + (faltou(s) > 0.01 ? ' (faltou ' + br0(faltou(s)) + ')' : '') + ', saldo ' + br0(s.saldo) + ' kWh' };
      if (g.fKwh > 0) return { rot: g.rot, inj: g.fKwh, cons: g.fCons, coberto: (g.fCons || 0) - g.fKwh <= 100, txt: 'na fatura da CEMIG (XML pequeno), consumo ' + br0(g.fCons) + ' kWh, compensado ' + br0(g.fKwh) + ' kWh' };
      return null;
    }).filter(function (a) { return a && a.inj > 0; });
    var usarAlt = alt.length && !gxs.some(function (g) { return g.tem && g.rec > 0; });
    var push9 = function (texto) {
      var j9 = !pz || ref >= pz.abrir8;
      cods.push('9'); nomes.push(j9 ? '9 – Injeção iniciou de forma parcial – já pode abrir' : '9 – Injeção iniciou de forma parcial – aguardar o prazo');
      txt.push(texto + (pz ? '. A injeção começou, mas a CEMIG ainda tem até ' + dbr(somaDias(pz.abrir8, -1)) + ' para regularizar (mesmo prazo da 8)' : '')); if (pz && !abrir) abrir = dbr(pz.abrir8);
    };
    var cods = [], txt = [], nomes = [], abrir = '';
    if (classe === 'vermelho' && !usarAlt && /conectado/.test(st) && assin !== 'nao') {
      // a CEMIG já concluiu a conexão (cadastro feito), mas não aparece em nenhum XML: não é cadastro (7), é atraso de injeção (8)
      var j8 = !pz || ref >= pz.abrir8;
      return { cods: ['8'], nome: j8 ? '8 – Atraso de injeção – já pode abrir' : '8 – Atraso de injeção – aguardar o prazo',
        texto: 'Status do contrato "' + status + '": o cadastro já foi concluído pela CEMIG, mas não aparece em nenhum XML (sem injeção).' + (pz ? ' Prazo para começar a injeção: ' + dbr(somaDias(pz.abrir8, -1)) + '.' + ass : ''), abrir: pz ? dbr(pz.abrir8) : '' };
    }
    if (classe === 'vermelho' && !usarAlt) {
      if (assin === 'nao') return { cods: [], nome: 'Contrato não assinado', texto: 'Não aparece em nenhum XML e o contrato ainda não foi assinado.', abrir: '' };
      if (!pz) return { cods: ['7 ou 8'], nome: '7 ou 8 – conferir a data do cadastro', texto: 'Não aparece em nenhum XML.', abrir: '' };
      var ja7 = ref >= pz.abrir7;
      return { cods: ['7'], nome: ja7 ? '7 – Cadastro sem informações – já pode abrir' : '7 – Cadastro sem informações – aguardar', texto: 'Não aparece em nenhum XML.' + ass, abrir: dbr(pz.abrir7) };
    }
    var noRateio = gxs.filter(function (g) { return g.tem; });
    var comInj = noRateio.filter(function (g) { return g.rec > 0; });
    // O que vale é a energia COMPENSADA: se o consumo do mês foi todo compensado, havia saldo suficiente e não faltou injeção.
    var comCons = noRateio.filter(function (g) { return g.cons > 0; });
    // Coberto: compensou todo o consumo, ou compensou e ainda sobrou saldo (o que não foi compensado é a taxa mínima da CEMIG, não falta de crédito).
    var coberto = function (g) { return g.comp >= g.cons - 0.01 || (g.comp > 0 && g.sal > 0); };
    if (usarAlt) {
      var ua = alt[alt.length - 1];
      if (!ua.coberto) push9('Em ' + ua.rot + ' a injeção não cobriu o consumo: ' + ua.txt + ' (o gerador que injeta nele não está nos XMLs grandes da pasta)');
    } else if (!comInj.length && !comCons.some(coberto)) {
      var t8 = noRateio.length ? 'No rateio em ' + noRateio.map(function (g) { return g.rot; }).join(' e ') + ' com injeção zero' : 'Não está no rateio em ' + gxs.map(function (g) { return g.rot; }).join(' nem em ');
      if (assin === 'nao') return { cods: [], nome: 'Contrato não assinado', texto: t8 + ' e o contrato ainda não foi assinado.', abrir: '' };
      var ja8 = !pz || ref >= pz.abrir8;
      cods.push('8'); nomes.push(ja8 ? '8 – Atraso de injeção – já pode abrir' : '8 – Atraso de injeção – aguardar o prazo');
      txt.push(t8 + (pz ? '. Prazo para começar a injeção: ' + dbr(somaDias(pz.abrir8, -1)) : '')); if (pz) abrir = dbr(pz.abrir8);
    } else if (comCons.length) {
      var g = comCons[comCons.length - 1];
      if (!coberto(g)) push9('Em ' + g.rot + ' foram compensados ' + br0(g.comp) + ' kWh de um consumo de ' + br0(g.cons) + ' kWh (faltaram ' + br0(g.cons - g.comp) + ' kWh; injeção do mês ' + br0(g.rec) + ' kWh, saldo anterior ' + br0(g.salAnt) + ' kWh)');
    }
    // 6: a fatura da CEMIG do mês não chegou nos XMLs pequenos até 3 dias antes do vencimento do boleto do cliente
    if (diaVenc > 0 && classe !== 'vermelho') {
      for (var q = 0; q < gxs.length; q++) {
        var gq = gxs[q]; if (gq.fCons != null || !gq.tem) continue;
        if (!inicioPeq || inicioPeq > gq.mes.replace('-', '') + '01') continue; // a pasta não cobre o mês inteiro: não dá para dizer que a fatura não veio
        var pm = proximoMes(gq.mes).split('-'), ultimo = new Date(+pm[0], +pm[1], 0).getDate();
        var venc = new Date(+pm[0], +pm[1] - 1, Math.min(diaVenc, ultimo)), cobrar = somaDias(venc, -3), ja6 = ref >= cobrar;
        cods.push('6'); nomes.push(ja6 ? '6 – Fatura da CEMIG em atraso – já pode abrir' : '6 – Fatura da CEMIG em atraso – aguardar');
        txt.push('A fatura da CEMIG de ' + gq.rot + ' não está nos XMLs pequenos; o boleto vence em ' + dbr(venc) + ', cobrar a partir de ' + dbr(cobrar));
        if (!abrir) abrir = dbr(cobrar);
        break;
      }
    }
    if (!cods.length) {
      if (usarAlt) { var ub = alt[alt.length - 1]; return { cods: [], nome: 'Nenhuma', texto: 'Injeção de ' + ub.rot + ' cobre o consumo: ' + ub.txt + ' (o gerador que injeta nele não está nos XMLs grandes da pasta).', abrir: '' }; }
      if (comCons.length) { var gc = comCons[comCons.length - 1]; return { cods: [], nome: 'Nenhuma', texto: (gc.comp >= gc.cons - 0.01 ? 'Consumo de ' + gc.rot + ' (' + br0(gc.cons) + ' kWh) todo compensado (' + br0(gc.comp) + ' kWh)' : 'Em ' + gc.rot + ' compensou ' + br0(gc.comp) + ' de ' + br0(gc.cons) + ' kWh e ainda sobrou saldo (o resto é a taxa mínima da CEMIG)') + '; saldo atual ' + br0(gc.sal) + ' kWh.', abrir: '' }; }
      var ult = comInj.length ? comInj[comInj.length - 1] : null;
      if (ult && !(ult.cons > 0)) return { cods: [], nome: 'Aguardando o consumo no XML', texto: 'Injeção de ' + ult.rot + ': ' + br0(ult.rec) + ' kWh, mas o consumo de ' + ult.rot + ' ainda está zerado no XML.', abrir: '' };
      return { cods: [], nome: 'Nenhuma', texto: 'Injeção cobre o consumo.', abrir: '' };
    }
    return { cods: cods, nome: nomes.join(' + '), texto: txt.join('. ') + '.' + (cods.indexOf('8') >= 0 ? ass : ''), abrir: abrir };
  }
  var COMO_PINTAR = 'Selecione as células do cliente, clique na setinha do balde (Cor de Preenchimento) e use as "Cores do Tema": a primeira fileira tem as cores fortes, na ordem verde, amarelo, azul, roxo, laranja e vermelho (Ênfase 1 a 6); para o tom fraco, use a cor "Mais Claro 60%" (duas fileiras abaixo) do amarelo, do azul ou do roxo. Para letra branca (verde, azul forte, roxo forte e vermelho), use a cor da fonte branca.';
  /* Paleta do balde de tinta (Cores do Tema) = cores da Legenda 2: Ênfase 1 verde, 2 amarelo, 3 azul, 4 roxo, 5 laranja, 6 vermelho */
  var TEMA_LEGENDA2 = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\"><a:themeElements><a:clrScheme name=\"Legenda Auditoria XML\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2><a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2><a:accent1><a:srgbClr val=\"00B050\"/></a:accent1><a:accent2><a:srgbClr val=\"FFFF00\"/></a:accent2><a:accent3><a:srgbClr val=\"0070C0\"/></a:accent3><a:accent4><a:srgbClr val=\"7030A0\"/></a:accent4><a:accent5><a:srgbClr val=\"FFC000\"/></a:accent5><a:accent6><a:srgbClr val=\"FF0000\"/></a:accent6><a:hlink><a:srgbClr val=\"0000FF\"/></a:hlink><a:folHlink><a:srgbClr val=\"800080\"/></a:folHlink></a:clrScheme><a:fontScheme name=\"Office\"><a:majorFont><a:latin typeface=\"Cambria\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/><a:font script=\"Jpan\" typeface=\"ＭＳ Ｐゴシック\"/><a:font script=\"Hang\" typeface=\"맑은 고딕\"/><a:font script=\"Hans\" typeface=\"宋体\"/><a:font script=\"Hant\" typeface=\"新細明體\"/><a:font script=\"Arab\" typeface=\"Times New Roman\"/><a:font script=\"Hebr\" typeface=\"Times New Roman\"/><a:font script=\"Thai\" typeface=\"Tahoma\"/><a:font script=\"Ethi\" typeface=\"Nyala\"/><a:font script=\"Beng\" typeface=\"Vrinda\"/><a:font script=\"Gujr\" typeface=\"Shruti\"/><a:font script=\"Khmr\" typeface=\"MoolBoran\"/><a:font script=\"Knda\" typeface=\"Tunga\"/><a:font script=\"Guru\" typeface=\"Raavi\"/><a:font script=\"Cans\" typeface=\"Euphemia\"/><a:font script=\"Cher\" typeface=\"Plantagenet Cherokee\"/><a:font script=\"Yiii\" typeface=\"Microsoft Yi Baiti\"/><a:font script=\"Tibt\" typeface=\"Microsoft Himalaya\"/><a:font script=\"Thaa\" typeface=\"MV Boli\"/><a:font script=\"Deva\" typeface=\"Mangal\"/><a:font script=\"Telu\" typeface=\"Gautami\"/><a:font script=\"Taml\" typeface=\"Latha\"/><a:font script=\"Syrc\" typeface=\"Estrangelo Edessa\"/><a:font script=\"Orya\" typeface=\"Kalinga\"/><a:font script=\"Mlym\" typeface=\"Kartika\"/><a:font script=\"Laoo\" typeface=\"DokChampa\"/><a:font script=\"Sinh\" typeface=\"Iskoola Pota\"/><a:font script=\"Mong\" typeface=\"Mongolian Baiti\"/><a:font script=\"Viet\" typeface=\"Times New Roman\"/><a:font script=\"Uigh\" typeface=\"Microsoft Uighur\"/><a:font script=\"Geor\" typeface=\"Sylfaen\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/><a:font script=\"Jpan\" typeface=\"ＭＳ Ｐゴシック\"/><a:font script=\"Hang\" typeface=\"맑은 고딕\"/><a:font script=\"Hans\" typeface=\"宋体\"/><a:font script=\"Hant\" typeface=\"新細明體\"/><a:font script=\"Arab\" typeface=\"Arial\"/><a:font script=\"Hebr\" typeface=\"Arial\"/><a:font script=\"Thai\" typeface=\"Tahoma\"/><a:font script=\"Ethi\" typeface=\"Nyala\"/><a:font script=\"Beng\" typeface=\"Vrinda\"/><a:font script=\"Gujr\" typeface=\"Shruti\"/><a:font script=\"Khmr\" typeface=\"DaunPenh\"/><a:font script=\"Knda\" typeface=\"Tunga\"/><a:font script=\"Guru\" typeface=\"Raavi\"/><a:font script=\"Cans\" typeface=\"Euphemia\"/><a:font script=\"Cher\" typeface=\"Plantagenet Cherokee\"/><a:font script=\"Yiii\" typeface=\"Microsoft Yi Baiti\"/><a:font script=\"Tibt\" typeface=\"Microsoft Himalaya\"/><a:font script=\"Thaa\" typeface=\"MV Boli\"/><a:font script=\"Deva\" typeface=\"Mangal\"/><a:font script=\"Telu\" typeface=\"Gautami\"/><a:font script=\"Taml\" typeface=\"Latha\"/><a:font script=\"Syrc\" typeface=\"Estrangelo Edessa\"/><a:font script=\"Orya\" typeface=\"Kalinga\"/><a:font script=\"Mlym\" typeface=\"Kartika\"/><a:font script=\"Laoo\" typeface=\"DokChampa\"/><a:font script=\"Sinh\" typeface=\"Iskoola Pota\"/><a:font script=\"Mong\" typeface=\"Mongolian Baiti\"/><a:font script=\"Viet\" typeface=\"Arial\"/><a:font script=\"Uigh\" typeface=\"Microsoft Uighur\"/><a:font script=\"Geor\" typeface=\"Sylfaen\"/></a:minorFont></a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"50000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs><a:gs pos=\"35000\"><a:schemeClr val=\"phClr\"><a:tint val=\"37000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:tint val=\"15000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"16200000\" scaled=\"1\"/></a:gradFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"100000\"/><a:shade val=\"100000\"/><a:satMod val=\"130000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:tint val=\"50000\"/><a:shade val=\"100000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"16200000\" scaled=\"0\"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"><a:shade val=\"95000\"/><a:satMod val=\"105000\"/></a:schemeClr></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:ln w=\"25400\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:ln w=\"38100\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"20000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"38000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"23000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"35000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"23000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"35000\"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst=\"orthographicFront\"><a:rot lat=\"0\" lon=\"0\" rev=\"0\"/></a:camera><a:lightRig rig=\"threePt\" dir=\"t\"><a:rot lat=\"0\" lon=\"0\" rev=\"1200000\"/></a:lightRig></a:scene3d><a:sp3d><a:bevelT w=\"63500\" h=\"25400\"/></a:sp3d></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"40000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs><a:gs pos=\"40000\"><a:schemeClr val=\"phClr\"><a:tint val=\"45000\"/><a:shade val=\"99000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"20000\"/><a:satMod val=\"255000\"/></a:schemeClr></a:gs></a:gsLst><a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"-80000\" r=\"50000\" b=\"180000\"/></a:path></a:gradFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"80000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"30000\"/><a:satMod val=\"200000\"/></a:schemeClr></a:gs></a:gsLst><a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults><a:spDef><a:spPr/><a:bodyPr/><a:lstStyle/><a:style><a:lnRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"3\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></a:style></a:spDef><a:lnDef><a:spPr/><a:bodyPr/><a:lstStyle/><a:style><a:lnRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"tx1\"/></a:fontRef></a:style></a:lnDef></a:objectDefaults><a:extraClrSchemeLst/></a:theme>";
  var ORDEM_LEGENDA2 = 'Regra das cores: cada situação tem uma cor; o tom forte é COM saldo de geração e o tom fraco é SEM saldo. Se o cliente se encaixar em mais de um caso, vale a primeira desta ordem: 1) roxo forte e lilás fraco (boleto cancelado); 2) laranja (sem saldo de geração e com injeção zerada, operadora errada ou consumo não coberto); 3) verde, amarelo e azul (fatura nos meses); 4) vermelho (sem fatura em ambos os meses).';

  function textosClasses(mes, tipo) {
    if (tipo === 'faturas') {
      var a1 = rotCurto(mes), u1 = usoDe(mes);
      return {
        verde: { titulo: '1 - Teve injeção em ' + a1, curto: '1 - Teve injeção em ' + a1.slice(0, 3), explica: 'Recebimento maior que zero no período de uso ' + u1 + '.' },
        amarelo: { titulo: '2 - Não teve em ' + a1 + ', mas aparece no rateio em outros meses', curto: '2 - Não teve em ' + a1.slice(0, 3) + ', mas está no rateio em outros meses',
          explica: 'Está no Relatório GD em outros períodos de uso. A coluna Justificativa diz o caso: entrou no rateio depois, teve antes e parou, ou está no rateio com recebimento zero.' },
        vermelho: { titulo: '3 - Não aparece em nenhum mês', curto: '3 - Não aparece em nenhum mês, em nenhum XML',
          explica: 'Não aparece em nenhum período de uso do Relatório GD (XML grande) nem nas faturas (XML pequeno) dos geradores.' }
      };
    }
    var a = rotCurto(mes), b = rotCurto(proximoMes(mes)), ua = usoDe(mes), ub = usoDe(proximoMes(mes));
    return {
      verde: { titulo: '1 - Teve injeção em ' + a + ' e em ' + b, curto: '1 - Teve injeção em ' + a.slice(0, 3) + ' e em ' + b.slice(0, 3),
        explica: 'Recebimento maior que zero no período de uso ' + ua + ' e no ' + ub + '.' },
      azul: { titulo: '2 - Não teve em ' + a + ', teve em ' + b, curto: '2 - Não teve em ' + a.slice(0, 3) + ', teve em ' + b.slice(0, 3),
        explica: 'Sem recebimento no período de uso ' + ua + '; com recebimento no ' + ub + '.' },
      amarelo: { titulo: '3 - Não teve em ' + a + ' nem em ' + b + ', mas aparece no rateio em outros meses',
        curto: '3 - Não teve em ' + a.slice(0, 3) + ' nem em ' + b.slice(0, 3) + ', mas está no rateio em outros meses',
        explica: 'Está no Relatório GD em outros períodos de uso. A coluna Justificativa diz o caso: entrou no rateio depois, teve antes e parou, ou está no rateio com recebimento zero. Também entra aqui quem teve em ' + a + ' e não teve em ' + b + '.' },
      vermelho: { titulo: '4 - Não aparece em nenhum mês', curto: '4 - Não aparece em nenhum mês, em nenhum XML',
        explica: 'Não aparece em nenhum período de uso do Relatório GD (XML grande) nem nas faturas (XML pequeno) dos geradores.' }
    };
  }

  /* ---------------- planilha do gateway de pagamento (faturas do sistema) ---------------- */
  /** matriz = linhas da aba de faturas do gateway. Devolve { instalação: [{ mes:'2026-10', status, cons, inj, saldo }] } ou null. */
  function lerGateway(matriz) {
    var h = -1;
    for (var i = 0; i < Math.min(matriz.length, 20); i++) {
      var l = (matriz[i] || []).map(norm);
      if (l.indexOf('instalacao') >= 0 && l.some(function (c) { return /mes\s*refer/.test(c); })) { h = i; break; }
    }
    if (h < 0) return null;
    var cab = (matriz[h] || []).map(norm);
    function col(re) { for (var c = 0; c < cab.length; c++) if (re.test(cab[c])) return c; return -1; }
    var ci = cab.indexOf('instalacao'), cm = col(/mes\s*refer/), cs = col(/^status da fatura/), cc = col(/^total consumo/),
      cj = col(/^injecao cooperativa/), coc = col(/^inj\.? operadora correta/), coe = col(/^inj\.? operadora errada/), cis = col(/^energia isenta/), cd = col(/^saldo de geracao/), cv = col(/^valor do boleto$/), cvn = col(/^data vencimento/);
    var out = {}, n = 0;
    matriz.slice(h + 1).forEach(function (l) {
      var inst = digitos(l[ci]); if (!inst) return;
      var mm = /\b(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)[A-Z]*\s*\/?\s*(\d{4})/.exec(String(l[cm] || '').toUpperCase());
      if (!mm) return;
      (out[inst] = out[inst] || []).push({ mes: mm[2] + '-' + ('0' + (ABREV.indexOf(mm[1]) + 1)).slice(-2), status: String(cs >= 0 ? l[cs] : '').trim(),
        cons: num(cc >= 0 ? l[cc] : 0), inj: num(cj >= 0 ? l[cj] : 0), opOk: num(coc >= 0 ? l[coc] : 0), opErr: num(coe >= 0 ? l[coe] : 0), isenta: num(cis >= 0 ? l[cis] : 0), saldo: num(cd >= 0 ? l[cd] : 0), valor: num(cv >= 0 ? l[cv] : 0), venc: cvn >= 0 ? l[cvn] : '' });
      n++;
    });
    return { porInst: out, faturas: n };
  }
  /** Quanto do consumo ficou sem cobertura: a parte da Operadora "correta" (taxa mínima/disponibilidade da CEMIG) e a energia isenta não são falta de injeção. */
  function faltou(f) { return f.opErr > 0 ? f.opErr : Math.max(0, f.cons - f.inj - (f.opOk || 0) - (f.isenta || 0)); }
  /** Injeção errada: SEM saldo de geração e com a injeção zerada, "Inj. Operadora Errada" ou consumo não coberto. Com saldo de geração não é baixa injeção: o saldo cobre as próximas faturas. */
  function injErrada(f) { return !(f.saldo > 0) && (f.inj === 0 || f.opErr > 0 || faltou(f) > 0.01); }
  function descFat(rot, f) {
    return rot + ': ' + (f.status || 'sem status') + ' · consumo ' + br0(f.cons) + ' kWh · injeção ' + br0(f.inj) + ' kWh' +
      (faltou(f) > 0.01 ? ' (faltou ' + br0(faltou(f)) + ')' : (f.opOk > 0 && f.inj > 0 ? ' + operadora ' + br0(f.opOk) + ' kWh (taxa mínima)' : '')) + ' · saldo ' + String(f.saldo).replace('.', ',');
  }
  function br0(v) { return Number(v).toLocaleString('pt-BR', { maximumFractionDigits: 2 }); }
  /** Cor da Legenda 2 para uma instalação. tipo 'contratos' = mês e seguinte; 'faturas' = só o mês. */
  function classificarLegenda2(fats, mes, tipo, injecaoXml) {
    if (tipo === 'faturas') {
      var ant = fats.filter(function (f) { return f.mes < mes; }).sort(function (x, y) { return y.mes.localeCompare(x.mes); });
      var ultMes = ant.length ? ant[0].mes : null, ult = ant.filter(function (f) { return f.mes === ultMes; });
      var temSaldo = ult.some(function (f) { return f.saldo > 0; });
      var base = ult.length ? 'Última fatura no sistema: ' + ult.map(function (f) { return rotCurto(f.mes) + ' (' + (f.status || 'sem status') + ') · valor R$ ' + br(f.valor) + ' · saldo ' + br0(f.saldo); }).join(' | ')
        : 'Nenhuma fatura anterior no sistema';
      var kk = temSaldo ? (injecaoXml ? 'Verde forte' : 'Verde fraco') : (injecaoXml ? 'Azul' : 'Vermelho');
      return { nome: kk, texto: base + (injecaoXml ? ' · XML de ' + rotCurto(mes) + ': ' + br0(injecaoXml) + ' kWh' : ' · sem informação de ' + rotCurto(mes) + ' no XML') };
    }
    var a = rotCurto(mes), b = proximoMes(mes);
    var o = fats.filter(function (f) { return f.mes === mes; }), nv = b ? fats.filter(function (f) { return f.mes === b; }) : [];
    var sal = function (l) { return l.some(function (f) { return f.saldo > 0; }); };
    var cancel = function (l) { return l.length && l.every(function (f) { return /cancel/i.test(f.status); }); };
    var k;
    if (o.length && !nv.length && cancel(o)) k = sal(o) ? 'Roxo forte' : 'Lilás fraco';
    else if (o.concat(nv).some(injErrada)) k = 'Laranja';
    else if (tipo === 'faturas') k = o.length ? 'Verde' : 'Vermelho';
    else if (o.length && nv.length) k = 'Verde';
    else if (o.length) k = sal(o) ? 'Amarelo forte' : 'Amarelo fraco';
    else if (nv.length) k = sal(nv) ? 'Azul forte' : 'Azul fraco';
    else k = 'Vermelho';
    var d = o.map(function (f) { return descFat(a, f); }).concat(nv.map(function (f) { return descFat(rotCurto(b), f); })).join(' | ');
    return { nome: k, texto: d || ('Nenhuma fatura de ' + a + (b ? ' nem de ' + rotCurto(b) : '') + ' no sistema') };
  }

  /**
   * Valores do XML de um mês (chave '2026-10') para gerar a fatura manualmente.
   * Consumo, compensação e saldos são do CLIENTE e se repetem iguais no relatório de cada gerador: soma os postos de um gerador e pega o maior entre os geradores.
   * A injeção recebida é de cada gerador: soma tudo. fatsSis = faturas do cliente no gateway (null = sem gateway).
   */
  function valoresDoMes(b, ss, mm, fatsSis) {
    var uso = usoDe(mm), rot = rotCurto(mm);
    var gx = { mes: mm, rot: rot, cons: 0, rec: 0, comp: 0, salAnt: 0, sal: 0, tem: false, fCons: null, fTot: null, fKwh: null, fMes: '' }, porG = {};
    b.forEach(function (x) {
      if (x.l.uso !== uso) return;
      gx.tem = true; gx.rec += x.l.rec;
      var g = porG[x.ger + '|' + x.rel] = porG[x.ger + '|' + x.rel] || { cons: 0, comp: 0, salAnt: 0, sal: 0, mesCerto: true };
      if (x.l.per && x.l.per !== x.l.uso) g.mesCerto = false; // linha "atrasada": período ≠ período de uso (os números são do mês anterior)
      g.cons += x.l.cons || 0; g.comp += x.l.comp || 0; g.salAnt += x.l.salAnt || 0; g.sal += x.l.sal || 0;
    });
    // Consumo, compensação e saldos são do cliente e vêm repetidos no relatório de cada gerador. Relatórios de geradores
    // diferentes podem estar em momentos diferentes (um ainda sem o mês fechado), então NÃO se pega o maior valor:
    // usa as linhas do mês certo e já fechadas, e pega o conjunto que aparece em mais geradores; no empate, o que fecha a conta saldo anterior + injeção − compensado = saldo atual.
    var conj = {}, rec = gx.rec;
    // só as linhas do mês certo e já fechadas (com consumo, compensação ou saldo); se não houver, as do mês certo; senão, todas
    var ks = Object.keys(porG), fechado = function (g) { return g.cons > 0 || g.comp > 0 || g.sal > 0; };
    var usar = ks.filter(function (k) { return porG[k].mesCerto && fechado(porG[k]); });
    if (!usar.length && ks.length) gx.aberto = true; // nenhum gerador com o mês fechado ainda (consumo, compensação e saldo atual zerados)
    if (!usar.length) usar = ks.filter(function (k) { return porG[k].mesCerto; });
    if (!usar.length) usar = ks;
    usar.forEach(function (k) {
      var g = porG[k], ch = [g.cons, g.comp, g.salAnt, g.sal].map(function (v) { return r2(v); }).join('|');
      (conj[ch] = conj[ch] || { g: g, n: 0 }).n++;
    });
    var melhor = null;
    Object.keys(conj).forEach(function (ch) {
      var c = conj[ch], erro = Math.abs(c.g.salAnt + rec - c.g.comp - c.g.sal);
      if (!melhor || c.n > melhor.n || (c.n === melhor.n && erro < melhor.erro)) melhor = { n: c.n, erro: erro, g: c.g };
    });
    if (melhor) ['cons', 'comp', 'salAnt', 'sal'].forEach(function (c) { gx[c] = melhor.g[c]; });
    var fm = ss.filter(function (x) { return String(x.f.mes).toUpperCase() === rot; })[0];
    if (fm) { gx.fCons = fm.f.consumo; gx.fTot = r2(fm.f.tot); gx.fMes = fm.f.mes; gx.fKwh = fm.f.kwh; }
    ['cons', 'rec', 'comp', 'salAnt', 'sal'].forEach(function (c) { gx[c] = r2(gx[c]); });
    gx.injecao = !gx.aberto && (gx.rec > 0 || gx.sal > 0);
    // Injeção total do mês pela conta do saldo (saldo atual − saldo anterior + compensado). Se for bem maior que a soma
    // dos geradores da pasta, o cliente recebe de algum gerador que não está na lista (a CEMIG soma tudo no saldo dele).
    gx.injTot = gx.tem && !gx.aberto ? r2(gx.sal - gx.salAnt + gx.comp) : null;
    gx.fora = gx.injTot != null && gx.injTot - gx.rec > Math.max(1, 0.02 * gx.injTot) ? r2(gx.injTot - gx.rec) : 0; // mês ainda não fechado no XML: não dá para gerar a fatura com os valores do XML
    gx.sistema = fatsSis ? fatsSis.some(function (f) { return f.mes === mm; }) : null;
    gx.sis = fatsSis ? fatsSis.filter(function (f) { return f.mes === mm; }).sort(function (x, y) { return y.inj - x.inj; })[0] || null : null;
    gx.gerar = gx.aberto ? 'Não – o XML ainda não tem ' + rot + ' fechado (consumo e saldo)' : !gx.injecao ? 'Não' : (gx.sistema ? 'Não – já tem fatura de ' + rot + ' no sistema' : 'Sim');
    return gx;
  }

  /**
   * dados = { grande: [{ger, rel, arq, linhas:[...]}], pequeno: [{ger, rel, arq, faturas:[...]}] }
   * opcoes = { tipo: 'contratos' | 'faturas', soSemFatura: true, gateway: lerGateway(...), gatewayNome, dataXml: 'dd/mm/aaaa' }
   */
  function auditar(plan, dados, mes, opcoes) {
    opcoes = opcoes || {};
    var tipo = opcoes.tipo === 'faturas' ? 'faturas' : 'contratos', um = tipo === 'faturas';
    var ref = usoDe(mes), seg = usoDe(proximoMes(mes)), T = textosClasses(mes, tipo), A = rotCurto(mes), B = rotCurto(proximoMes(mes));
    var gw = opcoes.gateway && opcoes.gateway.porInst, cont2 = {}, cont3 = {};
    // primeiro dia coberto pelos XMLs pequenos da pasta (pelo nome _AAAAMMDD.xml): a 6 só é avaliada nos meses cobertos desde o dia 1º
    var inicioPeq = (dados.pequeno || []).map(function (p) { return (/_(\d{8})\.xml$/i.exec(p.arq || '') || [])[1]; }).filter(Boolean).sort()[0] || '';
    var porInst = {}, porUc = {}, fatInst = {}, fatUc = {};
    function add(mapa, k, v) { if (!k) return; (mapa[k] = mapa[k] || []).push(v); }
    (dados.grande || []).forEach(function (a) {
      a.linhas.forEach(function (l) { var x = { l: l, ger: a.ger, rel: a.rel, arq: a.arq }; add(porInst, l.inst, x); add(porUc, l.uc, x); });
    });
    (dados.pequeno || []).forEach(function (a) {
      a.faturas.forEach(function (f) { var x = { f: f, ger: a.ger, rel: a.rel, arq: a.arq }; add(fatInst, f.inst, x); add(fatUc, f.uc, x); });
    });
    var cont = { verde: 0, azul: 0, amarelo: 0, vermelho: 0 }, sub = {}, porGer = {}, resultados = [];
    plan.linhas.forEach(function (linha, i) {
      if (opcoes.soSemFatura !== false && !eSemFatura(plan, linha)) { resultados.push(null); return; }
      var inst = digitos(plan.idx.inst >= 0 ? linha[plan.idx.inst] : ''), uc = digitos(plan.idx.uc >= 0 ? linha[plan.idx.uc] : '');
      var pelaUc = !inst;
      var b = inst ? (porInst[inst] || []) : (uc ? (porUc[uc] || []) : []);
      var s = inst ? (fatInst[inst] || []) : (uc ? (fatUc[uc] || []) : []);
      var U = {}, UG = {}, pres = {};
      b.forEach(function (x) {
        U[x.l.uso] = (U[x.l.uso] || 0) + x.l.rec; pres[x.l.uso] = 1;
        var k = x.l.uso + '|' + nomeGerador(x.ger); UG[k] = (UG[k] || 0) + x.l.rec;
      });
      var ro = U[ref] || 0, rn = U[seg] || 0, o = ro > 0, n = rn > 0;
      var usos = Object.keys(pres).sort(), inj = usos.filter(function (u) { return U[u] > 0; });
      var primeiro = usos[0] || '—', ultimoInj = inj.length ? inj[inj.length - 1] : '—';
      var ss = s.slice().sort(function (x, y) { return dataOrd(y.f.emis).localeCompare(dataOrd(x.f.emis)); });
      var fat = ss.length ? ' Fatura ' + ss[0].f.mes + ' emitida em ' + ss[0].f.emis + ' (' + ss[0].arq + ').' : ' Sem fatura nos XMLs pequenos.';
      var k, j;
      if (um) {
        if (o) { k = 'verde'; j = 'Teve injeção em ' + A + ' (' + br(ro) + ' kWh).' + fat; }
        else if (b.length || s.length) {
          k = 'amarelo'; var c1;
          if (primeiro !== '—' && primeiro > ref) {
            if (inj.length) { j = 'Entrou no rateio depois: primeiro mês de uso ' + primeiro + ', já com injeção em ' + inj.join(', ') + '.'; c1 = 'Entrou no rateio depois, já com injeção'; }
            else { j = 'Entrou no rateio depois: primeiro mês de uso ' + primeiro + ', ainda sem injeção.'; c1 = 'Entrou no rateio depois, ainda sem injeção'; }
          } else if (inj.length && inj[inj.length - 1] < ref) {
            j = 'Teve injeção de ' + inj[0] + ' até ' + inj[inj.length - 1] + ' e parou.' + (pres[ref] ? ' Em ' + A + ' aparece no rateio com recebimento zero.' : ' Não aparece em ' + A + '.');
            c1 = 'Teve injeção antes e parou';
          } else if (!b.length) { j = 'Tem fatura nos XMLs pequenos, mas não aparece no Relatório GD.' + fat; c1 = 'Só no XML pequeno'; }
          else { j = 'Está no rateio em ' + A + ', mas com recebimento zero.' + (inj.length ? ' Teve injeção em ' + inj.join(', ') + '.' : ''); c1 = 'No rateio com recebimento zero'; }
          sub[c1] = (sub[c1] || 0) + 1;
        } else {
          k = 'vermelho'; j = 'Não aparece em nenhum período de uso do Relatório GD nem nas faturas dos geradores.';
          if (pelaUc) j += uc ? ' Planilha sem nº de instalação: procurada pela UC e não encontrada.' : ' Planilha sem nº de instalação e sem UC.';
        }
      } else if (o && n) { k = 'verde'; j = 'Teve injeção em ' + A + ' (' + br(ro) + ' kWh) e em ' + B + ' (' + br(rn) + ' kWh).' + fat; }
      else if (n) { k = 'azul'; j = 'Não teve injeção em ' + A + '. Começou a receber em ' + B + ' (' + br(rn) + ' kWh). Primeiro mês de uso no rateio: ' + primeiro + '.' + fat; }
      else if (b.length || s.length) {
        k = 'amarelo';
        var c;
        if (o) { j = 'Teve injeção em ' + A + ' (' + br(ro) + ' kWh) e NÃO teve em ' + B + ' – verificar.'; c = 'Teve em ' + A + ' e não teve em ' + B; }
        else if (primeiro !== '—' && primeiro > seg) {
          if (inj.length) { j = 'Entrou no rateio depois: primeiro mês de uso ' + primeiro + ', já com injeção em ' + inj.join(', ') + ' (' + br(inj.reduce(function (t, u) { return t + U[u]; }, 0)) + ' kWh).'; c = 'Entrou no rateio depois, já com injeção'; }
          else { j = 'Entrou no rateio depois: primeiro mês de uso ' + primeiro + ', ainda sem injeção.'; c = 'Entrou no rateio depois, ainda sem injeção'; }
        } else if (inj.length && inj[inj.length - 1] < ref) {
          j = 'Teve injeção de ' + inj[0] + ' até ' + inj[inj.length - 1] + ' e parou.' + (pres[ref] || pres[seg] ? ' Em ' + A.slice(0, 3) + '/' + B.slice(0, 3) + ' aparece no rateio com recebimento zero.' : ' Não aparece em ' + A.slice(0, 3) + '/' + B.slice(0, 3) + '.');
          c = 'Teve injeção antes e parou';
        } else if (!b.length) { j = 'Tem fatura nos XMLs pequenos, mas não aparece no Relatório GD.' + fat; c = 'Só no XML pequeno'; }
        else { j = 'Está no rateio em ' + A.slice(0, 3) + '/' + B.slice(0, 3) + ', mas com recebimento zero.'; c = 'No rateio com recebimento zero'; }
        sub[c] = (sub[c] || 0) + 1;
      } else {
        k = 'vermelho'; j = 'Não aparece em nenhum período de uso do Relatório GD nem nas faturas dos geradores.';
        if (pelaUc) j += uc ? ' Planilha sem nº de instalação: procurada pela UC e não encontrada.' : ' Planilha sem nº de instalação e sem UC.';
      }
      if (pelaUc && k !== 'vermelho') j += ' (Encontrada pela UC: a planilha não tem o nº de instalação.)';
      cont[k]++;
      var gers = {};
      b.forEach(function (x) { gers[nomeGerador(x.ger)] = 1; }); s.forEach(function (x) { gers[nomeGerador(x.ger)] = 1; });
      gers = Object.keys(gers).sort();
      gers.forEach(function (g) { porGer[g] = (porGer[g] || 0) + 1; });
      var multi = {}; Object.keys(UG).forEach(function (kk) { multi[kk.split('|')[1]] = 1; }); multi = Object.keys(multi).length > 1;
      var hist = Object.keys(UG).sort().reverse().map(function (kk) { var p = kk.split('|'); return p[0] + ': ' + br(UG[kk]) + ' kWh' + (multi ? ' (' + p[1] + ')' : ''); });
      var arqs = {}; b.forEach(function (x) { arqs[x.ger + '\\' + x.rel + '\\' + x.arq] = 1; });
      var quotas = {}; b.forEach(function (x) { if (x.l.quota) quotas[x.l.quota] = 1; });
      // valores do XML para gerar a fatura de cada mês auditado (Faturas Pendentes: o mês; Contratos: o mês e o seguinte)
      var fatsSis = gw ? (gw[inst] || []) : null;
      var gxs = (um ? [mes] : [mes, proximoMes(mes)]).map(function (mm) { return valoresDoMes(b, ss, mm, fatsSis); });
      var gx = gxs[0];
      var av = plan.idx.assin >= 0 ? linha[plan.idx.assin] : undefined;
      var assin = plan.idx.assin < 0 ? null : (/n[aã]o\s*assinad/i.test(String(av)) ? 'nao' : (dataDe(av) || null));
      var diaVenc = plan.idx.venc >= 0 ? parseInt(String(linha[plan.idx.venc]).replace(/\D/g, ''), 10) || 0 : 0;
      if (!diaVenc && fatsSis && fatsSis.length) {
        var ultF = fatsSis.slice().sort(function (x, y) { return y.mes.localeCompare(x.mes); }).filter(function (f) { return f.venc; })[0];
        var dv = ultF ? dataDe(ultF.venc) : null; if (dv) diaVenc = dv.getDate();
      }
      var ouv = ouvidoriaIndicada(k, gxs, opcoes.dataXml, assin, diaVenc, inicioPeq, plan.idx.status >= 0 ? String(linha[plan.idx.status] || '') : '');
      cont3[ouv.nome] = (cont3[ouv.nome] || 0) + 1;
      var leg2 = gw ? classificarLegenda2(gw[inst] || [], mes, tipo, gx && gx.injecao ? (gx.rec || gx.sal) : 0) : null;
      if (leg2) cont2[leg2.nome] = (cont2[leg2.nome] || 0) + 1;
      resultados.push({
        classe: k, titulo: T[k].titulo, justificativa: j, leg2: leg2, gx: gx, gxs: gxs, ouv: ouv,
        ref: { tem: o, kwh: r2(ro) }, seg: { tem: n, kwh: r2(rn) }, primeiro: primeiro, ultimoInj: ultimoInj,
        geradores: gers, onde: b.length && s.length ? 'XML grande e XML pequeno' : b.length ? 'Só XML grande' : s.length ? 'Só XML pequeno' : 'Nenhum XML',
        grande: { arquivos: Object.keys(arqs).sort(), quotas: Object.keys(quotas).sort(), historico: hist },
        pequeno: ss.map(function (x) { return { arq: x.ger + '\\' + x.rel + '\\' + x.arq, mes: x.f.mes, emis: x.f.emis, venc: x.f.venc, kwh: x.f.kwh, rs: x.f.rs, tot: r2(x.f.tot), nf: x.f.nf }; })
      });
    });
    var estat = [];
    var porPasta = {};
    (dados.grande || []).forEach(function (a) { var k2 = a.ger + '\\' + a.rel; porPasta[k2] = porPasta[k2] || { linhas: 0, faturas: 0, arquivos: 0 }; porPasta[k2].linhas += a.linhas.length; porPasta[k2].arquivos++; });
    (dados.pequeno || []).forEach(function (a) { var k2 = a.ger + '\\' + a.rel; porPasta[k2] = porPasta[k2] || { linhas: 0, faturas: 0, arquivos: 0 }; porPasta[k2].faturas += a.faturas.length; porPasta[k2].arquivos++; });
    Object.keys(porPasta).sort().forEach(function (k2) { estat.push({ pasta: k2, linhas: porPasta[k2].linhas, faturas: porPasta[k2].faturas, arquivos: porPasta[k2].arquivos }); });
    return { mes: mes, plan: plan, resultados: resultados, contagem: cont, subAmarelo: sub, porGerador: porGer, pastas: estat,
      auditadas: cont.verde + cont.azul + cont.amarelo + cont.vermelho, textos: T, tipo: tipo, classes: um ? ['verde', 'amarelo', 'vermelho'] : ['verde', 'azul', 'amarelo', 'vermelho'],
      contagem2: gw ? cont2 : null, contagem3: cont3,
      fora: resultados.filter(function (r) { return r && r.gxs && r.gxs.some(function (g) { return g.fora; }); }).length, gatewayNome: opcoes.gatewayNome || '', dataXml: opcoes.dataXml || '' };
  }

  /* ---------------- Excel ---------------- */
  var BORDA = { style: 'thin', color: { rgb: '808080' } };
  var BORDAS = { top: BORDA, bottom: BORDA, left: BORDA, right: BORDA };
  var CAB = { B: '1D5FC2', S: '1E874B', C: '404040', L: 'C65911', G: '7030A0', O: '843C0C' };

  /** Colunas novas: [título, grupo, largura, chave, à esquerda]. Faturas Pendentes não tem as colunas do mês seguinte. */
  function colunasNovas(mes, tipo) {
    var A = rotCurto(mes), B = rotCurto(proximoMes(mes)), um = tipo === 'faturas';
    var c = [
      ['Classificação', 'C', 40, 'titulo', 1], ['Justificativa', 'C', 60, 'justificativa', 1],
      ['Injeção em ' + A + ' (uso ' + usoDe(mes) + ')', 'C', 14, 'refTem'], ['Recebimento ' + A + ' (kWh)', 'C', 14, 'refKwh']];
    if (!um) c.push(['Injeção em ' + B + ' (uso ' + usoDe(proximoMes(mes)) + ')', 'C', 14, 'segTem'], ['Recebimento ' + B + ' (kWh)', 'C', 14, 'segKwh']);
    (um ? [A] : [A, B]).forEach(function (M, i) {
      c.push(['Gerar fatura de ' + M + ' com os valores do XML? (o XML tem injeção ou saldo em ' + M + ' e não há fatura de ' + M + ' no sistema)', 'G', 20, 'x' + i + 'Gerar'],
        ['XML grande – Consumo ' + M + ' (kWh)', 'G', 13, 'x' + i + 'Cons'], ['XML grande – Injeção recebida ' + M + ' (kWh) – só dos geradores da pasta', 'G', 15, 'x' + i + 'Rec'],
        ['Injeção total de ' + M + ' (kWh) – pela conta do saldo: saldo atual − saldo anterior + compensado', 'G', 16, 'x' + i + 'InjTot'],
        ['⚠ Aviso ' + M + ' – recebe de gerador fora da lista?', 'G', 30, 'x' + i + 'Fora', 1],
        ['XML grande – Energia compensada ' + M + ' (kWh)', 'G', 13, 'x' + i + 'Comp'], ['XML grande – Saldo anterior ' + M + ' (kWh)', 'G', 13, 'x' + i + 'SalAnt'], ['XML grande – Saldo atual ' + M + ' (kWh)', 'G', 13, 'x' + i + 'Sal'],
        ['XML pequeno – Consumo na fatura CEMIG de ' + M + ' (kWh)', 'G', 14, 'x' + i + 'FCons'], ['XML pequeno – Energia compensada na fatura CEMIG de ' + M + ' (kWh)', 'G', 14, 'x' + i + 'FKwh'],
        ['XML pequeno – Valor da fatura CEMIG de ' + M + ' (R$)', 'G', 14, 'x' + i + 'FTot']);
    });
    return c.concat([
      ['Primeiro mês de uso no rateio', 'C', 14, 'primeiro'], ['Último mês de uso com injeção', 'C', 14, 'ultimoInj'],
      ['Gerador onde foi encontrado', 'C', 32, 'geradores', 1], ['Encontrado em', 'C', 18, 'onde'],
      ['XML grande – Pasta / arquivo', 'B', 56, 'gArq', 1], ['XML grande – Quota', 'B', 12, 'gQuota'], ['XML grande – Histórico por período de uso (recebimento kWh)', 'B', 40, 'gHist', 1],
      ['XML pequeno – Pasta / arquivo', 'S', 44, 'pArq', 1], ['XML pequeno – Mês da conta', 'S', 12, 'pMes'], ['XML pequeno – Emissão', 'S', 12, 'pEmis'], ['XML pequeno – Vencimento', 'S', 12, 'pVenc'],
      ['XML pequeno – Energia compensada (kWh)', 'S', 14, 'pKwh'], ['XML pequeno – Valor compensado na fatura (R$)', 'S', 16, 'pRs'],
      ['XML pequeno – Valor total da fatura (R$)', 'S', 14, 'pTot'], ['XML pequeno – Nota fiscal', 'S', 13, 'pNf']
    ]);
  }
  function valoresNovos(r) {
    function um(lista) { return lista.length === 0 ? '—' : lista.length === 1 ? lista[0] : lista.map(function (v) { return typeof v === 'number' ? br(v) : String(v); }).join('\n'); }
    var p = r.pequeno;
    return { titulo: r.titulo, justificativa: r.justificativa, refTem: r.ref.tem ? 'Sim' : 'Não', refKwh: r.ref.kwh, segTem: r.seg.tem ? 'Sim' : 'Não', segKwh: r.seg.kwh,
      primeiro: r.primeiro, ultimoInj: r.ultimoInj, geradores: r.geradores.join('\n') || '—', onde: r.onde,
      gArq: r.grande.arquivos.join('\n') || '—', gQuota: r.grande.quotas.join(' | ') || '—', gHist: r.grande.historico.join('\n') || '—',
      pArq: um(p.map(function (x) { return x.arq; })), pMes: um(p.map(function (x) { return x.mes; })), pEmis: um(p.map(function (x) { return x.emis; })), pVenc: um(p.map(function (x) { return x.venc; })),
      pKwh: um(p.map(function (x) { return x.kwh; })), pRs: um(p.map(function (x) { return x.rs; })), pTot: um(p.map(function (x) { return x.tot; })), pNf: um(p.map(function (x) { return x.nf; })),
      _x: (r.gxs || []).reduce(function (o, g, i) {
        o['x' + i + 'Gerar'] = g.gerar;
        o['x' + i + 'Cons'] = g.tem ? g.cons : '—'; o['x' + i + 'Rec'] = g.tem ? g.rec : '—';
        o['x' + i + 'InjTot'] = g.injTot != null ? g.injTot : (g.aberto ? 'mês ainda não fechado' : '—');
        o['x' + i + 'Fora'] = g.fora ? '⚠ Sim: ' + br0(g.fora) + ' kWh vieram de gerador que não está na lista (a pasta só tem ' + br0(g.rec) + ' de ' + br0(g.injTot) + ' kWh). Para gerar a fatura, use a injeção total.' : (g.injTot != null ? 'Não' : '—'); o['x' + i + 'Comp'] = g.tem ? g.comp : '—';
        o['x' + i + 'SalAnt'] = g.tem ? g.salAnt : '—'; o['x' + i + 'Sal'] = g.tem ? (g.aberto ? 'mês ainda não fechado no XML' : g.sal) : '—';
        o['x' + i + 'FCons'] = g.fCons != null ? g.fCons : '—'; o['x' + i + 'FKwh'] = g.fCons != null ? g.fKwh : '—'; o['x' + i + 'FTot'] = g.fTot != null ? g.fTot : '—';
        return o;
      }, {}) };
  }
  function celulaOriginal(v) {
    if (v instanceof Date) return { t: 'd', v: v, z: 'dd/mm/yyyy' };
    if (typeof v === 'number') return Number.isInteger(v) && Math.abs(v) >= 1e10 ? { t: 's', v: String(v) } : { t: 'n', v: v };
    return { t: 's', v: v == null ? '' : String(v).replace(/\r\n?/g, '\n') };
  }
  /** Nota da data em que os XMLs foram baixados. */
  function notaXml(res) {
    if (!res.dataXml) return '';
    var m = res.tipo === 'faturas' ? rotCurto(res.mes) : rotCurto(proximoMes(res.mes));
    return 'Atenção: os XMLs (Relatório GD e faturas diárias) foram baixados em ' + res.dataXml + '. Faturas de ' + m +
      ' emitidas depois dessa data podem não aparecer nesta auditoria; com um XML novo, os dados podem mudar.';
  }
  /** Colunas fixas do cliente (onde vai a cor da Legenda 2): do início até a última entre ID/Nome/CPF/Instalação. */
  function colunasCliente(plan) {
    var ult = plan.idx.inst;
    plan.cab.forEach(function (h, c) { var n = norm(h); if (c <= 5 && (/^id$/.test(n) || /nome|cliente|titular/.test(n) || /cpf|cnpj/.test(n) || /^instala/.test(n))) ult = Math.max(ult, c); });
    return Math.max(ult, 0) + 1;
  }

  function gerarExcel(res, X) {
    var plan = res.plan, mes = res.mes, tipo = res.tipo || 'contratos', um = tipo === 'faturas';
    var cols = colunasNovas(mes, tipo), nOrig = plan.cab.length, wb = X.utils.book_new(), classes = res.classes || ['verde', 'azul', 'amarelo', 'vermelho'];
    var enc = X.utils.encode_cell, A = rotCurto(mes), B = um ? null : rotCurto(proximoMes(mes)), nota = notaXml(res);
    var LEG2 = LEGENDA2(A, B), corLeg2 = {}; LEG2.forEach(function (x) { corLeg2[x.nome] = x; });
    var temLeg2 = !!res.contagem2;
    if (temLeg2) cols = cols.concat([[um ? 'Legenda 2 – O que fazer (saldo no sistema e injeção no XML)' : 'Legenda 2 – Fatura no sistema (' + A + ' e ' + B + ')', 'L', 60, 'leg2', 1]]);
    var oQue = um ? 'Faturas pendentes' : 'Contratos sem faturas';
    var abaDados = um ? 'Faturas pendentes' : 'Faturas não geradas';

    /* Resumo */
    var R = [['Auditoria XML – ' + oQue + ' (' + A + ') – por período de uso' + (res.anterior ? ' – REVISADA' : '')], ['Linhas auditadas', '', res.auditadas], [nota], ['Classificação (Legenda 1 – XML)', 'O que significa', 'Quantidade']];
    if (res.anterior) R.splice(2, 0, ['Revisão da auditoria anterior', '"' + res.anterior.nome + '" (aba "Auditoria anterior")', '']);
    var corR = {}, branco = {};
    classes.forEach(function (k) { corR[R.length] = CL[k].cor; R.push([res.textos[k].titulo, res.textos[k].explica, res.contagem[k]]); });
    var hRev = -1;
    if (res.revisao) {
      R.push([]); hRev = R.length; R.push(['Revisão (coluna "Revisão" na aba ' + abaDados + ')', '', 'Quantidade']);
      R.push([REV.cont, '', res.revisao.cont]); R.push([REV.novo, '', res.revisao.novo]); R.push([REV.ant, '', res.revisao.ant]);
    }
    R.push([]); var hAm = R.length; R.push(['Detalhe do amarelo', '', 'Quantidade']);
    Object.keys(res.subAmarelo).sort().forEach(function (k) { R.push([k, '', res.subAmarelo[k]]); });
    var hL2 = -1;
    if (temLeg2) {
      R.push([]); hL2 = R.length; R.push([um ? 'Legenda 2 – O que fazer' : 'Legenda 2 – Fatura no sistema', res.gatewayNome ? 'Planilha do gateway: ' + res.gatewayNome : '', 'Quantidade']);
      LEG2.forEach(function (x) { if (res.contagem2[x.nome]) { corR[R.length] = x.cor; if (x.letra === 'FFFFFF') branco[R.length] = 1; R.push([x.nome, x.texto, res.contagem2[x.nome]]); } });
    }
    R.push([]); var hL3 = R.length; R.push(['Legenda 3 – Ouvidoria indicada', 'Coluna A da aba ' + abaDados, 'Quantidade']);
    var c3 = res.contagem3 || {}, cor3r = {}; LEGENDA3.forEach(function (x) { cor3r[x.nome] = x.cor; });
    Object.keys(c3).sort(function (a, b) { return c3[b] - c3[a]; }).forEach(function (k3) { corR[R.length] = cor3r[k3] || 'FFE699'; R.push([k3, '', c3[k3]]); });
    if (res.fora) { R.push([]); corR[R.length] = 'FFC000'; R.push(['⚠ Recebem de gerador fora da lista', 'A injeção total do mês (pela conta do saldo) é maior que a soma dos geradores da pasta: parte da energia veio de um gerador que não está na lista. Filtre a coluna "⚠ Aviso" na aba ' + abaDados + '. Para gerar a fatura, use a injeção total, a compensação e o saldo do XML.', res.fora]); }
    R.push([]); var hG = R.length; R.push(['Gerador onde a instalação foi encontrada', '', 'Instalações']);
    Object.keys(res.porGerador).sort(function (a, b) { return res.porGerador[b] - res.porGerador[a]; }).forEach(function (g) { R.push([g, '', res.porGerador[g]]); });
    R.push([]); var hP = R.length; R.push(['Arquivos lidos (pasta do gerador \\ relatório)', 'Linhas no XML grande / faturas no XML pequeno', 'Arquivos']);
    res.pastas.forEach(function (p) { R.push([p.pasta, p.linhas + ' linhas / ' + p.faturas + ' faturas', p.arquivos]); });
    var wr = X.utils.aoa_to_sheet(R);
    Object.keys(wr).forEach(function (a) {
      if (a[0] === '!') return; var c = X.utils.decode_cell(a), st = { alignment: { wrapText: true, vertical: 'center' } };
      if (c.r === 0) st.font = { bold: true, sz: 14 };
      var rn = res.anterior ? 1 : 0;
      if (c.r === 2 + rn) st.font = { bold: true, color: { rgb: 'C00000' } };
      if (res.anterior && c.r === 2) st.font = { bold: true, color: { rgb: '7030A0' } };
      if (c.r === 3 + rn || c.r === hAm || c.r === hG || c.r === hP || c.r === hL2 || c.r === hL3 || c.r === hRev) { st.font = { bold: true, color: { rgb: 'FFFFFF' } }; st.fill = { patternType: 'solid', fgColor: { rgb: '404040' } }; }
      if (corR[c.r] && c.c === 0) { st.fill = { patternType: 'solid', fgColor: { rgb: corR[c.r] } }; st.font = { bold: true, color: { rgb: branco[c.r] ? 'FFFFFF' : '000000' } }; }
      wr[a].s = st;
    });
    var rn2 = res.anterior ? 1 : 0;
    wr['!merges'] = nota ? [{ s: { r: 2 + rn2, c: 0 }, e: { r: 2 + rn2, c: 2 } }] : [];
    wr['!rows'] = []; if (nota) wr['!rows'][2 + rn2] = { hpt: 34 };
    wr['!cols'] = [{ wch: 62 }, { wch: 80 }, { wch: 14 }];
    X.utils.book_append_sheet(wb, wr, 'Resumo XML');

    /* Legenda */
    var L = [['', 'Legenda – Auditoria XML (aba ' + abaDados + ')'], ['', nota], ['Cor', 'Classificação', 'O que significa']], corL = {}, cinza = {}, negrito = {};
    classes.forEach(function (k) { corL[L.length] = CL[k].cor; L.push(['', res.textos[k].titulo, res.textos[k].explica]); });
    L.push([]); cinza[L.length] = 1; L.push(['', 'Casos do amarelo (coluna Justificativa)', '']);
    var casos = [['Entrou no rateio depois', 'O primeiro mês de uso no rateio é depois de ' + (um ? A : B) + ', com ou sem injeção.'],
      ['Teve injeção antes e parou', 'Teve recebimento em meses anteriores a ' + A + ' e não teve em ' + A + (um ? '' : ' nem em ' + B) + '.'],
      ['Está no rateio com recebimento zero', 'Aparece em ' + A + (um ? '' : '/' + B) + ' no Relatório GD, mas o recebimento é zero.']];
    if (!um) casos.push(['Teve em ' + A + ' e não teve em ' + B, 'Recebeu em ' + A + ' e não recebeu em ' + B + ' – verificar.']);
    casos.forEach(function (x) { corL[L.length] = 'amarelo2'; L.push(['', x[0], x[1]]); });
    L.push([]); cinza[L.length] = 1; L.push(['', 'Como ler as colunas', '']);
    var letra = function (c) { return X.utils.encode_col(c); };
    function faixa(g) { var i0 = -1, i1 = -1; cols.forEach(function (c, i) { if (c[1] === g) { if (i0 < 0) i0 = i; i1 = i; } }); return letra(2 + nOrig + i0) + (i1 > i0 ? ' a ' + letra(2 + nOrig + i1) : ''); } // a coluna A é a Legenda 3 e a B é a caixa Gerada
    var ler = [['Mês = período de uso', A + ' = período de uso ' + usoDe(mes) + (um ? '' : ' · ' + B + ' = período de uso ' + usoDe(proximoMes(mes))) + ' (Relatório GD).', null],
      ['Colunas ' + faixa('C') + ' (cinza)', 'Classificação, justificativa, injeção em ' + A + (um ? '' : ' e ' + B) + ' (Sim/Não e kWh), primeiro mês de uso no rateio, último mês com injeção, gerador e onde foi encontrado.', null],
      ['Colunas ' + faixa('B') + ' (azul)', 'XML grande – Relatório GD dentro do zip do gerador: pasta/arquivo, quota e histórico de recebimento (kWh) por período de uso.', 'DDEBF7'],
      ['Colunas ' + faixa('S') + ' (verde)', 'XML pequeno – fatura do dia (_AAAAMMDD.xml): pasta/arquivo, mês da conta, emissão, vencimento, energia compensada (kWh e R$), valor total e nota fiscal.', 'E2EFDA']];
    ler.push(['Colunas ' + faixa('G') + ' (roxo)', 'Valores do XML para gerar a fatura manualmente' + (um ? '' : ', um bloco para ' + A + ' e outro para ' + B) + ': "Gerar fatura … com os valores do XML?" = Sim quando o XML mostra injeção ou saldo no mês e não há fatura desse mês no sistema (filtre por Sim). Do XML grande: consumo, injeção recebida, energia compensada, saldo anterior e atual do período de uso (consumo, compensação e saldos são do cliente e não se somam entre geradores; a injeção soma). Do XML pequeno: consumo, energia compensada e valor da fatura da CEMIG do mês.', 'EDE3F5']);
    if (temLeg2) ler.push(['Coluna ' + faixa('L') + ' (laranja)', 'Legenda 2 – de onde veio a cor das colunas do cliente: status da fatura no sistema, consumo, injeção, quanto faltou e saldo.', 'FCE4D6']);
    ler.push(['Vários meses ou faturas', 'Cada um fica numa linha dentro da célula, do mais recente para o mais antigo, na mesma ordem em todas as colunas.', null],
      ['Colunas fixas', ('A coluna B (Fatura gerada manualmente?) tem a caixa ☐ Não gerada / ☑ Gerada só nas linhas que precisam ser geradas manualmente (' + (um ? 'Legenda 2 verde forte, verde fraco e azul' : '"Gerar fatura … com os valores do XML?" = Sim em algum mês') + '); nas outras fica "—". Ao gerar, troque para ☑ Gerada (a célula fica verde). Numa auditoria revisada, as marcadas continuam marcadas. ') + 'A coluna A (Legenda 3 – Ouvidoria indicada) e as colunas do cliente até a Instalação ficam fixas ao rolar para o lado; o cabeçalho fica fixo ao rolar para baixo.', null]);
    ler.forEach(function (x) { if (x[2]) corL[L.length] = 'col:' + x[2]; negrito[L.length] = 1; L.push(['', x[0], x[1]]); });
    var leg2 = {};
    L.push([]); cinza[L.length] = 1; L.push(['', um ? 'Legenda 2 – O que fazer com a fatura pendente' : 'Legenda 2 – Fatura no sistema da empresa', '']);
    negrito[L.length] = 1; L.push(['', 'Onde fica', 'Nas colunas fixas do cliente' + (temLeg2 ? ', pintada automaticamente com a planilha do gateway de pagamento' + (res.gatewayNome ? ' (' + res.gatewayNome + ')' : '') + '. A coluna "Legenda 2" (no final) mostra de onde veio cada cor.' : '. Sem a planilha do gateway, a equipe pinta à mão conferindo no sistema.')]);
    LEG2.forEach(function (x) { leg2[L.length] = x; L.push(['', x.nome, x.texto]); });
    if (!um) { negrito[L.length] = 1; L.push(['', 'Como ler', ORDEM_LEGENDA2]); }
    else { negrito[L.length] = 1; L.push(['', 'Como ler', 'O saldo de geração é o da última fatura do cliente no sistema (o mês passado). A informação do mês (injeção ou saldo) vem do XML grande (Relatório GD). Verde forte = tem saldo e tem XML; verde fraco = tem saldo, sem XML; azul = sem saldo, com XML; vermelho = sem saldo e sem XML. A coluna B (Fatura gerada manualmente?) tem a caixa ☐/☑ só nas linhas que dá para gerar (verde forte, verde fraco e azul): marque ☑ Gerada quando gerar.']); }
    negrito[L.length] = 1; L.push(['', 'Como pintar no Excel', COMO_PINTAR]);
    var leg3 = {};
    L.push([]); cinza[L.length] = 1; L.push(['', 'Legenda 3 – Ouvidoria indicada (coluna A, fixa)', '']);
    negrito[L.length] = 1; L.push(['', 'Como usar', 'Filtre a coluna A para ver quem precisa de cada ouvidoria. Os números são os tipos de ouvidoria de clientes da plataforma Ouvidorias Cemig. Os prazos contam da data de assinatura do contrato (mesma regra da plataforma de ouvidorias), em dias úteis: sem sábados, domingos, feriados nacionais e feriados de Belo Horizonte (Sexta-feira da Paixão, Corpus Christi, 15/08 e 08/12). Quem não aparece em nenhum XML é 7 (cadastro) se o contrato ainda não está "Conectado"; se já está "Conectado de Distribuidora", a CEMIG concluiu o cadastro e é 8 (atraso de injeção). Contrato Cancelado ou com Desconexão Solicitada não abre ouvidoria. A data em que os XMLs foram baixados é a referência: "já pode abrir" ou "aguardar" (a coluna "Abrir a ouvidoria a partir de" traz a data). Quando cabem duas, aparecem as duas (ex.: "9 … + 6 …"); a coluna "Legenda 3 – Por que essa ouvidoria" (no final) explica.']);
    LEGENDA3.forEach(function (x) { leg3[L.length] = x; L.push(['', x.nome, x.texto]); });
    var wl = X.utils.aoa_to_sheet(L);
    for (var lr = 2; lr < L.length; lr++) {
      if (!L[lr].length) continue;
      for (var lc = 0; lc < 3; lc++) {
        var ad = enc({ r: lr, c: lc }); if (!wl[ad]) wl[ad] = { t: 's', v: '' };
        var st = { alignment: { wrapText: true, vertical: 'center' }, border: BORDAS };
        if (lr === 2 || cinza[lr]) { st.font = { bold: true, color: { rgb: 'FFFFFF' } }; st.fill = { patternType: 'solid', fgColor: { rgb: '404040' } }; }
        var cl = corL[lr];
        if (cl && cl.indexOf('col:') !== 0 && lc < 2) st.fill = { patternType: 'solid', fgColor: { rgb: cl === 'amarelo2' ? CL.amarelo.cor : cl } };
        if (cl && cl.indexOf('col:') === 0 && lc === 1) st.fill = { patternType: 'solid', fgColor: { rgb: cl.slice(4) } };
        if (leg3[lr] && lc < 2) { st.fill = { patternType: 'solid', fgColor: { rgb: leg3[lr].cor } }; st.font = { bold: true }; }
        if (leg2[lr] && lc < 2) { st.fill = { patternType: 'solid', fgColor: { rgb: leg2[lr].cor } }; st.font = { bold: true, color: { rgb: leg2[lr].letra } }; }
        if (lc === 1 && ((cl && cl !== 'amarelo2' && cl.indexOf('col:') !== 0) || negrito[lr])) st.font = { bold: true };
        wl[ad].s = st;
      }
    }
    wl[enc({ r: 0, c: 1 })].s = { font: { bold: true, sz: 14 } };
    if (nota) { wl[enc({ r: 1, c: 1 })].s = { font: { bold: true, color: { rgb: 'C00000' } }, alignment: { wrapText: true, vertical: 'center' } }; wl['!merges'] = [{ s: { r: 1, c: 1 }, e: { r: 1, c: 2 } }]; wl['!rows'] = [null, { hpt: 34 }]; }
    wl['!cols'] = [{ wch: 6 }, { wch: 62 }, { wch: 95 }];
    X.utils.book_append_sheet(wb, wl, 'Legenda');

    /* Dados – coluna A = Legenda 3 (ouvidoria indicada), fixa; depois as colunas originais e as novas */
    var O = 2, cor3 = {}, caixas = [];
    var PODE_GERAR = { 'Verde forte': 1, 'Verde fraco': 1, 'Azul': 1 }; LEGENDA3.forEach(function (x) { cor3[x.nome] = x.cor; });
    var ws = {}, linhasAltura = [{ hpt: 60 }], nCli = colunasCliente(plan);
    cols = cols.concat([['Legenda 3 – Abrir a ouvidoria a partir de', 'O', 14, 'ouvAbrir'], ['Legenda 3 – Por que essa ouvidoria', 'O', 55, 'ouvTexto', 1]]);
    ws[enc({ r: 0, c: 0 })] = { t: 's', v: 'Legenda 3 – Ouvidoria indicada', s: { font: { bold: true, color: { rgb: 'FFFFFF' } }, fill: { patternType: 'solid', fgColor: { rgb: CAB.O } },
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: BORDAS } };
    ws[enc({ r: 0, c: 1 })] = { t: 's', v: 'Fatura gerada manualmente?', s: { font: { bold: true, color: { rgb: 'FFFFFF' } }, fill: { patternType: 'solid', fgColor: { rgb: '7030A0' } },
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: BORDAS } };
    plan.cab.forEach(function (h, c) { ws[enc({ r: 0, c: c + O })] = { t: 's', v: h, s: { font: { bold: true }, alignment: { vertical: 'center', wrapText: true }, border: BORDAS } }; });
    cols.forEach(function (cdef, j) {
      ws[enc({ r: 0, c: O + nOrig + j })] = { t: 's', v: cdef[0], s: { font: { bold: true, color: { rgb: 'FFFFFF' } }, fill: { patternType: 'solid', fgColor: { rgb: CAB[cdef[1]] } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: BORDAS } };
    });
    plan.linhas.forEach(function (linha, i) {
      var r = i + 1, res_i = res.resultados[i];
      var l2 = res_i && res_i.leg2 ? corLeg2[res_i.leg2.nome] : null;
      var ov = res_i && res_i.ouv ? res_i.ouv.nome : '';
      var c3 = ov ? (cor3[ov] || cor3[ov.split(' + ')[0]] || 'FFE699') : null;
      ws[enc({ r: r, c: 0 })] = { t: 's', v: ov, s: { fill: c3 ? { patternType: 'solid', fgColor: { rgb: c3 } } : undefined,
        font: { bold: true }, border: BORDAS, alignment: { vertical: 'center', wrapText: true } } };
      linha.forEach(function (v, c) {
        var cel = celulaOriginal(v); cel.s = { alignment: { vertical: 'center' } };
        if (l2 && c < nCli) { cel.s.fill = { patternType: 'solid', fgColor: { rgb: l2.cor } }; cel.s.font = { color: { rgb: l2.letra } }; cel.s.border = BORDAS; }
        ws[enc({ r: r, c: c + O })] = cel;
      });
      {
        var precisa = res_i && (um && res_i.leg2 ? PODE_GERAR[res_i.leg2.nome] : (res_i.gxs || []).some(function (g) { return g && g.gerar === 'Sim'; }));
        var jaGerou = precisa && plan.geradas && plan.geradas[chaveLinha(plan, linha)];
        if (precisa) caixas.push(enc({ r: r, c: 1 }));
        ws[enc({ r: r, c: 1 })] = { t: 's', v: precisa ? (jaGerou ? '☑ Gerada' : '☐ Não gerada') : '—', s: { border: BORDAS, font: { bold: !!precisa, color: { rgb: precisa ? '000000' : '808080' } },
          fill: precisa ? { patternType: 'solid', fgColor: { rgb: 'EDE3F5' } } : undefined, alignment: { horizontal: 'center', vertical: 'center' } } };
      }
      if (!res_i) { linhasAltura[r] = { hidden: true }; return; }
      var vals = valoresNovos(res_i), cor = CL[res_i.classe].cor, nl = 2;
      Object.keys(vals._x).forEach(function (kx) { vals[kx] = vals._x[kx]; });
      if (res_i.leg2) vals.leg2 = res_i.leg2.texto;
      vals.ouvTexto = res_i.ouv ? res_i.ouv.texto : ''; vals.ouvAbrir = res_i.ouv && res_i.ouv.abrir ? res_i.ouv.abrir : '—';
      cols.forEach(function (cdef, j) {
        var v = vals[cdef[3]];
        var cel = typeof v === 'number' ? { t: 'n', v: v, z: '#,##0.00' } : { t: 's', v: v == null ? '' : v };
        var ger = (/Gerar$/.test(cdef[3]) && v === 'Sim') || (/Fora$/.test(cdef[3]) && /^⚠/.test(String(v)));
        var fundo = cdef[1] === 'L' ? 'FCE4D6' : cdef[1] === 'O' ? 'FBE5D6' : cdef[1] === 'G' ? (/Fora$/.test(cdef[3]) && ger ? 'FFC000' : ger ? 'C6ACD9' : 'EDE3F5') : cor;
        cel.s = { fill: { patternType: 'solid', fgColor: { rgb: fundo } }, border: BORDAS, font: { bold: j === 0 || ger },
          alignment: { horizontal: cdef[4] ? 'left' : 'center', vertical: 'center', wrapText: true } };
        ws[enc({ r: r, c: O + nOrig + j })] = cel;
        if (typeof v === 'string') nl = Math.max(nl, v.split('\n').length);
      });
      linhasAltura[r] = { hpt: Math.min(409, Math.max(45, 15 * nl + 15)) };
    });
    var ultima = enc({ r: plan.linhas.length, c: O + nOrig + cols.length - 1 });
    ws['!ref'] = 'A1:' + ultima;
    ws['!autofilter'] = { ref: ws['!ref'] };
    ws['!rows'] = linhasAltura;
    var largOrig = plan.cab.map(function (h, c) {
      var m = String(h).length; plan.linhas.slice(0, 300).forEach(function (l) { m = Math.max(m, String(l[c] == null ? '' : l[c]).length); });
      return { wch: Math.min(40, Math.max(8, m + 2)) };
    });
    ws['!cols'] = [{ wch: 26 }, { wch: 16 }].concat(largOrig, cols.map(function (c) { return { wch: c[2] }; }));
    ws['!freeze'] = { xSplit: O + (plan.idx.inst >= 0 ? plan.idx.inst : Math.min(3, nOrig - 1)) + 1, ySplit: 1 };
    X.utils.book_append_sheet(wb, ws, abaDados);
    res._caixas = { aba: wb.SheetNames.length, celulas: caixas, faixa: 'B2:B' + (plan.linhas.length + 1) };
    if (res.anterior && res.anterior.ws) X.utils.book_append_sheet(wb, res.anterior.ws, 'Auditoria anterior');
    wb.Workbook = { Views: [{ activeTab: 2 }] };
    return X.write(wb, { type: 'array', bookType: 'xlsx', compression: true, themeXLSX: TEMA_LEGENDA2 });
  }

  /** Faturas: põe a lista ☐ Não gerada / ☑ Gerada (validação de dados) nas células da coluna B que precisam ser geradas e pinta de verde as ☑. Precisa do JSZip; devolve Promise<Uint8Array>. */
  function comCaixas(bytes, res, JSZip) {
    var cx = res && res._caixas;
    if (!cx || !cx.celulas.length || !JSZip) return Promise.resolve(bytes);
    return JSZip.loadAsync(bytes).then(function (z) {
      var arq = 'xl/worksheets/sheet' + cx.aba + '.xml';
      return Promise.all([z.file(arq).async('string'), z.file('xl/styles.xml').async('string')]).then(function (t) {
        var xml = t[0], st = t[1], dxf = 0;
        var m = st.match(/<dxfs count="(\d+)"\s*\/>|<dxfs count="(\d+)">/);
        var novo = '<dxf><font><b/><color rgb="FF006100"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>';
        if (m && m[1] != null) { st = st.replace(m[0], '<dxfs count="1">' + novo + '</dxfs>'); }
        else if (m) { dxf = +m[2]; st = st.replace(m[0], '<dxfs count="' + (dxf + 1) + '">').replace('</dxfs>', novo + '</dxfs>'); }
        else { var ant = st.search(/<tableStyles|<colors|<extLst|<\/styleSheet>/); st = st.slice(0, ant) + '<dxfs count="1">' + novo + '</dxfs>' + st.slice(ant); }
        var cf = '<conditionalFormatting sqref="' + cx.faixa + '"><cfRule type="containsText" dxfId="' + dxf + '" priority="1" operator="containsText" text="☑"><formula>NOT(ISERROR(SEARCH("☑",B2)))</formula></cfRule></conditionalFormatting>';
        var dv = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Fatura gerada manualmente?" error="Escolha ☐ Não gerada ou ☑ Gerada." sqref="' + cx.celulas.join(' ') + '"><formula1>"☐ Não gerada,☑ Gerada"</formula1></dataValidation></dataValidations>';
        var pos = xml.search(/<hyperlinks|<rowBreaks|<colBreaks|<ignoredErrors|<printOptions|<pageMargins|<pageSetup|<headerFooter|<drawing|<legacyDrawing|<tableParts|<extLst|<\/worksheet>/);
        xml = xml.slice(0, pos) + cf + dv + xml.slice(pos);
        z.file(arq, xml); z.file('xl/styles.xml', st);
        return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      });
    });
  }

  function nomeArquivo(mes, tipo, revisada) { return nomeBase(mes, tipo).replace(/\.xlsx$/, revisada ? ' - revisada.xlsx' : '.xlsx'); }
  function nomeBase(mes, tipo) { return 'Auditoria XML - ' + (tipo === 'faturas' ? 'Faturas Pendentes ' : 'Contratos Pendentes ') + rotCurto(mes).replace('/', ' ') + '.xlsx'; }

  var api = {
    proximoMes: proximoMes, usoDe: usoDe, rotCurto: rotCurto, rotLongo: rotLongo, mesDoTexto: mesDoTexto, digitos: digitos,
    tipoXml: tipoXml, lerRelatorioGD: lerRelatorioGD, lerFaturas: lerFaturas, interpretarPlanilha: interpretarPlanilha, eSemFatura: eSemFatura,
    auditar: auditar, gerarExcel: gerarExcel, comCaixas: comCaixas, lerGateway: lerGateway, classificarLegenda2: classificarLegenda2, legenda2: LEGENDA2, legenda3: LEGENDA3, mesclarRevisao: mesclarRevisao, nomeArquivo: nomeArquivo, textosClasses: textosClasses, CORES: CL, nomeGerador: nomeGerador
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.AuditoriaXML = api;
})(this);
