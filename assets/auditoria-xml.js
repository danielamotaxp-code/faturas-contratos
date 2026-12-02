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
        quota: tag(l, 'Quota'), posto: tag(l, 'Posto_horario'), comp: num(tag(l, 'Qtd_compensacao')),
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
        tot: numBR(tag(f, 'DGV_TOTAL_FINAL')), nf: tag(f, 'DGV_NOTA_FISCAL'), kwh: r2(kwh), rs: r2(Math.abs(rs)) });
    }
    return out;
  }

  /* ---------------- planilha de contratos ---------------- */
  /** matriz = linhas da aba (a primeira com "Instalação" é o cabeçalho). */
  function interpretarPlanilha(matriz) {
    var h = -1;
    for (var i = 0; i < Math.min(matriz.length, 20); i++) {
      if ((matriz[i] || []).some(function (c) { return /^instala/.test(norm(c)); })) { h = i; break; }
    }
    if (h < 0) return null;
    var cab = (matriz[h] || []).map(function (c) { return c == null ? '' : String(c); });
    while (cab.length && !cab[cab.length - 1]) cab.pop();
    // planilha que já passou por uma Auditoria XML: ignora as colunas da auditoria antiga (a partir de "Classificação" + "Justificativa")
    for (var k = 0; k < cab.length - 1; k++) {
      if (norm(cab[k]) === 'classificacao' && norm(cab[k + 1]) === 'justificativa') { cab = cab.slice(0, k); break; }
    }
    function col(teste) { for (var c = 0; c < cab.length; c++) if (teste(norm(cab[c]))) return c; return -1; }
    var idx = {
      inst: col(function (n) { return /^instala/.test(n); }),
      uc: col(function (n) { return n === 'uc' || /unidade consumidora/.test(n); }),
      nome: col(function (n) { return /nome/.test(n); }),
      mesRef: col(function (n) { return /mes de refer/.test(n); }),
      status: col(function (n) { return /status/.test(n); }),
      usina: col(function (n) { return /usina/.test(n); })
    };
    var linhas = matriz.slice(h + 1).filter(function (l) { return (l || []).some(function (c) { return c != null && String(c).trim() !== ''; }); })
      .map(function (l) { var r = []; for (var c = 0; c < cab.length; c++) r.push(l[c] == null ? '' : l[c]); return r; });
    return { cab: cab, linhas: linhas, idx: idx };
  }
  function eSemFatura(plan, linha) { return plan.idx.mesRef < 0 || norm(linha[plan.idx.mesRef]) === 'contrato sem faturas'; }

  /* ---------------- auditoria ---------------- */
  var CL = {
    verde: { cor: 'C6EFCE', n: 1 }, azul: { cor: 'BDD7EE', n: 2 }, amarelo: { cor: 'FFEB9C', n: 3 }, vermelho: { cor: 'FFC7CE', n: 4 }
  };
  /** Legenda 2 (fatura no sistema da empresa) – mesmas cores da planilha de Faturas Pendentes. a = mês de referência, b = mês seguinte (ex.: OUT/2026, NOV/2026). */
  function LEGENDA2(a, b) {
    return [
      { nome: 'Verde', cor: '00B050', letra: 'FFFFFF', texto: 'Possui fatura em ' + a + ' e em ' + b + '.' },
      { nome: 'Amarelo forte', cor: 'FFFF00', letra: '000000', texto: 'Possui fatura só em ' + a + ' (não tem em ' + b + ') · com saldo de geração.' },
      { nome: 'Amarelo fraco', cor: 'FFFF99', letra: '000000', texto: 'Possui fatura só em ' + a + ' (não tem em ' + b + ') · sem saldo de geração.' },
      { nome: 'Azul forte', cor: '0070C0', letra: 'FFFFFF', texto: 'Possui fatura só em ' + b + ' (não tem em ' + a + ') · com saldo de geração.' },
      { nome: 'Azul fraco', cor: '99C6E6', letra: '000000', texto: 'Possui fatura só em ' + b + ' (não tem em ' + a + ') · sem saldo de geração.' },
      { nome: 'Roxo forte', cor: '7030A0', letra: 'FFFFFF', texto: 'Sem fatura em ' + b + ' · boleto de ' + a + ' cancelado · com saldo de geração. Pode receber boleto nas duas cooperativas.' },
      { nome: 'Lilás fraco', cor: 'C6ACD9', letra: '000000', texto: 'Sem fatura em ' + b + ' · boleto de ' + a + ' cancelado · sem saldo de geração. Poderia receber boleto nas duas cooperativas se surgir saldo.' },
      { nome: 'Laranja', cor: 'FFC000', letra: '000000', texto: 'Possui fatura em ' + a + ', em ' + b + ' ou nos dois, mas com a injeção zerada ou baixa (sem a injeção correta) – o cliente não recebeu o desconto. Pode ser por não ter tido injeção ou por não ter voltado a ser conectado.' },
      { nome: 'Vermelho', cor: 'FF0000', letra: 'FFFFFF', texto: 'Sem fatura em ambos os meses (' + a + ' e ' + b + ').' }
    ];
  }
  var COMO_PINTAR = 'Selecione as células do cliente, clique na setinha do balde (Cor de Preenchimento) e use as "Cores do Tema": a primeira fileira tem as cores fortes, na ordem verde, amarelo, azul, roxo, laranja e vermelho (Ênfase 1 a 6); para o tom fraco, use a cor "Mais Claro 60%" (duas fileiras abaixo) do amarelo, do azul ou do roxo. Para letra branca (verde, azul forte, roxo forte e vermelho), use a cor da fonte branca.';
  /* Paleta do balde de tinta (Cores do Tema) = cores da Legenda 2: Ênfase 1 verde, 2 amarelo, 3 azul, 4 roxo, 5 laranja, 6 vermelho */
  var TEMA_LEGENDA2 = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\"><a:themeElements><a:clrScheme name=\"Legenda Auditoria XML\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2><a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2><a:accent1><a:srgbClr val=\"00B050\"/></a:accent1><a:accent2><a:srgbClr val=\"FFFF00\"/></a:accent2><a:accent3><a:srgbClr val=\"0070C0\"/></a:accent3><a:accent4><a:srgbClr val=\"7030A0\"/></a:accent4><a:accent5><a:srgbClr val=\"FFC000\"/></a:accent5><a:accent6><a:srgbClr val=\"FF0000\"/></a:accent6><a:hlink><a:srgbClr val=\"0000FF\"/></a:hlink><a:folHlink><a:srgbClr val=\"800080\"/></a:folHlink></a:clrScheme><a:fontScheme name=\"Office\"><a:majorFont><a:latin typeface=\"Cambria\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/><a:font script=\"Jpan\" typeface=\"ＭＳ Ｐゴシック\"/><a:font script=\"Hang\" typeface=\"맑은 고딕\"/><a:font script=\"Hans\" typeface=\"宋体\"/><a:font script=\"Hant\" typeface=\"新細明體\"/><a:font script=\"Arab\" typeface=\"Times New Roman\"/><a:font script=\"Hebr\" typeface=\"Times New Roman\"/><a:font script=\"Thai\" typeface=\"Tahoma\"/><a:font script=\"Ethi\" typeface=\"Nyala\"/><a:font script=\"Beng\" typeface=\"Vrinda\"/><a:font script=\"Gujr\" typeface=\"Shruti\"/><a:font script=\"Khmr\" typeface=\"MoolBoran\"/><a:font script=\"Knda\" typeface=\"Tunga\"/><a:font script=\"Guru\" typeface=\"Raavi\"/><a:font script=\"Cans\" typeface=\"Euphemia\"/><a:font script=\"Cher\" typeface=\"Plantagenet Cherokee\"/><a:font script=\"Yiii\" typeface=\"Microsoft Yi Baiti\"/><a:font script=\"Tibt\" typeface=\"Microsoft Himalaya\"/><a:font script=\"Thaa\" typeface=\"MV Boli\"/><a:font script=\"Deva\" typeface=\"Mangal\"/><a:font script=\"Telu\" typeface=\"Gautami\"/><a:font script=\"Taml\" typeface=\"Latha\"/><a:font script=\"Syrc\" typeface=\"Estrangelo Edessa\"/><a:font script=\"Orya\" typeface=\"Kalinga\"/><a:font script=\"Mlym\" typeface=\"Kartika\"/><a:font script=\"Laoo\" typeface=\"DokChampa\"/><a:font script=\"Sinh\" typeface=\"Iskoola Pota\"/><a:font script=\"Mong\" typeface=\"Mongolian Baiti\"/><a:font script=\"Viet\" typeface=\"Times New Roman\"/><a:font script=\"Uigh\" typeface=\"Microsoft Uighur\"/><a:font script=\"Geor\" typeface=\"Sylfaen\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/><a:font script=\"Jpan\" typeface=\"ＭＳ Ｐゴシック\"/><a:font script=\"Hang\" typeface=\"맑은 고딕\"/><a:font script=\"Hans\" typeface=\"宋体\"/><a:font script=\"Hant\" typeface=\"新細明體\"/><a:font script=\"Arab\" typeface=\"Arial\"/><a:font script=\"Hebr\" typeface=\"Arial\"/><a:font script=\"Thai\" typeface=\"Tahoma\"/><a:font script=\"Ethi\" typeface=\"Nyala\"/><a:font script=\"Beng\" typeface=\"Vrinda\"/><a:font script=\"Gujr\" typeface=\"Shruti\"/><a:font script=\"Khmr\" typeface=\"DaunPenh\"/><a:font script=\"Knda\" typeface=\"Tunga\"/><a:font script=\"Guru\" typeface=\"Raavi\"/><a:font script=\"Cans\" typeface=\"Euphemia\"/><a:font script=\"Cher\" typeface=\"Plantagenet Cherokee\"/><a:font script=\"Yiii\" typeface=\"Microsoft Yi Baiti\"/><a:font script=\"Tibt\" typeface=\"Microsoft Himalaya\"/><a:font script=\"Thaa\" typeface=\"MV Boli\"/><a:font script=\"Deva\" typeface=\"Mangal\"/><a:font script=\"Telu\" typeface=\"Gautami\"/><a:font script=\"Taml\" typeface=\"Latha\"/><a:font script=\"Syrc\" typeface=\"Estrangelo Edessa\"/><a:font script=\"Orya\" typeface=\"Kalinga\"/><a:font script=\"Mlym\" typeface=\"Kartika\"/><a:font script=\"Laoo\" typeface=\"DokChampa\"/><a:font script=\"Sinh\" typeface=\"Iskoola Pota\"/><a:font script=\"Mong\" typeface=\"Mongolian Baiti\"/><a:font script=\"Viet\" typeface=\"Arial\"/><a:font script=\"Uigh\" typeface=\"Microsoft Uighur\"/><a:font script=\"Geor\" typeface=\"Sylfaen\"/></a:minorFont></a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"50000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs><a:gs pos=\"35000\"><a:schemeClr val=\"phClr\"><a:tint val=\"37000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:tint val=\"15000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"16200000\" scaled=\"1\"/></a:gradFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"100000\"/><a:shade val=\"100000\"/><a:satMod val=\"130000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:tint val=\"50000\"/><a:shade val=\"100000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"16200000\" scaled=\"0\"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"><a:shade val=\"95000\"/><a:satMod val=\"105000\"/></a:schemeClr></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:ln w=\"25400\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:ln w=\"38100\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"20000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"38000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"23000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"35000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"23000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"35000\"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst=\"orthographicFront\"><a:rot lat=\"0\" lon=\"0\" rev=\"0\"/></a:camera><a:lightRig rig=\"threePt\" dir=\"t\"><a:rot lat=\"0\" lon=\"0\" rev=\"1200000\"/></a:lightRig></a:scene3d><a:sp3d><a:bevelT w=\"63500\" h=\"25400\"/></a:sp3d></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"40000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs><a:gs pos=\"40000\"><a:schemeClr val=\"phClr\"><a:tint val=\"45000\"/><a:shade val=\"99000\"/><a:satMod val=\"350000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"20000\"/><a:satMod val=\"255000\"/></a:schemeClr></a:gs></a:gsLst><a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"-80000\" r=\"50000\" b=\"180000\"/></a:path></a:gradFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"80000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"30000\"/><a:satMod val=\"200000\"/></a:schemeClr></a:gs></a:gsLst><a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults><a:spDef><a:spPr/><a:bodyPr/><a:lstStyle/><a:style><a:lnRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"3\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></a:style></a:spDef><a:lnDef><a:spPr/><a:bodyPr/><a:lstStyle/><a:style><a:lnRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"tx1\"/></a:fontRef></a:style></a:lnDef></a:objectDefaults><a:extraClrSchemeLst/></a:theme>";
  var ORDEM_LEGENDA2 = 'Regra das cores: cada situação tem uma cor; o tom forte é COM saldo de geração e o tom fraco é SEM saldo. Se o cliente se encaixar em mais de um caso, vale a primeira desta ordem: 1) roxo forte e lilás fraco (boleto cancelado); 2) laranja (injeção zerada ou baixa); 3) verde, amarelo e azul (fatura nos meses); 4) vermelho (sem fatura em ambos os meses).';

  function textosClasses(mes) {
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

  /**
   * dados = { grande: [{ger, rel, arq, linhas:[...]}], pequeno: [{ger, rel, arq, faturas:[...]}] }
   * opcoes = { soSemFatura: true }
   */
  function auditar(plan, dados, mes, opcoes) {
    opcoes = opcoes || {};
    var ref = usoDe(mes), seg = usoDe(proximoMes(mes)), T = textosClasses(mes), A = rotCurto(mes), B = rotCurto(proximoMes(mes));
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
      if (o && n) { k = 'verde'; j = 'Teve injeção em ' + A + ' (' + br(ro) + ' kWh) e em ' + B + ' (' + br(rn) + ' kWh).' + fat; }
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
      resultados.push({
        classe: k, titulo: T[k].titulo, justificativa: j,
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
      auditadas: cont.verde + cont.azul + cont.amarelo + cont.vermelho, textos: T };
  }

  /* ---------------- Excel ---------------- */
  var BORDA = { style: 'thin', color: { rgb: '808080' } };
  var BORDAS = { top: BORDA, bottom: BORDA, left: BORDA, right: BORDA };
  var CAB = { B: '1D5FC2', S: '1E874B', C: '404040' };

  function colunasNovas(mes) {
    var A = rotCurto(mes), B = rotCurto(proximoMes(mes));
    return [
      ['Classificação', 'C', 40], ['Justificativa', 'C', 60],
      ['Injeção em ' + A + ' (uso ' + usoDe(mes) + ')', 'C', 14], ['Recebimento ' + A + ' (kWh)', 'C', 14],
      ['Injeção em ' + B + ' (uso ' + usoDe(proximoMes(mes)) + ')', 'C', 14], ['Recebimento ' + B + ' (kWh)', 'C', 14],
      ['Primeiro mês de uso no rateio', 'C', 14], ['Último mês de uso com injeção', 'C', 14],
      ['Gerador onde foi encontrado', 'C', 32], ['Encontrado em', 'C', 18],
      ['XML grande – Pasta / arquivo', 'B', 56], ['XML grande – Quota', 'B', 12], ['XML grande – Histórico por período de uso (recebimento kWh)', 'B', 40],
      ['XML pequeno – Pasta / arquivo', 'S', 44], ['XML pequeno – Mês da conta', 'S', 12], ['XML pequeno – Emissão', 'S', 12], ['XML pequeno – Vencimento', 'S', 12],
      ['XML pequeno – Energia compensada (kWh)', 'S', 14], ['XML pequeno – Valor compensado na fatura (R$)', 'S', 16],
      ['XML pequeno – Valor total da fatura (R$)', 'S', 14], ['XML pequeno – Nota fiscal', 'S', 13]
    ];
  }
  function valoresNovos(r) {
    function um(lista) { return lista.length === 0 ? '—' : lista.length === 1 ? lista[0] : lista.map(function (v) { return typeof v === 'number' ? br(v) : String(v); }).join('\n'); }
    var p = r.pequeno;
    return [r.titulo, r.justificativa, r.ref.tem ? 'Sim' : 'Não', r.ref.kwh, r.seg.tem ? 'Sim' : 'Não', r.seg.kwh, r.primeiro, r.ultimoInj,
      r.geradores.join('\n') || '—', r.onde, r.grande.arquivos.join('\n') || '—', r.grande.quotas.join(' | ') || '—', r.grande.historico.join('\n') || '—',
      um(p.map(function (x) { return x.arq; })), um(p.map(function (x) { return x.mes; })), um(p.map(function (x) { return x.emis; })), um(p.map(function (x) { return x.venc; })),
      um(p.map(function (x) { return x.kwh; })), um(p.map(function (x) { return x.rs; })), um(p.map(function (x) { return x.tot; })), um(p.map(function (x) { return x.nf; }))];
  }
  function celulaOriginal(v) {
    if (v instanceof Date) return { t: 'd', v: v, z: 'dd/mm/yyyy' };
    if (typeof v === 'number') return Number.isInteger(v) && Math.abs(v) >= 1e10 ? { t: 's', v: String(v) } : { t: 'n', v: v };
    return { t: 's', v: v == null ? '' : String(v).replace(/\r\n?/g, '\n') };
  }

  function gerarExcel(res, X) {
    var plan = res.plan, mes = res.mes, cols = colunasNovas(mes), nOrig = plan.cab.length, wb = X.utils.book_new();
    var enc = X.utils.encode_cell;

    /* Resumo */
    var R = [['Auditoria XML – Contratos sem faturas (' + rotCurto(mes) + ') – por período de uso'], ['Linhas auditadas (Contrato sem faturas)', '', res.auditadas], [],
      ['Classificação', 'O que significa', 'Quantidade']];
    var corR = {};
    ['verde', 'azul', 'amarelo', 'vermelho'].forEach(function (k) { corR[R.length] = CL[k].cor; R.push([res.textos[k].titulo, res.textos[k].explica, res.contagem[k]]); });
    R.push([]); var hAm = R.length; R.push(['Detalhe da classificação 3 (amarelo)', '', 'Quantidade']);
    Object.keys(res.subAmarelo).sort().forEach(function (k) { R.push([k, '', res.subAmarelo[k]]); });
    R.push([]); var hG = R.length; R.push(['Gerador onde a instalação foi encontrada', '', 'Instalações']);
    Object.keys(res.porGerador).sort(function (a, b) { return res.porGerador[b] - res.porGerador[a]; }).forEach(function (g) { R.push([g, '', res.porGerador[g]]); });
    R.push([]); var hP = R.length; R.push(['Arquivos lidos (pasta do gerador \\ relatório)', 'Linhas no XML grande / faturas no XML pequeno', 'Arquivos']);
    res.pastas.forEach(function (p) { R.push([p.pasta, p.linhas + ' linhas / ' + p.faturas + ' faturas', p.arquivos]); });
    var wr = X.utils.aoa_to_sheet(R);
    Object.keys(wr).forEach(function (a) {
      if (a[0] === '!') return; var c = X.utils.decode_cell(a), st = { alignment: { wrapText: true, vertical: 'center' } };
      if (c.r === 0) st.font = { bold: true, sz: 14 };
      if (c.r === 3 || c.r === hAm || c.r === hG || c.r === hP) { st.font = { bold: true, color: { rgb: 'FFFFFF' } }; st.fill = { patternType: 'solid', fgColor: { rgb: '404040' } }; }
      if (corR[c.r] && c.c === 0) { st.fill = { patternType: 'solid', fgColor: { rgb: corR[c.r] } }; st.font = { bold: true }; }
      wr[a].s = st;
    });
    wr['!cols'] = [{ wch: 62 }, { wch: 80 }, { wch: 14 }];
    X.utils.book_append_sheet(wb, wr, 'Resumo XML');

    /* Legenda */
    var A = rotCurto(mes), B = rotCurto(proximoMes(mes));
    var L = [['', 'Legenda – Auditoria XML (aba Faturas não geradas)'], [], ['Cor', 'Classificação', 'O que significa']], corL = {}, cinza = {}, negrito = {};
    ['verde', 'azul', 'amarelo', 'vermelho'].forEach(function (k) { corL[L.length] = CL[k].cor; L.push(['', res.textos[k].titulo, res.textos[k].explica]); });
    L.push([]); cinza[L.length] = 1; L.push(['', 'Casos do amarelo (coluna Justificativa)', '']);
    [['Entrou no rateio depois', 'O primeiro mês de uso no rateio é depois de ' + B + ', com ou sem injeção nesses meses.'],
      ['Teve injeção antes e parou', 'Teve recebimento em meses anteriores a ' + A + ' e não teve em ' + A + ' nem em ' + B + '.'],
      ['Está no rateio com recebimento zero', 'Aparece em ' + A + ' ou ' + B + ' no Relatório GD, mas o recebimento é zero.'],
      ['Teve em ' + A + ' e não teve em ' + B, 'Recebeu em ' + A + ' e não recebeu em ' + B + ' – verificar.']].forEach(function (x) { corL[L.length] = 'amarelo2'; L.push(['', x[0], x[1]]); });
    L.push([]); cinza[L.length] = 1; L.push(['', 'Como ler as colunas', '']);
    var letra = function (c) { return X.utils.encode_col(c); };
    [['Mês = período de uso', A + ' = período de uso ' + usoDe(mes) + ' · ' + B + ' = período de uso ' + usoDe(proximoMes(mes)) + ' (Relatório GD).', null],
      ['Colunas ' + letra(nOrig) + ' a ' + letra(nOrig + 9) + ' (cinza)', 'Classificação, justificativa, injeção em ' + A + ' e ' + B + ' (Sim/Não e kWh), primeiro mês de uso no rateio, último mês com injeção, gerador e onde foi encontrado.', null],
      ['Colunas ' + letra(nOrig + 10) + ' a ' + letra(nOrig + 12) + ' (azul)', 'XML grande – Relatório GD dentro do zip do gerador: pasta/arquivo, quota e histórico de recebimento (kWh) por período de uso.', 'DDEBF7'],
      ['Colunas ' + letra(nOrig + 13) + ' a ' + letra(nOrig + 20) + ' (verde)', 'XML pequeno – fatura do dia (_AAAAMMDD.xml): pasta/arquivo, mês da conta, emissão, vencimento, energia compensada (kWh e R$), valor total e nota fiscal.', 'E2EFDA'],
      ['Vários meses ou faturas', 'Cada um fica numa linha dentro da célula, do mais recente para o mais antigo, na mesma ordem em todas as colunas.', null],
      ['Colunas fixas', 'As colunas do cliente até a Instalação ficam fixas ao rolar para o lado; o cabeçalho fica fixo ao rolar para baixo.', null]].forEach(function (x) { if (x[2]) corL[L.length] = 'col:' + x[2]; negrito[L.length] = 1; L.push(['', x[0], x[1]]); });
    // Legenda 2: fatura no sistema da empresa (classificação manual nas colunas fixas)
    var leg2 = {};
    L.push([]); cinza[L.length] = 1; L.push(['', 'Legenda 2 – Fatura no sistema da empresa (classificação manual)', '']);
    negrito[L.length] = 1; L.push(['', 'Onde pintar', 'Nas colunas fixas do cliente (ID, Nome do cliente, CPF/CNPJ e Instalação), conferindo no sistema da empresa as faturas de ' + A + ' e de ' + B + '. Quem classifica é a equipe; a plataforma só traz a legenda.']);
    LEGENDA2(A, B).forEach(function (x) { leg2[L.length] = x; L.push(['', x.nome, x.texto]); });
    negrito[L.length] = 1; L.push(['', 'Como ler', ORDEM_LEGENDA2]);
    negrito[L.length] = 1; L.push(['', 'Como pintar no Excel', COMO_PINTAR]);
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
        if (leg2[lr] && lc < 2) { st.fill = { patternType: 'solid', fgColor: { rgb: leg2[lr].cor } }; st.font = { bold: true, color: { rgb: leg2[lr].letra } }; }
        if (lc === 1 && ((cl && cl !== 'amarelo2' && cl.indexOf('col:') !== 0) || negrito[lr])) st.font = { bold: true };
        wl[ad].s = st;
      }
    }
    wl[enc({ r: 0, c: 1 })].s = { font: { bold: true, sz: 14 } };
    wl['!cols'] = [{ wch: 6 }, { wch: 62 }, { wch: 95 }];
    X.utils.book_append_sheet(wb, wl, 'Legenda');

    /* Faturas não geradas */
    var ws = {}, linhasAltura = [{ hpt: 60 }];
    plan.cab.forEach(function (h, c) { ws[enc({ r: 0, c: c })] = { t: 's', v: h, s: { font: { bold: true }, alignment: { vertical: 'center', wrapText: true }, border: BORDAS } }; });
    cols.forEach(function (cdef, j) {
      ws[enc({ r: 0, c: nOrig + j })] = { t: 's', v: cdef[0], s: { font: { bold: true, color: { rgb: 'FFFFFF' } }, fill: { patternType: 'solid', fgColor: { rgb: CAB[cdef[1]] } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: BORDAS } };
    });
    plan.linhas.forEach(function (linha, i) {
      var r = i + 1, res_i = res.resultados[i];
      linha.forEach(function (v, c) { var cel = celulaOriginal(v); cel.s = { alignment: { vertical: 'center' } }; ws[enc({ r: r, c: c })] = cel; });
      if (!res_i) { linhasAltura[r] = { hidden: true }; return; }
      var vals = valoresNovos(res_i), cor = CL[res_i.classe].cor, nl = 2;
      vals.forEach(function (v, j) {
        var esq = j === 0 || j === 1 || j === 8 || j === 10 || j === 12 || j === 13;
        var cel = typeof v === 'number' ? { t: 'n', v: v, z: '#,##0.00' } : { t: 's', v: v };
        cel.s = { fill: { patternType: 'solid', fgColor: { rgb: cor } }, border: BORDAS, font: { bold: j === 0 },
          alignment: { horizontal: esq ? 'left' : 'center', vertical: 'center', wrapText: true } };
        ws[enc({ r: r, c: nOrig + j })] = cel;
        if (typeof v === 'string') nl = Math.max(nl, v.split('\n').length);
      });
      linhasAltura[r] = { hpt: Math.min(409, Math.max(45, 15 * nl + 15)) };
    });
    var ultima = enc({ r: plan.linhas.length, c: nOrig + cols.length - 1 });
    ws['!ref'] = 'A1:' + ultima;
    ws['!autofilter'] = { ref: ws['!ref'] };
    ws['!rows'] = linhasAltura;
    var largOrig = plan.cab.map(function (h, c) {
      var m = String(h).length; plan.linhas.slice(0, 300).forEach(function (l) { m = Math.max(m, String(l[c] == null ? '' : l[c]).length); });
      return { wch: Math.min(40, Math.max(8, m + 2)) };
    });
    ws['!cols'] = largOrig.concat(cols.map(function (c) { return { wch: c[2] }; }));
    ws['!freeze'] = { xSplit: (plan.idx.inst >= 0 ? plan.idx.inst : Math.min(3, nOrig - 1)) + 1, ySplit: 1 };
    X.utils.book_append_sheet(wb, ws, 'Faturas não geradas');
    wb.Workbook = { Views: [{ activeTab: 2 }] };
    return X.write(wb, { type: 'array', bookType: 'xlsx', compression: true, themeXLSX: TEMA_LEGENDA2 });
  }

  function nomeArquivo(mes) { return 'Auditoria XML - Contratos Pendentes ' + rotCurto(mes).replace('/', ' ') + '.xlsx'; }

  var api = {
    proximoMes: proximoMes, usoDe: usoDe, rotCurto: rotCurto, rotLongo: rotLongo, mesDoTexto: mesDoTexto, digitos: digitos,
    tipoXml: tipoXml, lerRelatorioGD: lerRelatorioGD, lerFaturas: lerFaturas, interpretarPlanilha: interpretarPlanilha, eSemFatura: eSemFatura,
    auditar: auditar, gerarExcel: gerarExcel, legenda2: LEGENDA2, nomeArquivo: nomeArquivo, textosClasses: textosClasses, CORES: CL, nomeGerador: nomeGerador
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.AuditoriaXML = api;
})(this);
