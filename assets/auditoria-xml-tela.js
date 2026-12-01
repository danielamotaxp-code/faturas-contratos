/**
 * Auditoria XML — tela da aba (Faturas e Contratos).
 * Usa window.AuditoriaXML (lógica), window.FaturasApp (login, repositório, avisos), window.Google, window.JSZip e window.XLSX.
 *
 * Dados no repositório privado faturas-contratos-acessos:
 *   dados/auditoria-xml/indice.json                 lista das auditorias (mês, quem, quando, contagens, link do Google)
 *   dados/auditoria-xml/AAAA-MM/<id> - <nome>.xlsx   o Excel gerado
 */
(function () {
  'use strict';

  var AX = window.AuditoriaXML, APP = function () { return window.FaturasApp; };
  var IDX = 'dados/auditoria-xml/indice.json', PASTA = 'dados/auditoria-xml/';
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var est = { plan: null, planNome: '', planLink: '', arquivos: null, pastaNome: '', gerando: false, ultimo: null, lista: null, montado: false, modo: 'link' };

  var $ = function (s, el) { return (el || document).querySelector(s); };
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function n(v) { return Number(v || 0).toLocaleString('pt-BR'); }
  function hoje() { return new Date(); }
  function mesPadrao() { var d = hoje(); d.setDate(1); d.setMonth(d.getMonth() - 1); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); }
  function carimbo(d) { var p = function (x) { return ('0' + x).slice(-2); }; return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '-' + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds()); }
  function dataHora(iso) { var d = new Date(iso); return isNaN(d) ? '' : d.toLocaleDateString('pt-BR') + ' às ' + d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }); }
  function seguro(nome) { return String(nome).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Za-z0-9 ._-]+/g, '').replace(/\s+/g, ' ').trim(); }
  function esperar() { return new Promise(function (ok) { setTimeout(ok, 20); }); }
  var CORES = { verde: '#C6EFCE', azul: '#BDD7EE', amarelo: '#FFEB9C', vermelho: '#FFC7CE' };

  /* ---------------- explicação (passo a passo) ---------------- */
  function q(cor) { return '<span class="ax-q" style="background:' + CORES[cor] + ';display:inline-block;vertical-align:middle;margin-right:6px"></span>'; }
  var AJUDA =
    '<div class="card ax-ajuda">' +
      '<div class="card-titulo"><span class="selo">?</span><h3>Como fazer a auditoria</h3></div>' +
      '<ol class="ax-simples">' +
        '<li><b>Coloque a planilha de Contratos Pendentes do mês</b> (link do Google ou arquivo do Excel).</li>' +
        '<li><b>Confira o nome e o mês</b> que aparecem. Se a planilha não tiver nome, escreva um (ex.: Contratos Pendentes OUT 2026).</li>' +
        '<li><b>Escolha a pasta do mês com os XMLs da CEMIG</b> (ex.: "Auditoria XML - OUT 2026").</li>' +
        '<li><b>Clique em Gerar auditoria.</b></li>' +
      '</ol>' +
      '<p class="ax-simples-fim">Pronto: a plataforma confere se cada cliente sem fatura recebeu energia no mês e no mês seguinte, pinta cada um com uma cor ' +
        q('verde') + q('azul') + q('amarelo') + q('vermelho') + 'e gera um <b>Excel</b> para baixar (também dá para criar no Google). Ele fica salvo em <b>Auditorias salvas</b>, lá embaixo.</p>' +
      '<details class="ax-completa"><summary>Ver explicação completa</summary>' +

      '<h4>Para que serve</h4>' +
      '<p>Os contratos que aparecem como <b>"Contrato sem faturas"</b> na planilha de Contratos Pendentes do mês podem ter recebido injeção de energia mesmo sem fatura gerada na plataforma. ' +
      'Esta aba procura cada um desses clientes nos arquivos XML que baixamos da CEMIG e mostra se ele recebeu energia, de qual gerador, em qual arquivo e quanto (kWh). ' +
      'A regra da empresa é: <b>se teve injeção no mês de referência, tem que ter no mês seguinte</b>; se não teve, precisamos descobrir por quê. A auditoria aponta quem são; a investigação do motivo vem depois.</p>' +

      '<h4>O que você precisa ter antes</h4>' +
      '<ol>' +
        '<li><b>A planilha de Contratos Pendentes do mês</b> (ex.: "5 - Auditoria - Contratos Pendentes Faturamento OUT 2026"): pelo link do Google Planilhas ou pelo arquivo do Excel. Ela precisa ter a coluna <b>Instalação</b> e, de preferência, a coluna <b>Mês de referência</b> (é nela que fica escrito "Contrato sem faturas").</li>' +
        '<li><b>A pasta com os XMLs do mês, no seu computador</b>, organizada assim:' +
          '<pre class="ax-pre">Auditoria XML - OUT 2026\n├── 3000367960 - EMPREENDIMENTOS MAIA MARQUES LTDA   ← uma pasta para cada GERADOR (instalação - nome)\n│   └── 5025572026                                  ← pasta com o número do relatório\n│       ├── 5025572026.zip                          ← XML GRANDE (Relatório GD, fica dentro do zip)\n│       ├── 5025572026_20261031.xml                 ← XMLs PEQUENOS (faturas emitidas em cada dia)\n│       ├── 5025572026_20261103.xml\n│       └── …\n├── 3002032319 - Patricia das Dores Lopes\n│   └── …\n└── …</pre>' +
          'Não precisa descompactar o zip: a plataforma lê o Relatório GD direto de dentro dele.</li>' +
        '<li>Usar o <b>Google Chrome</b> ou o <b>Microsoft Edge</b> (são os navegadores que deixam o site ler uma pasta do computador).</li>' +
      '</ol>' +

      '<h4>Passo a passo</h4>' +
      '<ol>' +
        '<li><b>Planilha:</b> escolha "Link do Google Planilhas" (cole o link e clique em <b>Ler planilha</b>; se der erro de acesso, conecte o Google no portal) ou "Arquivo do Excel" (escolha o arquivo). ' +
          'A plataforma mostra quantas linhas leu e quantas têm "Contrato sem faturas" – são essas que serão auditadas. Se quiser auditar todas as linhas, desmarque a opção.</li>' +
        '<li><b>Nome da planilha e mês de referência:</b> o nome vem preenchido com o nome da planilha, e a plataforma lê dele o mês (ex.: "OUT 2026" → outubro/2026). ' +
          '<b>Se a planilha não tiver nome</b> ou estiver com um nome diferente, escreva o nome certo no campo (ex.: "Contratos Pendentes OUT 2026"). ' +
          'Confira sempre o <b>mês de referência</b> ao lado: é ele que vale. Embaixo aparece quais períodos de uso serão conferidos.</li>' +
        '<li><b>Pasta:</b> clique em <b>📁 Escolher pasta</b> e selecione a pasta do mês (a que tem as pastas dos geradores dentro). ' +
          'O navegador pergunta se o site pode ver os arquivos: clique em <b>Ver arquivos</b> / <b>Permitir</b>. <b>Os arquivos não são enviados para lugar nenhum</b>: são lidos aqui na sua tela. ' +
          'Aparece uma tabela com cada gerador, o número do relatório, se o zip foi encontrado e quantos XMLs pequenos ele tem. Se aparecer <b>"falta o zip"</b>, confira a pasta daquele gerador.</li>' +
        '<li><b>Gerar auditoria:</b> a plataforma lê arquivo por arquivo (mostra o andamento), cruza com a planilha e monta o Excel. Leva poucos segundos. ' +
          'No fim aparecem as quantidades de cada cor, os casos do amarelo e os botões <b>⬇ Baixar Excel</b> e <b>Criar planilha no Google</b>. A auditoria já fica salva na lista <b>Auditorias salvas</b>.</li>' +
      '</ol>' +

      '<h4>Como a plataforma confere</h4>' +
      '<ul>' +
        '<li>Vale sempre o <b>período de uso</b> do Relatório GD (o mês em que o crédito é usado pelo cliente). Ela confere o <b>mês de referência</b> e o <b>mês seguinte</b>. Ex.: auditoria de OUT/2026 → períodos de uso 2026/10 e 2026/11; de NOV/2026 → 2026/11 e 2026/12.</li>' +
        '<li>Procura cada cliente pela <b>Instalação</b>; se a planilha não tiver a instalação, procura pela <b>UC</b>.</li>' +
        '<li>Procura em <b>todos os geradores</b> da pasta (a coluna "Usina" da planilha nem sempre é o gerador onde o cliente está).</li>' +
        '<li><b>XML grande</b> (Relatório GD): traz, mês a mês, a quota do cliente e o <b>recebimento</b> (kWh injetado). A plataforma soma ponta e fora de ponta do mesmo mês. O relatório traz o histórico inteiro do gerador.</li>' +
        '<li><b>XMLs pequenos</b> (faturas do dia): mostram se saiu fatura para o cliente, com a energia compensada (kWh e R$), valor, vencimento e nota fiscal.</li>' +
      '</ul>' +

      '<h4>Classificação (cor das colunas novas)</h4>' +
      '<ul class="ax-leg-ajuda">' +
        '<li>' + q('verde') + '<b>1 – Teve injeção no mês de referência e no seguinte.</b></li>' +
        '<li>' + q('azul') + '<b>2 – Não teve no mês de referência, teve no seguinte</b> (começou a receber depois).</li>' +
        '<li>' + q('amarelo') + '<b>3 – Não teve em nenhum dos dois, mas aparece no rateio em outros meses.</b> A coluna Justificativa diz o caso: entrou no rateio depois (com ou sem injeção), teve injeção antes e parou, está no rateio com recebimento zero, ou teve no mês de referência e não teve no seguinte (verificar).</li>' +
        '<li>' + q('vermelho') + '<b>4 – Não aparece em nenhum mês, em nenhum XML.</b></li>' +
      '</ul>' +

      '<h4>O que é gerado</h4>' +
      '<p>Um Excel chamado <b>"Auditoria XML - Contratos Pendentes MÊS ANO.xlsx"</b>, com 3 abas:</p>' +
      '<ul>' +
        '<li><b>Resumo XML</b> – quantas linhas foram auditadas, quantas ficaram em cada cor, os casos do amarelo, em quais geradores os clientes foram encontrados e quantos registros foram lidos de cada pasta.</li>' +
        '<li><b>Legenda</b> – o significado de cada cor, os casos do amarelo e como ler as colunas.</li>' +
        '<li><b>Faturas não geradas</b> – a planilha original com as colunas novas no final: Classificação, Justificativa, Injeção e recebimento (kWh) no mês de referência e no seguinte, primeiro mês de uso no rateio, último mês com injeção, gerador, onde foi encontrado; ' +
          'colunas <b>azuis</b> do XML grande (pasta e arquivo, quota, histórico de recebimento por período de uso) e colunas <b>verdes</b> do XML pequeno (pasta e arquivo do dia, mês da conta, emissão, vencimento, energia compensada em kWh e R$, valor total, nota fiscal). ' +
          'Só as linhas auditadas aparecem (as outras ficam escondidas pelo filtro). O cabeçalho e as colunas do cliente até a Instalação ficam fixos. Quando há vários meses ou faturas, cada um fica numa linha dentro da célula, do mais recente para o mais antigo.</li>' +
      '</ul>' +

      '<h4>Depois de gerar</h4>' +
      '<ul>' +
        '<li><b>Auditorias salvas:</b> cada auditoria fica guardada na plataforma, separada por mês, para toda a equipe. Dá para <b>Baixar</b> de novo, <b>Criar no Google</b> / <b>Abrir no Google</b> e <b>Excluir</b> (pede confirmação).</li>' +
        '<li><b>Criar planilha no Google:</b> envia o Excel para o Google Drive de quem clicou, já como planilha do Google, com as cores. A planilha fica só com essa pessoa: para a equipe ver, compartilhe pelo próprio Google (botão Compartilhar).</li>' +
        '<li>Se gerar de novo para o mesmo mês (por exemplo, com mais XMLs), a nova auditoria aparece junto das anteriores; exclua a que não vale mais.</li>' +
      '</ul>' +

      '<h4>Se der algum problema</h4>' +
      '<ul>' +
        '<li><b>"Escolher pasta" não abre a pasta:</b> use o Chrome ou o Edge.</li>' +
        '<li><b>"Não encontrei uma aba com a coluna Instalação":</b> a planilha precisa ter uma coluna chamada Instalação.</li>' +
        '<li><b>Erro ao ler pelo link:</b> conecte o Google no portal ou envie o arquivo do Excel.</li>' +
        '<li><b>"Não encontrei nenhum XML grande":</b> a pasta escolhida não tem os zips dos geradores. Confira se escolheu a pasta do mês certa.</li>' +
        '<li><b>Mês errado:</b> corrija o mês de referência no passo 2 antes de gerar.</li>' +
      '</ul>' +
      '</details>' +
    '</div>';

  /* ---------------- montagem ---------------- */
  function montar() {
    var el = $('[data-painel="auditoria-xml"]');
    el.innerHTML = AJUDA +
      '<div class="card" style="margin-top:14px">' +
        '<div class="card-titulo"><span class="selo">X</span><h2>Auditoria XML – injeção de energia CEMIG</h2></div>' +
        '<p class="ajuda">Siga os 4 passos. Use o <b>Chrome</b> ou o <b>Edge</b>.</p>' +
        '<div class="ax-passos">' +
          '<div class="ax-passo"><div class="ax-num">1</div><div class="ax-corpo"><b>Planilha de Contratos Pendentes do mês</b>' +
            '<div class="segmentado" id="ax-modo" style="margin:6px 0"><button type="button" data-m="link" class="ativo">Link do Google Planilhas</button><button type="button" data-m="arquivo">Arquivo do Excel</button></div>' +
            '<div class="filtros" id="ax-linha-link"><input type="url" id="ax-link" class="campo campo-link" placeholder="Link da planilha (Google Planilhas)"><button class="btn" type="button" id="ax-ler-link">Ler planilha</button></div>' +
            '<div class="filtros" id="ax-linha-arq" hidden><input type="file" id="ax-arquivo" accept=".xlsx,.xls"></div>' +
            '<label class="ax-check"><input type="checkbox" id="ax-so-sem" checked> Auditar só as linhas <b>"Contrato sem faturas"</b> (coluna Mês de referência)</label>' +
            '<div id="ax-plan-info" class="dica"></div></div></div>' +
          '<div class="ax-passo"><div class="ax-num">2</div><div class="ax-corpo"><b>Nome da planilha e mês de referência</b>' +
            '<div class="filtros"><input type="text" id="ax-nome" class="campo campo-link" placeholder="Nome da planilha (ex.: Contratos Pendentes OUT 2026)">' +
            '<label class="ax-check" style="margin:0">Mês de referência <input type="month" id="ax-mes" class="campo" style="width:auto"></label></div>' +
            '<div class="dica" id="ax-mes-dica"></div></div></div>' +
          '<div class="ax-passo"><div class="ax-num">3</div><div class="ax-corpo"><b>Pasta dos XMLs do mês</b> <span class="dica" style="margin:0">(ex.: "Auditoria XML - OUT 2026", com uma pasta para cada gerador)</span>' +
            '<div class="filtros" style="margin-top:6px"><button class="btn" type="button" id="ax-pasta">📁 Escolher pasta</button><span class="dica" id="ax-pasta-nome" style="margin:0"></span></div>' +
            '<input type="file" id="ax-pasta-input" webkitdirectory directory multiple hidden>' +
            '<div id="ax-pasta-info"></div></div></div>' +
          '<div class="ax-passo"><div class="ax-num">4</div><div class="ax-corpo">' +
            '<div class="filtros"><button class="btn btn-primario" type="button" id="ax-gerar" disabled>Gerar auditoria</button><span class="dica" id="ax-progresso" style="margin:0"></span></div></div></div>' +
        '</div>' +
      '</div>' +
      '<div id="ax-resultado"></div>' +
      '<div class="card" style="margin-top:14px"><div class="card-titulo"><span class="selo">≡</span><h3>Auditorias salvas</h3></div>' +
        '<p class="ajuda">Cada auditoria gerada fica guardada aqui, por mês de referência, para baixar de novo ou abrir no Google.</p>' +
        '<div id="ax-lista"><p class="vazio">Carregando…</p></div></div>';

    $('#ax-mes').value = mesPadrao(); atualizarDicaMes();
    $('#ax-mes').addEventListener('change', function () { est.mesManual = true; atualizarDicaMes(); renderResultadoVazio(); });
    $('#ax-nome').addEventListener('input', function () { est.planNome = this.value.trim(); var m = AX.mesDoTexto(this.value); if (m) { $('#ax-mes').value = m; est.mesManual = false; } atualizarDicaMes(); podeGerar(); });
    Array.prototype.forEach.call(document.querySelectorAll('#ax-modo button'), function (b) {
      b.addEventListener('click', function () {
        est.modo = b.dataset.m;
        Array.prototype.forEach.call(document.querySelectorAll('#ax-modo button'), function (x) { x.classList.toggle('ativo', x === b); });
        $('#ax-linha-link').hidden = est.modo !== 'link'; $('#ax-linha-arq').hidden = est.modo !== 'arquivo';
      });
    });
    $('#ax-ler-link').addEventListener('click', lerLink);
    $('#ax-arquivo').addEventListener('change', lerArquivo);
    $('#ax-so-sem').addEventListener('change', mostrarPlanInfo);
    $('#ax-pasta').addEventListener('click', escolherPasta);
    $('#ax-pasta-input').addEventListener('change', function () { usarListaInput(this.files); });
    $('#ax-gerar').addEventListener('click', gerar);
    est.montado = true;
  }

  function atualizarDicaMes() {
    var m = $('#ax-mes').value, nome = ($('#ax-nome') && $('#ax-nome').value) || '', doNome = AX.mesDoTexto(nome);
    if (!m) { $('#ax-mes-dica').textContent = 'Escolha o mês de referência.'; return; }
    var txt = 'A auditoria vai conferir os períodos de uso ' + AX.usoDe(m) + ' (' + AX.rotCurto(m) + ') e ' + AX.usoDe(AX.proximoMes(m)) + ' (' + AX.rotCurto(AX.proximoMes(m)) + ').';
    if (!nome) txt += ' Se a planilha não tiver nome, escreva um aqui (ex.: Contratos Pendentes ' + AX.rotCurto(m).replace('/', ' ') + ').';
    else if (!doNome) txt += ' Não encontrei o mês no nome: confira o mês escolhido ao lado.';
    else if (doNome !== m) txt += ' Atenção: o nome indica ' + AX.rotCurto(doNome) + ', mas o mês escolhido é ' + AX.rotCurto(m) + '.';
    $('#ax-mes-dica').textContent = txt;
  }
  function podeGerar() { $('#ax-gerar').disabled = !(est.plan && est.arquivos && est.arquivos.length && $('#ax-mes').value && $('#ax-nome').value.trim()) || est.gerando; }

  /* ---------------- planilha ---------------- */
  function escolherAba(abas) { // { nome: matriz } -> melhor interpretação
    var melhor = null;
    Object.keys(abas).forEach(function (nome) {
      var p = AX.interpretarPlanilha(abas[nome]); if (!p) return;
      var pontos = p.linhas.length + (p.idx.mesRef >= 0 ? 1e6 : 0);
      if (!melhor || pontos > melhor.pontos) melhor = { nome: nome, plan: p, pontos: pontos };
    });
    return melhor;
  }
  function prepararPlan(p) {
    var R = window.Regras, cd = -1;
    p.cab.forEach(function (h, c) { if (cd < 0 && /cpf|cnpj/i.test(h)) cd = c; });
    if (cd >= 0 && R && R.corrigirDocumento) p.linhas.forEach(function (l) { if (l[cd] !== '') l[cd] = R.corrigirDocumento(l[cd]); });
    return p;
  }
  function usarPlanilha(melhor, nome, link) {
    if (!melhor) { est.plan = null; $('#ax-plan-info').innerHTML = '<span class="erro">Não encontrei uma aba com a coluna <b>Instalação</b> nessa planilha.</span>'; podeGerar(); return; }
    est.plan = prepararPlan(melhor.plan); est.planNome = nome; est.planLink = link || ''; est.planAba = melhor.nome;
    $('#ax-nome').value = nome || ''; var m = AX.mesDoTexto(nome); if (m) $('#ax-mes').value = m;
    atualizarDicaMes(); mostrarPlanInfo(); podeGerar();
  }
  function mostrarPlanInfo() {
    var p = est.plan; if (!p) return;
    var sem = p.linhas.filter(function (l) { return AX.eSemFatura(p, l); }).length, so = $('#ax-so-sem').checked;
    var aviso = p.idx.mesRef < 0 ? ' <span class="erro">A planilha não tem a coluna "Mês de referência": todas as linhas serão auditadas.</span>' : '';
    $('#ax-plan-info').innerHTML = '✔ Planilha lida (aba ' + esc(est.planAba) + '): ' + n(p.linhas.length) + ' linhas, ' +
      n(sem) + ' com "Contrato sem faturas". Serão auditadas <b>' + n(so && p.idx.mesRef >= 0 ? sem : p.linhas.length) + '</b>.' + aviso;
  }
  function lerLink() {
    var link = $('#ax-link').value.trim(), btn = $('#ax-ler-link'), app = APP();
    if (!link) { $('#ax-plan-info').innerHTML = '<span class="erro">Cole o link da planilha.</span>'; return; }
    btn.disabled = true; $('#ax-plan-info').textContent = 'Lendo a planilha…';
    window.Google.lerPlanilha(link, app.chaveGoogle()).then(function (g) { usarPlanilha(escolherAba(g.abas), g.titulo, g.link); })
      .catch(function (e) { $('#ax-plan-info').innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; })
      .then(function () { btn.disabled = false; });
  }
  function lerArquivo() {
    var f = this.files[0]; if (!f) return;
    $('#ax-plan-info').textContent = 'Lendo o arquivo…';
    f.arrayBuffer().then(function (buf) {
      var wb = window.XLSX.read(buf, { type: 'array', cellDates: true }), abas = {};
      wb.SheetNames.forEach(function (nm) { abas[nm] = window.XLSX.utils.sheet_to_json(wb.Sheets[nm], { header: 1, raw: true, defval: '' }); });
      usarPlanilha(escolherAba(abas), f.name.replace(/\.[^.]+$/, ''), '');
    }).catch(function (e) { $('#ax-plan-info').innerHTML = '<span class="erro">Não consegui ler o arquivo: ' + esc(e.message) + '</span>'; });
  }

  /* ---------------- pasta ---------------- */
  function escolherPasta() {
    if (!window.showDirectoryPicker) { $('#ax-pasta-input').click(); return; }
    window.showDirectoryPicker({ id: 'auditoria-xml', mode: 'read' }).then(function (h) {
      est.pastaNome = h.name; $('#ax-pasta-nome').textContent = 'Lendo a lista de arquivos…';
      var lista = [];
      function andar(dir, prefixo, prof) {
        var it = dir.values(), proximos = [];
        function passo() {
          return it.next().then(function (r) {
            if (r.done) return Promise.all(proximos);
            var e = r.value;
            if (e.kind === 'file') { if (/\.(zip|xml)$/i.test(e.name)) lista.push({ caminho: prefixo + e.name, obter: function () { return e.getFile(); } }); }
            else if (prof < 5) proximos.push(andar(e, prefixo + e.name + '/', prof + 1));
            return passo();
          });
        }
        return passo();
      }
      return andar(h, '', 0).then(function () { usarArquivos(lista); });
    }).catch(function (e) { if (e && e.name === 'AbortError') return; $('#ax-pasta-nome').textContent = 'Não consegui abrir a pasta: ' + (e && e.message || e); });
  }
  function usarListaInput(files) {
    var lista = [];
    Array.prototype.forEach.call(files || [], function (f) {
      var p = (f.webkitRelativePath || f.name).split('/'); if (!est.pastaNome && p.length > 1) est.pastaNome = p[0];
      if (/\.(zip|xml)$/i.test(f.name)) lista.push({ caminho: p.slice(1).join('/') || f.name, obter: function () { return Promise.resolve(f); } });
    });
    usarArquivos(lista);
  }
  function usarArquivos(lista) {
    var grupos = {};
    lista.forEach(function (a) {
      var p = a.caminho.split('/'), nome = p[p.length - 1];
      a.rel = p.length >= 2 ? p[p.length - 2] : est.pastaNome;
      a.ger = p.length >= 3 ? p[p.length - 3] : (p.length === 2 ? est.pastaNome : est.pastaNome);
      a.nome = nome; a.zip = /\.zip$/i.test(nome);
      var k = a.ger + '\\' + a.rel; (grupos[k] = grupos[k] || { ger: a.ger, rel: a.rel, zips: 0, xmls: 0 }); grupos[k][a.zip ? 'zips' : 'xmls']++;
    });
    est.arquivos = lista; est.grupos = grupos;
    var ks = Object.keys(grupos).sort();
    var mes = AX.mesDoTexto(est.pastaNome);
    if (mes && !AX.mesDoTexto($('#ax-nome').value)) { $('#ax-mes').value = mes; atualizarDicaMes(); }
    $('#ax-pasta-nome').innerHTML = '<b>' + esc(est.pastaNome) + '</b>: ' + n(lista.length) + ' arquivos em ' + ks.length + ' pasta(s) de gerador.' +
      (mes && mes !== $('#ax-mes').value && AX.mesDoTexto($('#ax-nome').value) ? ' <span class="erro">O nome da pasta indica ' + AX.rotCurto(mes) + ', e o mês escolhido é ' + AX.rotCurto($('#ax-mes').value) + '.</span>' : '');
    $('#ax-pasta-info').innerHTML = ks.length ? '<div class="tabela-wrap"><table class="tabela ax-tab"><thead><tr><th>Gerador</th><th>Relatório</th><th>XML grande (zip)</th><th>XMLs pequenos</th></tr></thead><tbody>' +
      ks.map(function (k) { var g = grupos[k]; return '<tr><td>' + esc(g.ger) + '</td><td>' + esc(g.rel) + '</td><td>' + (g.zips ? '✔ ' + g.zips : '<span class="erro">falta o zip</span>') + '</td><td>' + n(g.xmls) + '</td></tr>'; }).join('') +
      '</tbody></table></div>' : '<p class="erro">Não encontrei arquivos .zip ou .xml nessa pasta.</p>';
    podeGerar();
  }

  /* ---------------- gerar ---------------- */
  function progresso(t) { $('#ax-progresso').textContent = t; }
  function gerar() {
    var mes = $('#ax-mes').value, p = est.plan, so = $('#ax-so-sem').checked, app = APP();
    if (!window.JSZip) { progresso('Não consegui carregar o leitor de zip. Recarregue a página.'); return; }
    est.gerando = true; podeGerar(); $('#ax-resultado').innerHTML = '';
    var insts = {}, ucs = {};
    p.linhas.forEach(function (l) {
      if (so && !AX.eSemFatura(p, l)) return;
      var i = AX.digitos(p.idx.inst >= 0 ? l[p.idx.inst] : ''); if (i) insts[i] = 1;
      else { var u = AX.digitos(p.idx.uc >= 0 ? l[p.idx.uc] : ''); if (u) ucs[u] = 1; }
    });
    var quer = function (i, u) { return insts[i] || ucs[u]; };
    var dados = { grande: [], pequeno: [] }, avisos = [], lista = est.arquivos.slice().sort(function (a, b) { return a.caminho.localeCompare(b.caminho); }), k = 0;
    function proximo() {
      if (k >= lista.length) return Promise.resolve();
      var a = lista[k++];
      progresso('Lendo ' + k + ' de ' + lista.length + ': ' + AX.nomeGerador(a.ger) + ' – ' + a.nome);
      return esperar().then(function () { return a.obter(); }).then(function (f) {
        if (a.zip) {
          return window.JSZip.loadAsync(f).then(function (z) {
            var nomes = Object.keys(z.files).filter(function (x) { return /\.xml$/i.test(x) && !z.files[x].dir; });
            return nomes.reduce(function (pr, nm) {
              return pr.then(function () { return z.files[nm].async('string'); }).then(function (t) {
                var nomeXml = nm.split('/').pop().replace(/Relat.{1,3}rio/, 'Relatório');
                if (AX.tipoXml(t) === 'grande') dados.grande.push({ ger: a.ger, rel: a.rel, arq: a.nome + ' → ' + nomeXml, linhas: AX.lerRelatorioGD(t, quer) });
                else if (AX.tipoXml(t) === 'pequeno') dados.pequeno.push({ ger: a.ger, rel: a.rel, arq: a.nome + ' → ' + nomeXml, faturas: AX.lerFaturas(t, quer) });
              });
            }, Promise.resolve());
          });
        }
        return f.text().then(function (t) {
          var tp = AX.tipoXml(t);
          if (tp === 'pequeno') dados.pequeno.push({ ger: a.ger, rel: a.rel, arq: a.nome, faturas: AX.lerFaturas(t, quer) });
          else if (tp === 'grande') dados.grande.push({ ger: a.ger, rel: a.rel, arq: a.nome, linhas: AX.lerRelatorioGD(t, quer) });
          else avisos.push(a.caminho);
        });
      }).catch(function (e) { avisos.push(a.caminho + ' (' + e.message + ')'); }).then(proximo);
    }
    var res, bytes, nome;
    proximo().then(function () {
      if (!dados.grande.length) throw new Error('Não encontrei nenhum XML grande (Relatório GD) na pasta. Confira se os zips dos geradores estão nela.');
      progresso('Cruzando as instalações…');
      return esperar();
    }).then(function () {
      res = AX.auditar(p, dados, mes, { soSemFatura: so });
      progresso('Montando o Excel…');
      return esperar();
    }).then(function () {
      bytes = new Uint8Array(AX.gerarExcel(res, window.XLSX)); nome = AX.nomeArquivo(mes);
      est.ultimo = { res: res, bytes: bytes, nome: nome, avisos: avisos };
      renderResultado();
      progresso('Salvando na plataforma…');
      return salvar(res, bytes, nome);
    }).then(function (reg) {
      est.ultimo.reg = reg; renderResultado();
      progresso('Pronto. Auditoria salva na lista abaixo.'); carregarLista();
    }).catch(function (e) { progresso(''); $('#ax-resultado').innerHTML = '<div class="card" style="margin-top:14px"><p class="erro">' + esc(e.message) + '</p></div>'; })
      .then(function () { est.gerando = false; podeGerar(); });
  }

  function chipsMes(c, mes) {
    var a = AX.rotCurto(mes).slice(0, 3), b = AX.rotCurto(AX.proximoMes(mes)).slice(0, 3);
    var rot = { verde: 'teve em ' + a + ' e ' + b, azul: 'não teve em ' + a + ', teve em ' + b, amarelo: 'outros meses', vermelho: 'nenhum mês' };
    return '<div class="ax-chips">' + ['verde', 'azul', 'amarelo', 'vermelho'].map(function (k) {
      return '<span class="ax-chip" style="background:' + CORES[k] + '"><b>' + n(c[k]) + '</b> ' + rot[k] + '</span>';
    }).join('') + '</div>';
  }
  function renderResultadoVazio() { if (!est.gerando) $('#ax-resultado').innerHTML = ''; }
  function renderResultado() {
    var u = est.ultimo; if (!u) return;
    var r = u.res, T = r.textos;
    var sub = Object.keys(r.subAmarelo).sort().map(function (k) { return '<li>' + esc(k) + ': <b>' + n(r.subAmarelo[k]) + '</b></li>'; }).join('');
    var gers = Object.keys(r.porGerador).sort(function (a, b) { return r.porGerador[b] - r.porGerador[a]; }).map(function (g) { return esc(g) + ' (' + n(r.porGerador[g]) + ')'; }).join(' · ');
    $('#ax-resultado').innerHTML =
      '<div class="card" style="margin-top:14px">' +
        '<div class="card-titulo"><span class="selo">✓</span><h3>' + esc(u.nome) + '</h3></div>' +
        '<p class="ajuda">' + n(r.auditadas) + ' linhas auditadas · mês de referência ' + AX.rotCurto(r.mes) + ' (usos ' + AX.usoDe(r.mes) + ' e ' + AX.usoDe(AX.proximoMes(r.mes)) + ').</p>' +
        chipsMes(r.contagem, r.mes) +
        '<ul class="ax-leg">' + ['verde', 'azul', 'amarelo', 'vermelho'].map(function (k) { return '<li><span class="ax-q" style="background:' + CORES[k] + '"></span>' + esc(T[k].titulo) + '</li>'; }).join('') + '</ul>' +
        (sub ? '<p class="dica" style="margin-top:6px"><b>Casos do amarelo:</b></p><ul class="ax-sub">' + sub + '</ul>' : '') +
        (gers ? '<p class="dica"><b>Geradores onde as instalações foram encontradas:</b> ' + gers + '</p>' : '') +
        (u.avisos.length ? '<details class="dica"><summary>' + u.avisos.length + ' arquivo(s) ignorado(s)</summary><ul>' + u.avisos.map(function (a) { return '<li>' + esc(a) + '</li>'; }).join('') + '</ul></details>' : '') +
        '<div class="filtros" style="margin-top:12px"><button class="btn btn-primario" type="button" id="ax-baixar">⬇ Baixar Excel</button>' +
          (u.reg && u.reg.google ? '<a class="btn" target="_blank" rel="noopener" href="' + esc(u.reg.google.link) + '">Abrir no Google</a>'
            : '<button class="btn" type="button" id="ax-google"' + (u.reg ? '' : ' disabled') + '>Criar planilha no Google</button>') +
          '<span class="dica" id="ax-google-msg" style="margin:0"></span></div>' +
      '</div>';
    $('#ax-baixar').addEventListener('click', function () { APP().baixarBytes(u.bytes, u.nome, XLSX_MIME); });
    var g = $('#ax-google'); if (g) g.addEventListener('click', function () { criarGoogle(u.reg, u.bytes, g, $('#ax-google-msg')); });
  }

  /* ---------------- armazenamento ---------------- */
  function salvar(res, bytes, nome) {
    var app = APP(), repo = app.repo(), agora = new Date(), id = carimbo(agora);
    var caminho = PASTA + res.mes + '/' + id + ' - ' + seguro(nome);
    var reg = { id: id, mes: res.mes, nome: nome, arquivo: caminho, quando: agora.toISOString(), quem: app.nome(),
      planilha: { nome: $('#ax-nome').value.trim(), link: est.planLink, aba: est.planAba }, pasta: est.pastaNome,
      auditadas: res.auditadas, contagem: res.contagem, subAmarelo: res.subAmarelo, porGerador: res.porGerador, pastas: res.pastas };
    return repo.gravarBytes(caminho, bytes, 'Auditoria XML ' + AX.rotCurto(res.mes) + ' (' + app.nome() + ')').then(function () {
      return repo.atualizarJSON(IDX, [], function (lista) { lista.push(reg); return lista; }, 'Auditoria XML: índice (' + app.nome() + ')');
    }).then(function () { return reg; });
  }
  function carregarLista() {
    var repo = APP() && APP().repo(); if (!repo) return;
    repo.lerJSON(IDX, []).then(function (lista) { est.lista = lista; renderLista(); })
      .catch(function (e) { $('#ax-lista').innerHTML = '<p class="erro">' + esc(e.message) + '</p>'; });
  }
  function renderLista() {
    var lista = (est.lista || []).slice().sort(function (a, b) { return b.mes.localeCompare(a.mes) || b.id.localeCompare(a.id); });
    if (!lista.length) { $('#ax-lista').innerHTML = '<p class="vazio">Nenhuma auditoria salva ainda.</p>'; return; }
    var html = '', mesAtual = '';
    lista.forEach(function (r) {
      if (r.mes !== mesAtual) { if (mesAtual) html += '</div>'; mesAtual = r.mes; html += '<h4 class="ax-mes-tit">' + esc(AX.rotLongo(r.mes)) + ' <span class="dica" style="margin:0">(usos ' + AX.usoDe(r.mes) + ' e ' + AX.usoDe(AX.proximoMes(r.mes)) + ')</span></h4><div class="ax-itens">'; }
      html += '<div class="ax-item" data-id="' + esc(r.id) + '"><div class="ax-item-txt"><b>' + esc(r.nome) + '</b><br><span class="dica" style="margin:0">' + esc(dataHora(r.quando)) + ' · ' + esc(r.quem || '') +
        ' · ' + n(r.auditadas) + ' linhas' + (r.planilha && r.planilha.nome ? ' · planilha: ' + esc(r.planilha.nome) : '') + (r.pasta ? ' · pasta: ' + esc(r.pasta) : '') + '</span>' + chipsMes(r.contagem || {}, r.mes) + '</div>' +
        '<div class="ax-item-bt"><button class="btn btn-peq" data-acao="baixar">⬇ Baixar</button>' +
        (r.google ? '<a class="btn btn-peq" target="_blank" rel="noopener" href="' + esc(r.google.link) + '">Abrir no Google</a>' : '<button class="btn btn-peq" data-acao="google">Criar no Google</button>') +
        '<button class="btn btn-peq btn-perigo" data-acao="excluir">Excluir</button></div></div>';
    });
    html += '</div>';
    $('#ax-lista').innerHTML = html;
    Array.prototype.forEach.call(document.querySelectorAll('#ax-lista .ax-item'), function (el) {
      var reg = lista.filter(function (r) { return r.id === el.dataset.id; })[0];
      Array.prototype.forEach.call(el.querySelectorAll('[data-acao]'), function (b) {
        b.addEventListener('click', function () { acaoItem(reg, b.dataset.acao, b); });
      });
    });
  }
  function bytesDo(reg) {
    if (est.ultimo && est.ultimo.reg && est.ultimo.reg.id === reg.id) return Promise.resolve(est.ultimo.bytes);
    return APP().repo().lerBytes(reg.arquivo).then(function (b) { if (!b) throw new Error('O arquivo não foi encontrado na plataforma.'); return b; });
  }
  function acaoItem(reg, acao, b) {
    var app = APP();
    if (acao === 'baixar') {
      b.disabled = true;
      bytesDo(reg).then(function (bytes) { app.baixarBytes(bytes, reg.nome, XLSX_MIME); }).catch(function (e) { app.avisar(e.message); }).then(function () { b.disabled = false; });
    } else if (acao === 'google') {
      criarGoogle(reg, null, b, null);
    } else if (acao === 'excluir') {
      if (!b.classList.contains('confirmar')) { b.classList.add('confirmar'); b.textContent = 'Confirmar exclusão'; setTimeout(function () { b.classList.remove('confirmar'); b.textContent = 'Excluir'; }, 5000); return; }
      b.disabled = true; b.textContent = 'Excluindo…';
      var repo = app.repo();
      repo.apagar(reg.arquivo, 'Auditoria XML excluída: ' + reg.nome + ' (' + app.nome() + ')').catch(function () { /* arquivo já não existe */ })
        .then(function () { return repo.atualizarJSON(IDX, [], function (l) { return l.filter(function (x) { return x.id !== reg.id; }); }, 'Auditoria XML: índice (' + app.nome() + ')'); })
        .then(function () { if (est.ultimo && est.ultimo.reg && est.ultimo.reg.id === reg.id) { est.ultimo = null; $('#ax-resultado').innerHTML = ''; } app.avisar('Auditoria excluída: ' + reg.nome); carregarLista(); })
        .catch(function (e) { app.avisar(e.message); b.disabled = false; b.textContent = 'Excluir'; });
    }
  }
  function criarGoogle(reg, bytes, b, msgEl) {
    var app = APP(), G = window.Google;
    function msg(t) { if (msgEl) msgEl.textContent = t; else if (t) app.avisar(t); }
    b.disabled = true; msg('Criando a planilha no Google…');
    var conectar = G.conectado() ? Promise.resolve() : G.entrar(app.clientIdGoogle());
    conectar.then(function () { return bytes ? bytes : bytesDo(reg); })
      .then(function (bs) { return G.enviarExcelComoPlanilha(bs, reg.nome.replace(/\.xlsx$/i, '')); })
      .then(function (g) {
        reg.google = { id: g.id, link: g.link };
        return app.repo().atualizarJSON(IDX, [], function (l) { l.forEach(function (x) { if (x.id === reg.id) x.google = reg.google; }); return l; }, 'Auditoria XML: planilha no Google (' + app.nome() + ')');
      })
      .then(function () { msg(''); window.open(reg.google.link, '_blank', 'noopener'); renderResultado(); carregarLista(); })
      .catch(function (e) { msg(e.message); b.disabled = false; });
  }

  window.AuditoriaXMLTela = {
    abrir: function () { if (!est.montado) montar(); carregarLista(); }
  };
})();
