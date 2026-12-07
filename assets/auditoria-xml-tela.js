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
  var IDX = window.FC.prefixo + 'auditoria-xml/indice.json', PASTA = window.FC.prefixo + 'auditoria-xml/', GERADORES = window.FC.prefixo + 'auditoria-xml/geradores.json';
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var est = { tipo: 'contratos', plan: null, planNome: '', planLink: '', arquivos: null, pastaNome: '', gerando: false, ultimo: null, lista: null, montado: false,
    reg: null, gw: null, gwNome: '', gwExtra: null, gwExtraNome: '' };
  var TIPOS = {
    contratos: { aba: 'contratos', titulo: 'Contratos sem Faturas', planilha: 'Contratos sem Faturas', meses: 2 },
    faturas: { aba: 'faturas', titulo: 'Faturas Pendentes', planilha: 'Faturas Pendentes', meses: 1 }
  };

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
      '<p class="ax-sub-tit">Parte 1 – Montar a pasta do dia <span class="dica" style="margin:0">(pule se a pasta já estiver pronta)</span></p>' +
      '<ol class="ax-simples">' +
        '<li>No <b>CEMIG Atende</b>, para cada gerador: escolha a instalação no topo → <b>Mini / Micro Geração Distribuída</b> → <b>Consulta Saldo GD</b> (o arquivo baixa sozinho).</li>' +
        '<li>Aqui, coloque a <b>lista de geradores</b> e <b>todos os arquivos baixados</b>, do jeito que vieram.</li>' +
        '<li>Confira se não falta nenhum gerador e clique em <b>Salvar a pasta no computador</b> (ou <b>Usar na auditoria</b>).</li>' +
      '</ol>' +
      '<p class="ax-sub-tit">Parte 2 – Auditoria</p>' +
      '<ol class="ax-simples">' +
        '<li>Antes, gere a planilha do mês na aba <b>Contratos sem Faturas</b> ou <b>Faturas Pendentes</b>.</li>' +
        '<li>Aqui, escolha em cima a auditoria (<b>Contratos sem Faturas</b> ou <b>Faturas Pendentes</b>) e <b>escolha a planilha gerada</b> na lista. A planilha do gateway que foi enviada junto já é usada para a Legenda 2; se tiver uma exportação mais nova do gateway, coloque no campo opcional.</li>' +
        '<li><b>Escolha a pasta dos XMLs</b> (ou use a que você montou na Parte 1) e confira a data em que eles foram baixados.</li>' +
        '<li><b>Clique em Gerar auditoria.</b></li>' +
      '</ol>' +
      '<p class="ax-simples-fim">Pronto: a plataforma confere nos XMLs se cada cliente recebeu energia (Contratos sem Faturas: o mês e o seguinte; Faturas Pendentes: só o mês), pinta a Legenda 1 nas colunas novas e a Legenda 2 nas colunas do cliente, e gera um <b>Excel</b> com a nota da data dos XMLs. Ele fica salvo em <b>Auditorias salvas</b>, lá embaixo.</p>' +
      '<details class="ax-completa"><summary>Ver explicação completa</summary>' +

      '<h4>Para que serve</h4>' +
      '<p>São duas auditorias. <b>Contratos sem Faturas:</b> os contratos que não tiveram fatura gerada podem ter recebido injeção de energia mesmo assim; a regra da empresa é <b>se teve injeção no mês de referência, tem que ter no mês seguinte</b>. <b>Faturas Pendentes:</b> para cada fatura que não foi gerada no mês, a auditoria mostra se teve injeção no mês e o que fazer: gerar a fatura manualmente (com o valor do mês passado) e/ou abrir ouvidoria na CEMIG. ' +
      'Esta aba procura cada cliente nos arquivos XML que baixamos da CEMIG e mostra se ele recebeu energia, de qual gerador, em qual arquivo e quanto (kWh). A auditoria aponta quem são; a investigação do motivo vem depois.</p>' +
      'Esta aba procura cada um desses clientes nos arquivos XML que baixamos da CEMIG e mostra se ele recebeu energia, de qual gerador, em qual arquivo e quanto (kWh). ' +
      'A regra da empresa é: <b>se teve injeção no mês de referência, tem que ter no mês seguinte</b>; se não teve, precisamos descobrir por quê. A auditoria aponta quem são; a investigação do motivo vem depois.</p>' +

      '<h4>Parte 1 – Montar a pasta do dia</h4><p>A CEMIG atualiza os arquivos todo dia: dá para montar uma pasta nova a cada dia, com o nome do dia em que os arquivos foram baixados (ex.: "Auditoria XML - 02-12-2026"). Na Parte 2, essa data entra sozinha em "XMLs baixados em".</p>' +
      '<ul>' +
        '<li><b>Lista de geradores:</b> a planilha que a Ytala envia (colunas <b>Número instalação</b> e <b>Gerador</b>). Ela fica salva na plataforma; só precisa enviar de novo quando mudar algum gerador.</li>' +
        '<li><b>Arquivos da CEMIG:</b> no CEMIG Atende, com o acesso da cooperativa, escolha no topo a instalação de cada gerador, clique em Mini / Micro Geração Distribuída e depois em Consulta Saldo GD. Coloque aqui todos os arquivos baixados, sem descompactar e sem renomear.</li>' +
        '<li>A plataforma descobre de qual gerador é cada arquivo pela <b>instalação do gerador escrita dentro do Relatório GD</b> e mostra uma tabela: ✔ para quem já tem arquivo e ⚠ <b>Falta baixar</b> para quem falta. Arquivo de um gerador que não está na lista aparece como "Gerador não está na lista".</li>' +
        '<li><b>Salvar a pasta no computador</b> (Chrome/Edge): você escolhe onde, e a plataforma cria a pasta "Auditoria XML - DD-MM-AAAA" (dia em que os arquivos foram baixados) com uma pasta "instalação - nome" para cada gerador e, dentro, a pasta do relatório com o zip e os XMLs de cada dia – igual à que era feita à mão. <b>Usar na auditoria</b> leva a pasta direto para a Parte 2.</li>' +
      '</ul>' +
      '<h4>O que você precisa ter antes (Parte 2)</h4>' +
      '<ol>' +
        '<li><b>A planilha gerada do mês</b>, na aba <b>Contratos sem Faturas</b> ou <b>Faturas Pendentes</b> da plataforma. Ela já guarda a planilha do gateway de pagamento enviada junto, usada na Legenda 2. Também dá para escolher um arquivo do Excel com a coluna <b>Instalação</b>.</li>' +
        '<li><b>A pasta com os XMLs do mês, no seu computador</b>, organizada assim:' +
          '<pre class="ax-pre">Auditoria XML - 02-12-2026\n├── 3000367960 - EMPREENDIMENTOS MAIA MARQUES LTDA   ← uma pasta para cada GERADOR (instalação - nome)\n│   └── 5025572026                                  ← pasta com o número do relatório\n│       ├── 5025572026.zip                          ← XML GRANDE (Relatório GD, fica dentro do zip)\n│       ├── 5025572026_20261031.xml                 ← XMLs PEQUENOS (faturas emitidas em cada dia)\n│       ├── 5025572026_20261103.xml\n│       └── …\n├── 3002032319 - Patricia das Dores Lopes\n│   └── …\n└── …</pre>' +
          'Não precisa descompactar o zip: a plataforma lê o Relatório GD direto de dentro dele.</li>' +
        '<li>Usar o <b>Google Chrome</b> ou o <b>Microsoft Edge</b> (são os navegadores que deixam o site ler uma pasta do computador).</li>' +
      '</ol>' +

      '<h4>Passo a passo</h4>' +
      '<ol>' +
        '<li><b>Planilha:</b> escolha em cima qual auditoria (Contratos sem Faturas ou Faturas Pendentes) e, no passo 1, a planilha gerada na lista (a mais recente fica em cima). Se tiver uma exportação mais nova do gateway, coloque no campo opcional: ela passa a valer para a Legenda 2.</li>' +
          'A plataforma mostra quantas linhas leu e quantas têm "Contrato sem faturas" – são essas que serão auditadas. Se quiser auditar todas as linhas, desmarque a opção.</li>' +
        '<li><b>Nome da planilha e mês de referência:</b> o nome vem preenchido com o nome da planilha, e a plataforma lê dele o mês (ex.: "OUT 2026" → outubro/2026). ' +
          '<b>Se a planilha não tiver nome</b> ou estiver com um nome diferente, escreva o nome certo no campo (ex.: "Contratos Pendentes OUT 2026"). ' +
          'Confira sempre o <b>mês de referência</b> ao lado: é ele que vale. Embaixo aparece quais períodos de uso serão conferidos.</li>' +
        '<li><b>Pasta:</b> clique em <b>📁 Escolher pasta</b> e selecione a pasta dos XMLs (a que tem as pastas dos geradores dentro). ' +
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

      '<h4>Contratos sem Faturas – Classificação (cor das colunas novas)</h4>' +
      '<ul class="ax-leg-ajuda">' +
        '<li>' + q('verde') + '<b>1 – Teve injeção no mês de referência e no seguinte.</b></li>' +
        '<li>' + q('azul') + '<b>2 – Não teve no mês de referência, teve no seguinte</b> (começou a receber depois).</li>' +
        '<li>' + q('amarelo') + '<b>3 – Não teve em nenhum dos dois, mas aparece no rateio em outros meses.</b> A coluna Justificativa diz o caso: entrou no rateio depois (com ou sem injeção), teve injeção antes e parou, está no rateio com recebimento zero, ou teve no mês de referência e não teve no seguinte (verificar).</li>' +
        '<li>' + q('vermelho') + '<b>4 – Não aparece em nenhum mês, em nenhum XML.</b></li>' +
      '</ul>' +

      '<h4>Faturas Pendentes – só o mês</h4>' +
      '<ul class="ax-leg-ajuda">' +
        '<li><b>Legenda 1 (XML):</b> ' + q('verde') + 'teve injeção no mês · ' + q('amarelo') + 'não teve no mês, mas aparece no rateio em outros meses (a Justificativa diz o caso) · ' + q('vermelho') + 'não aparece em nenhum XML.</li>' +
        '<li><b>Legenda 2 (o que fazer), nas colunas do cliente:</b> <b>verde forte</b> = tem saldo na última fatura do sistema e o XML tem a informação do mês → gerar a fatura manual com os valores do XML; <b>verde fraco</b> = tem saldo, mas o XML não tem a informação → gerar com o valor do mês passado (nos dois verdes, depois abrir ouvidoria por não terem enviado a fatura); ' +
          '<b>azul</b> = sem saldo no sistema, mas o XML mostra injeção ou saldo no mês → gerar com os valores do XML e depois abrir ouvidoria pedindo a fatura; <b>vermelho</b> = sem saldo e sem informação no XML → abrir ouvidoria contestando o saldo.</li>' +
        '<li><b>Colunas roxas – valores do XML para gerar a fatura:</b> filtre <b>"Gerar com os valores do XML?" = Sim</b> para ver quem tem injeção ou saldo no XML do mês (com ou sem saldo no sistema). Ao lado ficam, separados, o consumo, a injeção recebida, a energia compensada e os saldos do mês (XML grande) e o consumo e o valor da fatura da CEMIG do mês (XML pequeno).</li>' +
      '</ul>' +
      '<h4>Legenda 3 – Ouvidoria indicada (nas duas auditorias)</h4>' +
      '<p>Coluna <b>A</b>, fixa, para filtrar. Os prazos contam da <b>data de assinatura do contrato</b> (mesma regra da plataforma Ouvidorias Cemig), com a data dos XMLs como referência: <b>7 – Cadastro sem informações</b> (não aparece em nenhum XML; abre 30 dias antes do fim dos 60 dias úteis depois da assinatura), <b>8 – Atraso de injeção</b> (no rateio com injeção zero; abre depois do mês seguinte ao fim dos 60 dias úteis) – cada uma como <b>"já pode abrir"</b> ou <b>"aguardar"</b>, com a data em "Abrir a ouvidoria a partir de" –, <b>9 – Injeção parcial</b> (a injeção começou, mas a energia compensada foi menor que o consumo e não sobrou saldo; se compensou tudo ou ainda sobrou saldo, não é ouvidoria; tem o mesmo prazo da 8 – "já pode abrir" ou "aguardar o prazo"; se o gerador do cliente não está nos XMLs grandes, usa a fatura do sistema ou da CEMIG), <b>6 – Fatura da CEMIG em atraso</b> (está no rateio e a fatura da CEMIG do mês não chegou nos XMLs pequenos; se não chegou até o dia 10 do mês seguinte, abre a partir do dia 11 – "já pode abrir" ou "aguardar"; só avaliada quando a pasta cobre o mês inteiro), <b>Contrato não assinado</b> (sem ouvidoria) e <b>Aguardando o consumo no XML</b>. Em Faturas Pendentes, a data de assinatura vem da planilha de contratos enviada junto na geração.</p>' +
      '<h4>Contratos sem Faturas – Legenda 2</h4>' +
      '<p>Pintada nas colunas do cliente com a planilha do gateway: verde (fatura nos dois meses), amarelo/azul (fatura em um só mês; forte com saldo, fraco sem), roxo/lilás (boleto do mês cancelado e sem fatura no seguinte), laranja (injeção menor que o consumo ou zerada) e vermelho (sem fatura nos dois meses). Toda planilha gerada traz a nota com a data em que os XMLs foram baixados.</p>' +

      '<h4>O que é gerado</h4>' +
      '<p>Um Excel chamado <b>"Auditoria XML - Contratos Pendentes MÊS ANO.xlsx"</b> ou <b>"Auditoria XML - Faturas Pendentes MÊS ANO.xlsx"</b>, com 3 abas:</p>' +
      '<ul>' +
        '<li><b>Resumo XML</b> – quantas linhas foram auditadas, quantas ficaram em cada cor, os casos do amarelo, em quais geradores os clientes foram encontrados e quantos registros foram lidos de cada pasta.</li>' +
        '<li><b>Legenda</b> – o significado de cada cor, os casos do amarelo e como ler as colunas. Traz também a <b>Legenda 2 – Fatura no sistema da empresa</b> (verde; amarelo e azul para fatura em um só mês e roxo/lilás para boleto cancelado – tom forte com saldo, tom fraco sem saldo; laranja para injeção zerada ou baixa; vermelho para sem fatura em ambos os meses).</li>' +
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
        '<li><b>A planilha gerada não aparece na lista:</b> gere primeiro na aba Contratos sem Faturas ou Faturas Pendentes, ou escolha o arquivo do Excel.</li>' +
        '<li><b>"Não encontrei nenhum XML grande":</b> a pasta escolhida não tem os zips dos geradores. Confira se escolheu a pasta certa.</li>' +
        '<li><b>Mês errado:</b> corrija o mês de referência no passo 2 antes de gerar.</li>' +
      '</ul>' +
      '</details>' +
    '</div>';

  /* ---------------- montagem ---------------- */
  function montar() {
    var el = $('[data-painel="auditoria-xml"]');
    el.innerHTML = '<div class="segmentado ax-tipos" id="ax-tipo"><button type="button" data-t="faturas" class="ativo">Auditoria XML – Faturas Pendentes</button>' +
        '<button type="button" data-t="contratos">Auditoria XML – Contratos sem Faturas</button></div>' +
      AJUDA + PARTE1 +
      '<div class="card" style="margin-top:14px">' +
        '<div class="card-titulo"><span class="selo">2</span><h2 id="ax-p2-tit">Parte 2 – Auditoria XML</h2></div>' +
        '<p class="ajuda">Siga os 4 passos. Use o <b>Chrome</b> ou o <b>Edge</b>.</p>' +
        '<div class="ax-passos">' +
          '<div class="ax-passo"><div class="ax-num">1</div><div class="ax-corpo"><b id="ax-plan-tit">Planilha gerada</b>' +
            '<div class="filtros" style="margin-top:6px"><select id="ax-reg" class="campo"></select></div>' +
            '<div class="filtros"><span class="dica" style="margin:0">ou um arquivo do Excel:</span><input type="file" id="ax-arquivo" accept=".xlsx,.xls"></div>' +
            '<label class="ax-check" id="ax-so-sem-l" hidden><input type="checkbox" id="ax-so-sem" checked> Auditar só as linhas <b>"Contrato sem faturas"</b> (coluna Mês de referência)</label>' +
            '<div id="ax-plan-info" class="dica"></div>' +
            '<div style="margin-top:8px"><b>Planilha do gateway mais nova</b> <span class="dica" style="margin:0">(opcional – se não colocar, vale a que foi enviada junto com a planilha gerada)</span>' +
              (window.FC.lado === 'ws' ? '<details class="onde-pegar"><summary>Onde pegar?</summary><ol><li>No <b>Origem</b>, o relatório de <b>contas faturadas</b> (baixa <b>ContasFaturadas_….xls</b>). Envie como ele baixou.</li></ol></details>'
                : '<details class="onde-pegar"><summary>Onde pegar o gateway?</summary><ol><li>No sistema (<b>' + window.FC.sistema + '</b>): <b>Financeiro → GD → Gateway de pagamento</b>.</li><li>Desça até o fim da lista, sem filtrar nada, e clique em <b>Gerar relatório</b> (baixa <b>fatura_….xlsx</b>).</li></ol></details>') +
              '<div class="filtros" style="margin-top:4px"><input type="file" id="ax-gw" accept=".xlsx,.xls"></div><div id="ax-gw-info" class="dica"></div></div>' +
            '<div class="ax-revisada"><b>Auditoria revisada</b> <span class="dica" style="margin:0">(opcional – escolha a última auditoria feita: a nova sai com os dados atualizados, os clientes novos e uma aba com a auditoria anterior)</span>' +
              '<div class="filtros" style="margin-top:4px"><select id="ax-ant" class="campo"></select><span class="dica" style="margin:0">ou o arquivo:</span><input type="file" id="ax-ant-arq" accept=".xlsx,.xls"></div>' +
              '<div id="ax-ant-info" class="dica"></div></div></div></div>' +
          '<div class="ax-passo"><div class="ax-num">2</div><div class="ax-corpo"><b>Nome da planilha e mês de referência</b>' +
            '<div class="filtros"><input type="text" id="ax-nome" class="campo campo-link" placeholder="Nome da planilha (ex.: Contratos Pendentes OUT 2026)">' +
            '<label class="ax-check" style="margin:0">Mês de referência <input type="month" id="ax-mes" class="campo" style="width:auto"></label></div>' +
            '<div class="dica" id="ax-mes-dica"></div></div></div>' +
          '<div class="ax-passo"><div class="ax-num">3</div><div class="ax-corpo"><b>Pasta dos XMLs</b> <span class="dica" style="margin:0">(ex.: "Auditoria XML - 02-12-2026", com uma pasta para cada gerador)</span>' +
            '<div class="filtros" style="margin-top:6px"><button class="btn" type="button" id="ax-pasta">📁 Escolher pasta</button><span class="dica" id="ax-pasta-nome" style="margin:0"></span></div>' +
            '<input type="file" id="ax-pasta-input" webkitdirectory directory multiple hidden>' +
            '<div class="filtros" style="margin-top:6px"><label class="ax-check" style="margin:0">XMLs baixados em <input type="date" id="ax-data-xml" class="campo" style="width:auto"></label>' +
              '<span class="dica" style="margin:0">vai na nota da planilha (faturas emitidas depois dessa data podem não aparecer)</span></div>' +
            '<div id="ax-pasta-info"></div></div></div>' +
          '<div class="ax-passo"><div class="ax-num">4</div><div class="ax-corpo">' +
            '<div class="filtros"><button class="btn btn-primario" type="button" id="ax-gerar" disabled>Gerar auditoria</button><span class="dica" id="ax-progresso" style="margin:0"></span></div></div></div>' +
        '</div>' +
        '<div class="filtros" style="margin-top:10px"><button class="btn" type="button" id="ax-limpar">🧹 Limpar e começar outra auditoria</button>' +
          '<span class="dica" style="margin:0">Tira a planilha, a pasta, os arquivos da Parte 1 e o resultado da tela. A lista de geradores e as auditorias salvas continuam.</span></div>' +
      '</div>' +
      '<div id="ax-resultado"></div>' +
      '<div class="card" style="margin-top:14px"><div class="card-titulo"><span class="selo">≡</span><h3>Auditorias salvas</h3></div>' +
        '<p class="ajuda" id="ax-lista-ajuda">Cada auditoria gerada fica guardada aqui, por mês de referência, para baixar de novo ou abrir no Google.</p>' +
        '<div id="ax-lista"><p class="vazio">Carregando…</p></div></div>';

    $('#ax-mes').value = mesPadrao(); atualizarDicaMes();
    $('#ax-mes').addEventListener('change', function () { est.mesManual = true; atualizarDicaMes(); renderResultadoVazio(); });
    $('#ax-nome').addEventListener('input', function () { est.planNome = this.value.trim(); var m = AX.mesDoTexto(this.value); if (m) { $('#ax-mes').value = m; est.mesManual = false; } atualizarDicaMes(); podeGerar(); });
    Array.prototype.forEach.call(document.querySelectorAll('#ax-tipo button'), function (b) {
      b.addEventListener('click', function () {
        Array.prototype.forEach.call(document.querySelectorAll('#ax-tipo button'), function (x) { x.classList.toggle('ativo', x === b); });
        trocarTipo(b.dataset.t);
      });
    });
    $('#ax-reg').addEventListener('change', function () { if (this.value) usarRegistro(this.value); });
    $('#ax-arquivo').addEventListener('change', lerArquivo);
    $('#ax-gw').addEventListener('change', lerGatewayExtra);
    $('#ax-ant').addEventListener('change', function () { if (this.value) usarAnteriorSalva(this.value); else limparAnterior(); });
    $('#ax-ant-arq').addEventListener('change', function () { var f = this.files[0]; if (!f) return; $('#ax-ant').value = ''; f.arrayBuffer().then(function (b) { usarAnterior(b, f.name.replace(/\.[^.]+$/, '')); }); });
    $('#ax-data-xml').addEventListener('change', podeGerar);
    $('#ax-so-sem').addEventListener('change', mostrarPlanInfo);
    $('#ax-pasta').addEventListener('click', escolherPasta);
    $('#ax-pasta-input').addEventListener('change', function () { usarListaInput(this.files); });
    $('#ax-gerar').addEventListener('click', gerar);
    $('#ax-limpar').addEventListener('click', limparTudo);
    iniciarParte1();
    est.montado = true;
    trocarTipo('faturas');
  }

  /* ---------------- limpar para começar outra auditoria ---------------- */
  function limparTudo() {
    if (est.gerando) return;
    // Parte 1 (a lista de geradores fica)
    limparCemig(); $('#ax1-msg').textContent = '';
    $('#ax1-mes').value = diaHoje(); dicaP1();
    // Parte 2
    est.arquivos = null; est.grupos = null; est.pastaNome = ''; est.dataPasta = null; est.gwExtra = null; est.gwExtraNome = '';
    $('#ax-pasta-input').value = ''; $('#ax-pasta-nome').textContent = ''; $('#ax-pasta-info').innerHTML = '';
    $('#ax-gw').value = ''; $('#ax-data-xml').value = ''; $('#ax-progresso').textContent = '';
    $('#ax-mes').value = mesPadrao();
    trocarTipo(est.tipo);
    $('#ax-reg').value = ''; $('#ax-ant').value = '';
    var topo = $('[data-painel="auditoria-xml"]'); if (topo && topo.scrollIntoView) topo.scrollIntoView({ behavior: 'smooth', block: 'start' });
    APP().avisar('Pronto: tela limpa para a próxima auditoria.');
  }

  /* ---------------- tipo de auditoria (Contratos sem Faturas / Faturas Pendentes) ---------------- */
  function trocarTipo(t) {
    est.tipo = t; est.plan = null; est.reg = null; est.gw = null; est.gwNome = ''; est.ultimo = null; est.anterior = null;
    if ($('#ax-ant-arq')) { $('#ax-ant-arq').value = ''; $('#ax-ant-info').textContent = ''; }
    preencherAnteriores();
    var T = TIPOS[t];
    $('#ax-p2-tit').textContent = 'Parte 2 – Auditoria XML – ' + T.titulo;
    $('#ax-plan-tit').textContent = 'Planilha gerada em ' + T.titulo;
    $('#ax-plan-info').textContent = ''; $('#ax-so-sem-l').hidden = true; $('#ax-arquivo').value = '';
    $('#ax-resultado').innerHTML = ''; $('#ax-nome').value = '';
    atualizarDicaMes(); preencherRegistros(); renderLista(); podeGerar(); mostrarGw();
  }
  function preencherRegistros() {
    var sel = $('#ax-reg'), app = APP(), antes = sel.value;
    if (!antes) sel.innerHTML = '<option value="">Carregando as planilhas geradas…</option>';
    (app && app.carregarRegistros ? app.carregarRegistros() : Promise.resolve([])).then(function (regs) {
      var lista = (regs || []).filter(function (r) { return r.aba === TIPOS[est.tipo].aba; })
        .sort(function (a, b) { return String(b.criadoEm).localeCompare(String(a.criadoEm)); });
      sel.innerHTML = '<option value="">' + (lista.length ? 'Escolha a planilha gerada (' + lista.length + ')' : 'Nenhuma planilha gerada em ' + TIPOS[est.tipo].titulo + ' ainda') + '</option>' +
        lista.map(function (r) { return '<option value="' + esc(r.id) + '">' + esc(r.nomeGerado) + (r.semana ? '' : '') + ' · ' + esc(dataHora(r.criadoEm)) + ' · ' + esc(r.usuario || '') + '</option>'; }).join('');
      est.regs = lista;
      if (antes && lista.some(function (r) { return r.id === antes; })) sel.value = antes; // mantém a escolhida
    }).catch(function (e) { sel.innerHTML = '<option value="">' + esc(e.message) + '</option>'; });
  }
  function lerLivro(bytes) { var wb = window.Planilhas.lerArquivo('x.xlsx', bytes), abas = {}; wb.SheetNames.forEach(function (nm) { abas[nm] = window.XLSX.utils.sheet_to_json(wb.Sheets[nm], { header: 1, raw: true, defval: '' }); }); return { nomes: wb.SheetNames, abas: abas }; }
  function gatewayDoLivro(l) {
    var melhor = null;
    l.nomes.forEach(function (nm) { var g = AX.lerGateway(l.abas[nm]); if (g && (!melhor || g.faturas > melhor.faturas)) melhor = g; });
    return melhor;
  }
  function usarRegistro(id) {
    var reg = (est.regs || []).filter(function (r) { return r.id === id; })[0], repo = APP().repo(); if (!reg) return;
    $('#ax-plan-info').textContent = 'Lendo a planilha gerada e a planilha do gateway…'; $('#ax-arquivo').value = '';
    Promise.all([repo.lerBytes(reg.caminhoGerado), repo.lerBytes(reg.caminhoOrigem)]).then(function (b) {
      if (!b[0]) throw new Error('A planilha gerada não foi encontrada na plataforma.');
      var g = lerLivro(b[0]);
      est.reg = reg;
      est.gw = b[1] ? gatewayDoLivro(lerLivro(b[1])) : null; est.gwNome = reg.nomeOrigem || '';
      usarPlanilha(escolherAba(g.abas), reg.nomeGerado, '');
      if (reg.mes) { $('#ax-mes').value = reg.mes; atualizarDicaMes(); }
      mostrarGw();
    }).catch(function (e) { $('#ax-plan-info').innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; });
  }
  function lerGatewayExtra() {
    var f = this.files[0]; if (!f) { est.gwExtra = null; mostrarGw(); return; }
    $('#ax-gw-info').textContent = 'Lendo…';
    f.arrayBuffer().then(function (buf) {
      var g = gatewayDoLivro(lerLivro(buf));
      if (!g) throw new Error('Não encontrei as colunas "Instalação" e "Mês Referencia" nessa planilha.');
      est.gwExtra = g; est.gwExtraNome = f.name; mostrarGw();
    }).catch(function (e) { est.gwExtra = null; $('#ax-gw-info').innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; });
  }
  /* ---------- auditoria revisada ---------- */
  function limparAnterior() { est.anterior = null; $('#ax-ant-arq').value = ''; $('#ax-ant-info').textContent = ''; }
  function preencherAnteriores() {
    var sel = $('#ax-ant'); if (!sel) return;
    var lista = (est.lista || []).filter(function (r) { return (r.tipo || 'contratos') === est.tipo; }).sort(function (a, b) { return String(b.quando).localeCompare(String(a.quando)); });
    var antes = sel.value;
    sel.innerHTML = '<option value="">Não – auditoria nova</option>' + lista.map(function (r) { return '<option value="' + esc(r.id) + '">' + esc(r.nome) + ' · ' + esc(dataHora(r.quando)) + '</option>'; }).join('');
    if (antes && lista.some(function (r) { return r.id === antes; })) sel.value = antes;
  }
  function usarAnteriorSalva(id) {
    var r = (est.lista || []).filter(function (x) { return x.id === id; })[0]; if (!r) return;
    $('#ax-ant-info').textContent = 'Lendo a auditoria anterior…'; $('#ax-ant-arq').value = '';
    APP().repo().lerBytes(r.arquivo).then(function (b) { if (!b) throw new Error('Não encontrei o arquivo dessa auditoria.'); usarAnterior(b, r.nome.replace(/\.xlsx$/, '') + ' (' + dataHora(r.quando) + ')'); })
      .catch(function (e) { est.anterior = null; $('#ax-ant-info').innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; });
  }
  function usarAnterior(bytes, nome) {
    try {
      var wb = window.XLSX.read(bytes, { type: 'array', cellDates: true, cellStyles: true });
      var aba = wb.SheetNames.filter(function (n) { return /faturas (nao|não) geradas|faturas pendentes/i.test(n); })[0] || wb.SheetNames.filter(function (n) { return !/resumo|legenda|anterior/i.test(n); })[0];
      var m = window.XLSX.utils.sheet_to_json(wb.Sheets[aba], { header: 1, raw: true, defval: '' });
      var p = AX.interpretarPlanilha(m);
      if (!p) throw new Error('Não encontrei a coluna de instalação na aba "' + aba + '".');
      est.anterior = { plan: p, nome: nome, ws: wb.Sheets[aba] };
      $('#ax-ant-info').innerHTML = '✔ Auditoria anterior: <b>' + esc(nome) + '</b> (aba ' + esc(aba) + ', ' + n(p.linhas.length) + ' linhas). A nova vai sair como <b>revisada</b>.';
    } catch (e) { est.anterior = null; $('#ax-ant-info').innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; }
  }
  function gatewayUsado() { return est.gwExtra ? { g: est.gwExtra, nome: est.gwExtraNome } : (est.gw ? { g: est.gw, nome: est.gwNome } : null); }
  function mostrarGw() {
    var u = gatewayUsado();
    $('#ax-gw-info').innerHTML = u ? '✔ Legenda 2 com a planilha do gateway <b>' + esc(u.nome) + '</b> (' + n(u.g.faturas) + ' faturas).'
      : 'Sem planilha do gateway: a Legenda 2 fica só com a explicação, para pintar à mão.';
  }

  function atualizarDicaMes() {
    var m = $('#ax-mes').value, nome = ($('#ax-nome') && $('#ax-nome').value) || '', doNome = AX.mesDoTexto(nome);
    if (!m) { $('#ax-mes-dica').textContent = 'Escolha o mês de referência.'; return; }
    var txt = est.tipo === 'faturas' ? 'A auditoria vai conferir só o período de uso ' + AX.usoDe(m) + ' (' + AX.rotCurto(m) + ').'
      : 'A auditoria vai conferir os períodos de uso ' + AX.usoDe(m) + ' (' + AX.rotCurto(m) + ') e ' + AX.usoDe(AX.proximoMes(m)) + ' (' + AX.rotCurto(AX.proximoMes(m)) + ').';
    if (!nome) txt += ' Se a planilha não tiver nome, escreva um aqui (ex.: ' + TIPOS[est.tipo].planilha + ' ' + AX.rotCurto(m).replace('/', ' ') + ').';
    else if (!doNome) txt += ' Não encontrei o mês no nome: confira o mês escolhido ao lado.';
    else if (doNome !== m) txt += ' Atenção: o nome indica ' + AX.rotCurto(doNome) + ', mas o mês escolhido é ' + AX.rotCurto(m) + '.';
    $('#ax-mes-dica').textContent = txt;
  }
  function podeGerar() { $('#ax-gerar').disabled = !(est.plan && est.arquivos && est.arquivos.length && $('#ax-mes').value && $('#ax-nome').value.trim() && $('#ax-data-xml').value) || est.gerando; }

  /* ---------------- planilha ---------------- */
  function escolherAba(abas) { // { nome: matriz } -> melhor interpretação
    var melhor = null;
    Object.keys(abas).forEach(function (nome) {
      var p = AX.interpretarPlanilha(abas[nome]); if (!p) return;
      var nn = String(nome).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
      // Faturas Pendentes: a aba "Pendentes"; Contratos: a aba dos contratos sem fatura (ou a com "Mês de referência")
      var pref = est.tipo === 'faturas' ? /^pendentes/.test(nn) : (/sem fatura|^semana|nao geradas/.test(nn) || p.idx.mesRef >= 0);
      var pontos = p.linhas.length + (pref ? 1e6 : 0);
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
    $('#ax-so-sem-l').hidden = !(est.tipo === 'contratos' && est.plan.idx.mesRef >= 0);
    $('#ax-nome').value = nome || ''; var m = AX.mesDoTexto(nome); if (m) $('#ax-mes').value = m;
    atualizarDicaMes(); mostrarPlanInfo(); podeGerar();
  }
  function mostrarPlanInfo() {
    var p = est.plan; if (!p) return;
    if (est.tipo === 'faturas' || p.idx.mesRef < 0) {
      $('#ax-plan-info').innerHTML = '✔ Planilha lida (aba ' + esc(est.planAba) + '): serão auditadas as <b>' + n(p.linhas.length) + '</b> linhas.';
      return;
    }
    var sem = p.linhas.filter(function (l) { return AX.eSemFatura(p, l); }).length, so = $('#ax-so-sem').checked;
    $('#ax-plan-info').innerHTML = '✔ Planilha lida (aba ' + esc(est.planAba) + '): ' + n(p.linhas.length) + ' linhas, ' +
      n(sem) + ' com "Contrato sem faturas". Serão auditadas <b>' + n(so ? sem : p.linhas.length) + '</b>.';
  }
  function lerArquivo() {
    var f = this.files[0]; if (!f) return;
    $('#ax-plan-info').textContent = 'Lendo o arquivo…'; $('#ax-reg').value = ''; est.reg = null; est.gw = null; est.gwNome = '';
    var g0 = null;
    f.arrayBuffer().then(function (buf) {
      var wb = window.Planilhas.lerArquivo(f.name, buf), abas = {};
      wb.SheetNames.forEach(function (nm) { abas[nm] = window.XLSX.utils.sheet_to_json(wb.Sheets[nm], { header: 1, raw: true, defval: '' }); });
      usarPlanilha(escolherAba(abas), f.name.replace(/\.[^.]+$/, ''), '');
      g0 = gatewayDoLivro({ nomes: wb.SheetNames, abas: abas }); if (g0) { est.gw = g0; est.gwNome = f.name; }
      mostrarGw();
    }).catch(function (e) { $('#ax-plan-info').innerHTML = '<span class="erro">Não consegui ler o arquivo: ' + esc(e.message) + '</span>'; });
  }

  /* ---------------- pasta ---------------- */
  function escolherPasta() {
    est.dataPasta = null;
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
    est.dataPasta = null; est.pastaNome = '';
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
    var zips = lista.filter(function (a) { return a.zip; });
    Promise.all(zips.map(function (a) { return a.obter().then(function (f) { return f.lastModified || 0; }).catch(function () { return 0; }); })).then(function (ts) {
      if (est.dataPasta) { $('#ax-data-xml').value = est.dataPasta; podeGerar(); return; } // a data do nome da pasta vale mais
      var t = Math.max.apply(null, [0].concat(ts)); if (!t) return;
      var d = new Date(t), p2 = function (x) { return ('0' + x).slice(-2); };
      $('#ax-data-xml').value = d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate()); podeGerar();
    });
    var ks = Object.keys(grupos).sort();
    var dn = /\b(\d{2})[-\/.](\d{2})[-\/.](20\d{2})\b/.exec(est.pastaNome || ''), mes = dn ? null : AX.mesDoTexto(est.pastaNome);
    if (dn) est.dataPasta = dn[3] + '-' + dn[2] + '-' + dn[1];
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
    var mes = $('#ax-mes').value, p = est.plan, so = $('#ax-so-sem').checked, app = APP(), ant = est.anterior;
    if (ant) { p = AX.mesclarRevisao(p, ant.plan); so = false; }
    if (!window.JSZip) { progresso('Não consegui carregar o leitor de zip. Recarregue a página.'); return; }
    est.gerando = true; podeGerar(); $('#ax-resultado').innerHTML = '';
    var insts = {}, ucs = {};
    p.linhas.forEach(function (l) {
      if (est.tipo === 'contratos' && p.idx.mesRef >= 0 && so && !AX.eSemFatura(p, l)) return;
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
      var gu = gatewayUsado(), dx = $('#ax-data-xml').value.split('-');
      res = AX.auditar(p, dados, mes, { tipo: est.tipo, soSemFatura: est.tipo === 'contratos' && p.idx.mesRef >= 0 && so,
        gateway: gu ? gu.g : null, gatewayNome: gu ? gu.nome : '', dataXml: dx.length === 3 ? dx[2] + '/' + dx[1] + '/' + dx[0] : '' });
      if (ant) { res.revisao = p.revisao; res.anterior = { nome: ant.nome, ws: ant.ws }; }
      progresso('Montando o Excel…');
      return esperar();
    }).then(function () {
      return AX.comCaixas(new Uint8Array(AX.gerarExcel(res, window.XLSX)), res, window.JSZip);
    }).then(function (b) {
      bytes = b; nome = AX.nomeArquivo(mes, est.tipo, !!ant);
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

  function chipsMes(c, mes, tipo) {
    var a = AX.rotCurto(mes).slice(0, 3), b = AX.rotCurto(AX.proximoMes(mes)).slice(0, 3), um = tipo === 'faturas';
    var rot = { verde: um ? 'teve em ' + a : 'teve em ' + a + ' e ' + b, azul: 'não teve em ' + a + ', teve em ' + b, amarelo: 'outros meses', vermelho: 'nenhum mês' };
    return '<div class="ax-chips">' + (um ? ['verde', 'amarelo', 'vermelho'] : ['verde', 'azul', 'amarelo', 'vermelho']).map(function (k) {
      return '<span class="ax-chip" style="background:' + CORES[k] + '"><b>' + n(c[k]) + '</b> ' + rot[k] + '</span>';
    }).join('') + '</div>';
  }
  function chipsLeg2(c2, mes, tipo) {
    if (!c2) return '';
    var L2 = AX.legenda2(AX.rotCurto(mes), tipo === 'faturas' ? null : AX.rotCurto(AX.proximoMes(mes)));
    return '<div class="ax-chips"><span class="dica" style="margin:0 6px 0 0">Legenda 2:</span>' + L2.filter(function (x) { return c2[x.nome]; }).map(function (x) {
      return '<span class="ax-chip" style="background:#' + x.cor + ';color:#' + x.letra + '" title="' + esc(x.texto) + '"><b>' + n(c2[x.nome]) + '</b> ' + esc(x.nome) + '</span>';
    }).join('') + '</div>';
  }
  function chipsLeg3(c3) {
    if (!c3) return '';
    var cor = {}; AX.legenda3.forEach(function (x) { cor[x.nome] = x.cor; });
    return '<div class="ax-chips"><span class="dica" style="margin:0 6px 0 0">Ouvidoria:</span>' + Object.keys(c3).sort(function (a, b) { return c3[b] - c3[a]; }).map(function (k) {
      return '<span class="ax-chip" style="background:#' + (cor[k] || 'FFE699') + '"><b>' + n(c3[k]) + '</b> ' + esc(k) + '</span>';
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
        '<p class="ajuda">' + n(r.auditadas) + ' linhas auditadas · mês de referência ' + AX.rotCurto(r.mes) + (r.tipo === 'faturas' ? ' (uso ' + AX.usoDe(r.mes) + ')' : ' (usos ' + AX.usoDe(r.mes) + ' e ' + AX.usoDe(AX.proximoMes(r.mes)) + ')') + (r.dataXml ? ' · XMLs baixados em ' + esc(r.dataXml) : '') + '.</p>' +
        chipsMes(r.contagem, r.mes, r.tipo) + chipsLeg2(r.contagem2, r.mes, r.tipo) + chipsLeg3(r.contagem3) +
        '<ul class="ax-leg">' + r.classes.map(function (k) { return '<li><span class="ax-q" style="background:' + CORES[k] + '"></span>' + esc(T[k].titulo) + '</li>'; }).join('') + '</ul>' +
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
    var reg = { id: id, tipo: res.tipo, mes: res.mes, nome: nome, arquivo: caminho, quando: agora.toISOString(), quem: app.nome(),
      planilha: { nome: $('#ax-nome').value.trim(), link: est.planLink, aba: est.planAba, registro: est.reg ? est.reg.id : '' }, pasta: est.pastaNome,
      dataXml: res.dataXml, gateway: res.gatewayNome, contagem2: res.contagem2, contagem3: res.contagem3,
      revisada: res.anterior ? { de: res.anterior.nome, contagem: res.revisao } : null,
      auditadas: res.auditadas, contagem: res.contagem, subAmarelo: res.subAmarelo, porGerador: res.porGerador, pastas: res.pastas };
    return repo.gravarBytes(caminho, bytes, 'Auditoria XML ' + AX.rotCurto(res.mes) + ' (' + app.nome() + ')').then(function () {
      return repo.atualizarJSON(IDX, [], function (lista) { lista.push(reg); return lista; }, 'Auditoria XML: índice (' + app.nome() + ')');
    }).then(function () { return reg; });
  }
  function carregarLista() {
    var repo = APP() && APP().repo(); if (!repo) return;
    repo.lerJSON(IDX, []).then(function (lista) { est.lista = lista; renderLista(); preencherAnteriores(); })
      .catch(function (e) { $('#ax-lista').innerHTML = '<p class="erro">' + esc(e.message) + '</p>'; });
  }
  function renderLista() {
    if (!$('#ax-lista')) return;
    var lista = (est.lista || []).filter(function (r) { return (r.tipo || 'contratos') === est.tipo; }).sort(function (a, b) { return b.mes.localeCompare(a.mes) || b.id.localeCompare(a.id); });
    if (!lista.length) { $('#ax-lista').innerHTML = '<p class="vazio">Nenhuma auditoria de ' + TIPOS[est.tipo].titulo + ' salva ainda.</p>'; return; }
    var html = '', mesAtual = '';
    lista.forEach(function (r) {
      if (r.mes !== mesAtual) { if (mesAtual) html += '</div>'; mesAtual = r.mes; html += '<h4 class="ax-mes-tit">' + esc(AX.rotLongo(r.mes)) + ' <span class="dica" style="margin:0">(' + (est.tipo === 'faturas' ? 'uso ' + AX.usoDe(r.mes) : 'usos ' + AX.usoDe(r.mes) + ' e ' + AX.usoDe(AX.proximoMes(r.mes))) + ')</span></h4><div class="ax-itens">'; }
      html += '<div class="ax-item" data-id="' + esc(r.id) + '"><div class="ax-item-txt"><b>' + esc(r.nome) + '</b><br><span class="dica" style="margin:0">' + esc(dataHora(r.quando)) + ' · ' + esc(r.quem || '') +
        ' · ' + n(r.auditadas) + ' linhas' + (r.planilha && r.planilha.nome ? ' · planilha: ' + esc(r.planilha.nome) : '') + (r.pasta ? ' · pasta: ' + esc(r.pasta) : '') + (r.dataXml ? ' · XMLs de ' + esc(r.dataXml) : '') + (r.revisada ? ' · <b>revisada</b> de ' + esc(r.revisada.de) + ' (' + n(r.revisada.contagem.cont) + ' continuam, ' + n(r.revisada.contagem.novo) + ' novos, ' + n(r.revisada.contagem.ant) + ' só na anterior)' : '') + '</span>' + chipsMes(r.contagem || {}, r.mes, r.tipo) + chipsLeg2(r.contagem2, r.mes, r.tipo) + chipsLeg3(r.contagem3) + '</div>' +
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


  /* ================= Parte 1: montar a pasta do dia ================= */
  var PARTE1 =
    '<div class="card" style="margin-top:14px" id="ax-p1">' +
      '<div class="card-titulo"><span class="selo">1</span><h2>Parte 1 – Montar a pasta do dia (arquivos da CEMIG)</h2></div>' +
      '<p class="ajuda">Se a pasta já está pronta no computador, pule para a <b>Parte 2</b>.</p>' +
      '<p class="ax-sub-tit">Jeito automático (recomendado):</p><p class="ajuda" style="margin-top:0">Com a extensão <b>Wisecoop – XMLs da CEMIG</b> instalada, use o passo <b>c</b> abaixo: você faz o login no Cemig Atende e a plataforma baixa o arquivo de todos os geradores da lista sozinha.</p>' +
      '<p class="ax-sub-tit">Jeito manual, no site da CEMIG:</p>' +
      '<ol class="ax-simples">' +
        '<li>Entre no <b>CEMIG Atende</b> com o acesso da cooperativa.</li>' +
        '<li>No topo da página, escolha a <b>instalação do gerador</b> (os geradores estão na lista abaixo).</li>' +
        '<li>Clique em <b>Mini / Micro Geração Distribuída</b> e depois em <b>Consulta Saldo GD</b>. O arquivo baixa sozinho.</li>' +
        '<li>Volte e repita para <b>cada gerador</b>. Não precisa tirar do zip nem renomear nada.</li>' +
      '</ol>' +
      '<p class="ax-sub-tit">Aqui na plataforma:</p>' +
      '<div class="ax-passos">' +
        '<div class="ax-passo"><div class="ax-num">a</div><div class="ax-corpo"><b>Dia em que os arquivos foram baixados</b> <span class="dica" style="margin:0">(pode montar uma pasta por dia)</span>' +
          '<div class="filtros"><input type="date" id="ax1-mes" class="campo" style="width:auto"><span class="dica" id="ax1-mes-dica" style="margin:0"></span></div></div></div>' +
        (window.FC.lado === 'ws'
            ? '<div class="ax-passo"><div class="ax-num">b</div><div class="ax-corpo"><b>Lista de geradores</b> <span class="dica" style="margin:0">(o relatório <b>completo de usinas</b> do Origem – entram as usinas Conectadas e Em processo de desconexão – ou outra planilha com as colunas Instalação e Gerador)</span>' +
              '<details class="onde-pegar"><summary>Onde pegar o relatório de usinas?</summary><ol><li>No <b>Origem</b>, gere o relatório <b>completo de usinas</b> (baixa <b>RelatorioUsinas-completo<i>dd-mm-aaaa</i>.xls</b>).</li><li>Envie o arquivo como ele baixou.</li></ol></details>'
            : '<div class="ax-passo"><div class="ax-num">b</div><div class="ax-corpo"><b>Lista de geradores</b> <span class="dica" style="margin:0">(a planilha de <b>ordem de pagamento</b> do sistema – pega os geradores dos 2 meses mais recentes – ou outra planilha com as colunas Instalação e Gerador)</span>' +
              '<details class="onde-pegar"><summary>Onde pegar a ordem de pagamento?</summary><ol><li>No sistema (<b>' + window.FC.sistema + '</b>), menu da esquerda: <b>Gerador → Ordem de pagamento</b>.</li><li>Desça até o fim da lista.</li><li>Não precisa filtrar nada (todos os status, todos os geradores, datas em branco).</li><li>Clique em <b>Gerar relatório</b>. Baixa o arquivo <b>ordemPagamento_….xlsx</b>.</li></ol></details>') +
          '<div class="filtros" style="margin-top:6px"><input type="file" id="ax1-ger-arq" accept=".xlsx,.xls,.csv"></div>' +
          '<div class="dica" id="ax1-ger-info">Carregando a última lista salva…</div></div></div>' +
        '<div class="ax-passo"><div class="ax-num">c</div><div class="ax-corpo"><b>Baixar automaticamente da CEMIG</b> <span class="dica" style="margin:0">(todos os geradores da lista, sem clicar um por um)</span>' +
          '<div class="dica" id="ax1-auto-ext" style="margin-top:4px"></div>' +
          '<div class="filtros" style="margin-top:6px">' +
            '<button class="btn" type="button" id="ax1-auto-abrir" disabled>1. Abrir o Cemig Atende e fazer o login</button>' +
            '<button class="btn btn-primario" type="button" id="ax1-auto-baixar" disabled>2. Baixar os XMLs</button>' +
            '<select id="ax1-auto-quais" class="campo" style="width:auto"><option value="faltam">só dos geradores que faltam</option><option value="todos">de todos os geradores da lista</option></select>' +
            '<button class="btn" type="button" id="ax1-auto-parar" hidden>Parar</button></div>' +
          '<div class="dica" id="ax1-auto-prog"></div><div id="ax1-auto-erros"></div>' +
          '<details class="dica" style="margin-top:6px"><summary>Como instalar a extensão (uma vez por computador)</summary><ol>' +
            '<li>Clique em <button class="btn" type="button" id="ax1-ext-salvar">📁 Salvar a extensão no computador</button> e escolha onde guardar (ex.: <b>Documentos</b>). A plataforma cria lá a pasta <b>wisecoop-xmls-cemig</b>, já pronta, sem precisar descompactar. <span class="dica" style="margin:0">(use o Chrome)</span> <span class="dica" id="ax1-ext-msg" style="margin:0"></span></li>' +
            '<li>Clique em <button class="btn" type="button" id="ax1-ext-pagina">📋 Copiar o endereço das extensões</button>, abra uma aba nova (<b>Ctrl+T</b>), cole (<b>Ctrl+V</b>) e aperte <b>Enter</b>. Na página que abrir, ligue o <b>Modo do desenvolvedor</b> (canto superior direito). <span class="dica" id="ax1-ext-pag-msg" style="margin:0"></span></li>' +
            '<li>Clique em <b>Carregar sem compactação</b> e escolha a pasta <b>wisecoop-xmls-cemig</b>. Vai aparecer "Wisecoop – XMLs da CEMIG". Não apague essa pasta depois: o Chrome usa a extensão a partir dela.</li>' +
            '<li>Volte para esta página e recarregue (F5). Aqui em cima vai aparecer "Extensão instalada".</li></ol>' +
            '<p>A extensão só funciona no Cemig Atende e nesta plataforma. Ela não guarda senha: o login é sempre feito por você, na aba da CEMIG.</p></details>' +
        '</div></div>' +
        '<div class="ax-passo"><div class="ax-num">d</div><div class="ax-corpo"><b>Ou coloque os arquivos baixados à mão</b> <span class="dica" style="margin:0">(escolha todos de uma vez, ou arraste para cá)</span>' +
          '<div class="ax-soltar" id="ax1-soltar"><input type="file" id="ax1-arqs" accept=".zip,.xml" multiple><span class="dica" style="margin:0">ou arraste os arquivos aqui</span></div>' +
          '<div class="dica" id="ax1-arqs-info"></div></div></div>' +
      '</div>' +
      '<div id="ax1-conferencia"></div>' +
      '<div class="filtros" style="margin-top:12px">' +
        '<button class="btn btn-primario" type="button" id="ax1-salvar" disabled>💾 Salvar a pasta no computador</button>' +
        '<button class="btn" type="button" id="ax1-usar" disabled>Usar na auditoria (Parte 2) →</button>' +
        '<button class="btn" type="button" id="ax1-limpar-tudo" disabled>🧹 Limpar os arquivos da CEMIG</button>' +
        '<span class="dica" id="ax1-msg" style="margin:0"></span></div>' +
    '</div>';

  var p1 = { geradores: null, gerInfo: '', org: null, conf: null, entradas: [] };
  function diaHoje() { var d = hoje(), p = function (x) { return ('0' + x).slice(-2); }; return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()); }
  function nomePastaMes() { var d = ($('#ax1-mes').value || diaHoje()).split('-'); return 'Auditoria XML - ' + d[2] + '-' + d[1] + '-' + d[0]; }
  function iniciarParte1() {
    $('#ax1-mes').value = diaHoje(); dicaP1();
    $('#ax1-mes').addEventListener('change', dicaP1);
    $('#ax1-ger-arq').addEventListener('change', lerListaGeradores);
    $('#ax1-arqs').addEventListener('change', function () { receberArquivos(this.files); this.value = ''; });
    var zona = $('#ax1-soltar');
    zona.addEventListener('dragover', function (e) { e.preventDefault(); zona.classList.add('sobre'); });
    zona.addEventListener('dragleave', function () { zona.classList.remove('sobre'); });
    zona.addEventListener('drop', function (e) { e.preventDefault(); zona.classList.remove('sobre'); receberArquivos(e.dataTransfer.files); });
    $('#ax1-salvar').addEventListener('click', salvarNoComputador);
    $('#ax1-usar').addEventListener('click', usarNaAuditoria);
    $('#ax1-limpar-tudo').addEventListener('click', limparCemig);
    if (!window.showDirectoryPicker) $('#ax1-salvar').title = 'Disponível no Chrome e no Edge';
    carregarGeradores();
    iniciarAuto();
  }
  /** Tira todos os arquivos da CEMIG colocados na Parte 1 (a lista de geradores continua). */
  function limparCemig() {
    p1.entradas = []; p1.org = null; p1.conf = null;
    $('#ax1-arqs').value = ''; $('#ax1-arqs-info').textContent = ''; $('#ax1-auto-prog').textContent = ''; $('#ax1-auto-erros').innerHTML = ''; $('#ax1-msg').textContent = '✔ Arquivos da CEMIG limpos. A lista de geradores continua salva.';
    conferirP1();
  }
  function dicaP1() { $('#ax1-mes-dica').textContent = 'A pasta vai se chamar "' + nomePastaMes() + '".'; }
  function carregarGeradores() {
    var repo = APP() && APP().repo(); if (!repo) return;
    repo.lerJSON(GERADORES, null).then(function (j) {
      if (j && j.geradores && j.geradores.length && !p1.geradores) {
        p1.geradores = j.geradores;
        p1.gerInfo = 'Usando a última lista salva (' + j.geradores.length + ' geradores, enviada por ' + (j.quem || '—') + ' em ' + dataHora(j.quando) + (j.arquivo ? ', arquivo ' + j.arquivo : '') + '). Para trocar, escolha outra planilha.';
      } else if (!p1.geradores) p1.gerInfo = 'Nenhuma lista salva ainda. Escolha a planilha de geradores.';
      $('#ax1-ger-info').textContent = p1.gerInfo; conferirP1(); podeBaixar();
    }).catch(function (e) { $('#ax1-ger-info').textContent = e.message; });
  }
  function lerListaGeradores() {
    var f = this.files[0]; if (!f) return;
    $('#ax1-ger-info').textContent = 'Lendo…';
    f.arrayBuffer().then(function (buf) {
      var wb = window.Planilhas.lerArquivo(f.name, buf), melhor = null;
      wb.SheetNames.forEach(function (nm) {
        var g = window.AuditoriaXMLPasta.lerGeradores(window.XLSX.utils.sheet_to_json(wb.Sheets[nm], { header: 1, raw: true, defval: '' }));
        if (g && (!melhor || g.length > melhor.length)) melhor = g;
      });
      if (!melhor || !melhor.length) throw new Error('Não encontrei as colunas "Número instalação" e "Gerador" nessa planilha.');
      p1.geradores = melhor;
      var app = APP();
      p1.gerInfo = '✔ ' + melhor.length + ' geradores lidos de ' + f.name + '. A lista fica salva na plataforma para as próximas vezes.';
      $('#ax1-ger-info').textContent = p1.gerInfo; conferirP1(); podeBaixar();
      return app.repo().gravarBytes(GERADORES, new TextEncoder().encode(JSON.stringify({ quando: new Date().toISOString(), quem: app.nome(), arquivo: f.name, geradores: melhor })),
        'Auditoria XML: lista de geradores (' + app.nome() + ')').catch(function () {
          return app.repo().info(GERADORES).then(function (m) { return app.repo().gravarBytes(GERADORES, new TextEncoder().encode(JSON.stringify({ quando: new Date().toISOString(), quem: app.nome(), arquivo: f.name, geradores: melhor })), 'Auditoria XML: lista de geradores (' + app.nome() + ')', m && m.sha); });
        });
    }).catch(function (e) { $('#ax1-ger-info').innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; });
  }
  function receberArquivos(files) {
    var novos = Array.prototype.slice.call(files || []);
    if (!novos.length) return;
    novos.forEach(function (f) { if (!p1.entradas.some(function (e) { return e.nome === f.name && e.dados.size === f.size; })) p1.entradas.push({ nome: f.name, dados: f }); });
    $('#ax1-arqs-info').textContent = 'Abrindo os arquivos…';
    window.AuditoriaXMLPasta.organizar(p1.entradas, window.JSZip, function (t) { $('#ax1-arqs-info').textContent = t; }).then(function (org) {
      p1.org = org;
      $('#ax1-arqs-info').innerHTML = n(p1.entradas.length) + ' arquivo(s) colocado(s): ' + esc(p1.entradas.map(function (e) { return e.nome; }).join(', '));
      conferirP1();
    });
  }
  function conferirP1() {
    var PZ = window.AuditoriaXMLPasta, el = $('#ax1-conferencia');
    if (!p1.org && !p1.geradores) { el.innerHTML = ''; $('#ax1-salvar').disabled = true; $('#ax1-usar').disabled = true; $('#ax1-limpar-tudo').disabled = !p1.entradas.length; return; }
    var conf = PZ.conferir(p1.org || { relatorios: {}, avisos: [] }, p1.geradores || []);
    p1.conf = conf;
    var linhas = conf.itens.map(function (it) {
      var ok = it.rels.length > 0, r = it.rels[0];
      return '<tr class="' + (ok ? 'ok' : 'falta') + '"><td>' + (ok ? '✔' : '⚠') + '</td><td>' + esc(it.g.inst) + '</td><td>' + esc(it.g.nome) + (it.g.sigla ? ' <span class="dica" style="margin:0">(' + esc(it.g.sigla) + ')</span>' : '') + '</td>' +
        '<td>' + (ok ? it.rels.map(function (x) { return esc(x.rel); }).join(', ') : '<b>Falta baixar</b>') + '</td>' +
        '<td>' + (ok ? (r.zip || r.xmlGrandeSolto ? '✔' : '<span class="erro">falta</span>') : '') + '</td><td>' + (ok ? n(Object.keys(r.pequenos).length) : '') + '</td></tr>';
    }).join('');
    var fora = conf.fora.map(function (r) {
      return '<tr class="falta"><td>?</td><td>' + esc(r.inst || '—') + '</td><td><span class="erro">Gerador não está na lista</span></td><td>' + esc(r.rel) + '</td><td>' + (r.zip || r.xmlGrandeSolto ? '✔' : '<span class="erro">falta</span>') + '</td><td>' + n(Object.keys(r.pequenos).length) + '</td></tr>';
    }).join('');
    var faltam = conf.itens.filter(function (it) { return !it.rels.length; }).length, prontos = conf.itens.length - faltam;
    var avisos = p1.org && p1.org.avisos.length ? '<details class="dica"><summary>' + p1.org.avisos.length + ' aviso(s)</summary><ul>' + p1.org.avisos.map(function (a) { return '<li>' + esc(a) + '</li>'; }).join('') + '</ul></details>' : '';
    var tabela = '<div class="tabela-wrap"><table class="tabela ax-tab ax-conf"><thead><tr><th></th><th>Instalação</th><th>Gerador</th><th>Relatório</th><th>XML grande</th><th>XMLs pequenos</th></tr></thead><tbody>' + linhas + fora + '</tbody></table></div>';
    var semArquivos = !p1.org || !Object.keys(p1.org.relatorios).length;
    if (semArquivos) {
      // sem arquivos colocados: não mostra a tabela de "Falta baixar" (parecia que ainda havia arquivos); só a lista, recolhida
      el.innerHTML = '<p class="dica" style="margin-top:10px">Nenhum arquivo da CEMIG colocado ainda.' + (p1.geradores ? ' A lista tem <b>' + conf.itens.length + ' geradores</b>.' : '') + '</p>' +
        (p1.geradores ? '<details class="dica"><summary>Ver a lista de geradores</summary>' + tabela + '</details>' : '');
    } else {
      el.innerHTML = tabela + '<p class="dica">' + (p1.geradores ? prontos + ' de ' + conf.itens.length + ' geradores com arquivo.' + (faltam ? ' <b>Faltam ' + faltam + '</b>: use o passo c ("só dos geradores que faltam") ou coloque aqui.' : ' Todos os geradores da lista estão aqui.') : 'Coloque a lista de geradores para conferir se falta algum.') + '</p>' + avisos;
    }
    var tem = p1.org && Object.keys(p1.org.relatorios).length > 0;
    $('#ax1-salvar').disabled = !tem || !window.showDirectoryPicker; $('#ax1-usar').disabled = !tem; $('#ax1-limpar-tudo').disabled = !p1.entradas.length;
  }
  /* ---------- c) download automático pela extensão "Wisecoop – XMLs da CEMIG" ---------- */
  var ext = { versao: null, rodando: false, logado: false, recebidos: [], erros: [], espera: null };
  function extMsg(m) { window.postMessage(Object.assign({ para: 'ext-cemig' }, m), location.origin); }
  function nomeGer(inst) { var g = (p1.geradores || []).filter(function (x) { return x.inst === inst; })[0]; return g ? g.nome : ''; }
  function iniciarAuto() {
    window.addEventListener('message', function (e) { if (e.source === window && e.data && e.data.de === 'ext-cemig') tratarExt(e.data); });
    // a própria página abre o Cemig Atende numa aba nova (o clique garante que o Chrome deixa abrir); a extensão depois acha essa aba
    $('#ax1-auto-abrir').addEventListener('click', function () {
      var w = window.open('https://atende.cemig.com.br/', '_blank');
      if (!w) extMsg({ acao: 'abrir' }); // se o Chrome bloquear a janela, a extensão abre
      tratarExt({ acao: 'aberto' });
    });
    $('#ax1-auto-baixar').addEventListener('click', baixarAuto);
    $('#ax1-ext-salvar').addEventListener('click', salvarExtensao);
    $('#ax1-ext-pagina').addEventListener('click', abrirPaginaExtensoes);
    $('#ax1-auto-parar').addEventListener('click', function () { extMsg({ acao: 'parar' }); $('#ax1-auto-prog').textContent = 'Parando depois do gerador atual…'; });
    setTimeout(checarExt, 300);
  }
  function checarExt() {
    ext.versao = document.documentElement.getAttribute('data-ext-cemig');
    if (!ext.versao) {
      $('#ax1-auto-ext').innerHTML = '⚠ A extensão <b>Wisecoop – XMLs da CEMIG</b> não está instalada neste navegador. Veja abaixo como instalar (leva 1 minuto), ou use a opção <b>d</b> para colocar os arquivos à mão.';
      return;
    }
    $('#ax1-auto-abrir').disabled = false;
    $('#ax1-auto-ext').textContent = '✔ Extensão instalada (versão ' + ext.versao + '). Conferindo o Cemig Atende…';
    extMsg({ acao: 'verificar' });
  }
  function podeBaixar() { $('#ax1-auto-baixar').disabled = !(ext.logado && p1.geradores && p1.geradores.length) || ext.rodando; }
  function esperarLogin() {
    clearInterval(ext.espera); var fim = Date.now() + 15 * 60000;
    ext.espera = setInterval(function () { if (ext.logado || Date.now() > fim) { clearInterval(ext.espera); return; } extMsg({ acao: 'verificar' }); }, 4000);
  }
  function tratarExt(m) {
    var prog = $('#ax1-auto-prog');
    if (m.acao === 'status') {
      ext.logado = !!(m.aba && m.logado);
      $('#ax1-auto-ext').innerHTML = '✔ Extensão instalada (versão ' + esc(ext.versao || '') + '). ' + (!m.aba ? 'Clique em <b>1</b> para abrir o Cemig Atende e faça o login.' : !m.logado ? 'O Cemig Atende está aberto, mas <b>sem login</b>: faça o login na aba da CEMIG (esta página percebe sozinha).' : '<b>Cemig Atende aberto e logado.</b> Clique em <b>2</b> para baixar.');
      // continua conferindo sozinha até achar o login (a aba pode ter sido aberta fora daqui ou a página recarregada)
      if (!ext.logado) esperarLogin(); else clearInterval(ext.espera);
      if (m.erro && !ext.logado) $('#ax1-auto-ext').insertAdjacentHTML('beforeend', ' <small class="ajuda">(' + esc(m.erro) + ')</small>');
      if (ext.versao && ext.versao < '1.0.6') $('#ax1-auto-ext').insertAdjacentHTML('beforeend', '<br>⚠ Há uma <b>versão nova da extensão (1.0.6)</b>, que reconhece o login (inclusive o automático) e corrige o erro "Cannot access contents of the page" e acha o login mesmo com várias abas da CEMIG abertas: em "Como instalar a extensão", clique de novo em <b>Salvar a extensão no computador</b> (mesma pasta) e, em chrome://extensions, clique no ↻ da extensão.');
      podeBaixar();
    } else if (m.acao === 'aberto') {
      $('#ax1-auto-ext').innerHTML = 'Faça o login (e o captcha) na aba do Cemig Atende que abriu. Esta página percebe sozinha quando terminar.' + (ext.versao ? ' <small class="ajuda">(extensão ' + esc(ext.versao) + ')</small>' : '');
      esperarLogin();
    } else if (m.acao === 'comecou') {
      prog.innerHTML = '⏳ Baixando <b>' + m.n + ' de ' + m.total + '</b> – ' + esc(m.inst) + ' ' + esc(nomeGer(m.inst)) + '… <span style="margin:0">(' + ext.recebidos.length + ' baixados' + (ext.erros.length ? ', ' + ext.erros.length + ' com problema' : '') + ')</span>';
    } else if (m.acao === 'item') {
      if (m.ok && m.bytes) ext.recebidos.push(new File([m.bytes], 'Consulta Saldo GD ' + m.inst + '.zip', { type: 'application/zip' }));
      else if (m.erro !== 'login' && m.erro !== 'perfil') ext.erros.push({ inst: m.inst, msg: m.msg || m.erro });
      $('#ax1-auto-erros').innerHTML = ext.erros.length ? '<details class="dica"><summary>' + ext.erros.length + ' gerador(es) sem arquivo</summary><ul>' + ext.erros.map(function (x) { return '<li>' + esc(x.inst) + ' ' + esc(nomeGer(x.inst)) + ': ' + esc(x.msg) + '</li>'; }).join('') + '</ul></details>' : '';
    } else if (m.acao === 'fim' || (m.acao === 'desconectou' && ext.rodando)) {
      ext.rodando = false; $('#ax1-auto-parar').hidden = true; podeBaixar();
      var n = ext.recebidos.length, txt = { ok: '✔ Download terminado', parado: 'Download parado', login: '⚠ O login do Cemig Atende caiu no meio. Faça o login de novo na aba da CEMIG e clique em 2 (com "só dos geradores que faltam") para continuar de onde parou', perfil: '⚠ O Cemig Atende está logado, mas com um acesso que não tem a busca de instalação da cooperativa (a extensão usa a mesma tela de quando se escolhe a instalação do gerador no topo, no acesso da cooperativa). Entre no Cemig Atende com o acesso da cooperativa e clique em 2 de novo', 'sem-aba': '⚠ Não achei a aba do Cemig Atende. Clique em 1, faça o login e tente de novo', erro: '⚠ Erro: ' + (m.msg || '') }[m.motivo] || '⚠ A extensão parou de responder';
      prog.innerHTML = txt + '. ' + n + ' arquivo(s) baixado(s)' + (ext.erros.length ? ', ' + ext.erros.length + ' gerador(es) sem arquivo (veja abaixo)' : '') + '.' + (n ? ' Organizando na pasta…' : '');
      if (m.motivo === 'login') { ext.logado = false; esperarLogin(); podeBaixar(); }
      if (n) { var lote = ext.recebidos; ext.recebidos = []; receberArquivos(lote); }
    } else if (m.acao === 'erro') {
      prog.innerHTML = '<span class="erro">' + esc(m.msg) + '</span>';
    }
  }
  /** Grava a extensão já descompactada numa pasta escolhida (Chrome/Edge), para "Carregar sem compactação". */
  var ARQS_EXT = ['manifest.json', 'background.js', 'ponte.js', 'icone.png'];
  function salvarExtensao() {
    var msg = $('#ax1-ext-msg');
    if (!window.showDirectoryPicker) { msg.innerHTML = 'Seu navegador não permite criar pastas: use o link do zip ao lado.'; return; }
    window.showDirectoryPicker({ id: 'extensao-cemig', mode: 'readwrite', startIn: 'documents' }).then(function (destino) {
      msg.textContent = 'Salvando…';
      return destino.getDirectoryHandle('wisecoop-xmls-cemig', { create: true }).then(function (pasta) {
        return ARQS_EXT.reduce(function (p, nome) {
          return p.then(function () { return fetch('extensao-cemig/' + nome + '?v=' + Date.now(), { cache: 'no-store' }); })
            .then(function (r) { if (!r.ok) throw new Error('não consegui baixar ' + nome); return r.blob(); })
            .then(function (b) { return pasta.getFileHandle(nome, { create: true }).then(function (fh) { return fh.createWritable().then(function (w) { return w.write(b).then(function () { return w.close(); }); }); }); });
        }, Promise.resolve());
      }).then(function () { msg.innerHTML = '✔ Pasta <b>wisecoop-xmls-cemig</b> criada em "' + esc(destino.name) + '". Agora siga os passos 2 e 3.'; });
    }).catch(function (e) { if (e && e.name === 'AbortError') { msg.textContent = ''; return; } msg.innerHTML = '<span class="erro">' + esc(e.message) + '</span>'; });
  }
  /* O Chrome não deixa um site abrir chrome://extensions direto: o botão só copia o endereço para a pessoa colar numa aba nova. */
  function abrirPaginaExtensoes() {
    var msg = $('#ax1-ext-pag-msg'), END = 'chrome://extensions';
    var copiar = navigator.clipboard && navigator.clipboard.writeText ? navigator.clipboard.writeText(END) : Promise.reject();
    copiar.then(function () { msg.innerHTML = '✔ Copiado! Agora: <b>Ctrl+T</b> (aba nova), <b>Ctrl+V</b> e <b>Enter</b>.'; }, function () { msg.innerHTML = 'Não consegui copiar: numa aba nova, digite <b>chrome://extensions</b> e aperte Enter.'; });
  }
  function baixarAuto() {
    if (!p1.geradores || !p1.geradores.length) { $('#ax1-auto-prog').textContent = 'Coloque a lista de geradores (passo b) primeiro.'; return; }
    var quais = $('#ax1-auto-quais').value, conf = p1.conf, lista;
    if (quais === 'faltam' && conf) lista = conf.itens.filter(function (it) { return !it.rels.length; }).map(function (it) { return it.g; });
    else lista = p1.geradores.slice();
    if (!lista.length) { $('#ax1-auto-prog').textContent = '✔ Nenhum gerador faltando. Para baixar de novo, escolha "de todos os geradores da lista".'; return; }
    ext.rodando = true; ext.recebidos = []; ext.erros = []; $('#ax1-auto-erros').innerHTML = '';
    $('#ax1-auto-parar').hidden = false; podeBaixar();
    $('#ax1-auto-prog').textContent = 'Começando: ' + lista.length + ' gerador(es). Leva uns 10 segundos por gerador; deixe a aba do Cemig Atende aberta.';
    extMsg({ acao: 'baixar', geradores: lista.map(function (g) { return { inst: g.inst }; }) });
  }
  function listaDaPasta() { return window.AuditoriaXMLPasta.arquivosDaPasta(p1.conf, window.JSZip); }
  function salvarNoComputador() {
    var msg = $('#ax1-msg'), nomeRaiz = nomePastaMes();
    window.showDirectoryPicker({ id: 'auditoria-xml-salvar', mode: 'readwrite' }).then(function (destino) {
      msg.textContent = 'Salvando…';
      return listaDaPasta().then(function (lista) {
        return destino.getDirectoryHandle(nomeRaiz, { create: true }).then(function (raizDir) {
          var feitos = 0;
          return lista.reduce(function (p, a) {
            return p.then(function () {
              var partes = a.caminho.split('/'), nome = partes.pop();
              return partes.reduce(function (pd, parte) { return pd.then(function (d) { return d.getDirectoryHandle(parte, { create: true }); }); }, Promise.resolve(raizDir))
                .then(function (d) { return d.getFileHandle(nome, { create: true }); })
                .then(function (fh) { return fh.createWritable(); })
                .then(function (w) { return w.write(a.dados).then(function () { return w.close(); }); })
                .then(function () { feitos++; msg.textContent = 'Salvando ' + feitos + ' de ' + lista.length + '…'; });
            });
          }, Promise.resolve()).then(function () { msg.innerHTML = '✔ Pasta <b>' + esc(nomeRaiz) + '</b> salva em <b>' + esc(destino.name) + '</b> (' + lista.length + ' arquivos).'; });
        });
      });
    }).catch(function (e) { if (e && e.name === 'AbortError') { msg.textContent = ''; return; } msg.innerHTML = '<span class="erro">Não consegui salvar: ' + esc(e.message || e) + '</span>'; });
  }
  function usarNaAuditoria() {
    listaDaPasta().then(function (lista) {
      est.pastaNome = nomePastaMes();
      usarArquivos(lista.map(function (a) { return { caminho: a.caminho, obter: function () { return Promise.resolve(a.dados instanceof Blob ? a.dados : new Blob([a.dados])); } }; }));
      if ($('#ax1-mes').value) { est.dataPasta = $('#ax1-mes').value; $('#ax-data-xml').value = $('#ax1-mes').value; podeGerar(); }
      $('#ax1-msg').textContent = '✔ Pasta enviada para a Parte 2.';
      var alvo = $('#ax-pasta'); if (alvo && alvo.scrollIntoView) alvo.scrollIntoView({ behavior: 'smooth', block: 'center' });
    });
  }

  window.AuditoriaXMLTela = {
    abrir: function () { if (!est.montado) montar(); else preencherRegistros(); carregarLista(); } // a lista de planilhas geradas se atualiza toda vez que a aba abre
  };
})();
