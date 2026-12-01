# Faturas e Contratos · código da página

Página **Faturas e Contratos** da [Plataforma](https://danielamotaxp-code.github.io/central-atendimento/#faturas). Ela abre dentro do portal, com o login, as permissões e as cores de lá.

| | |
|---|---|
| Endereço | [https://danielamotaxp-code.github.io/central-atendimento/#faturas](https://danielamotaxp-code.github.io/central-atendimento/#faturas) (o endereço antigo deste repositório redireciona para lá) |
| Página | `app.html` (código público, sem dados de clientes) |
| Dados | repositório privado `faturas-contratos-acessos` |
| Ligação com o portal | `<script src="/central-atendimento/kit/modulo.js" data-modulo="faturas">` no início do `app.html` |
| Cores | `embutido.css` (WeGen verde, SmartBen azul, WattWise rosa) |

<!-- detalhes -->
## Detalhes da versão anterior

Plataforma interna da WattWise para conferir, toda semana, quais clientes estão sem fatura gerada.

Site: https://danielamotaxp-code.github.io/faturas-contratos/

Ela funciona sozinha. A colaboradora **cola o link da planilha do Google** (ou envia o arquivo .xlsx), e a plataforma confere e gera a planilha nova na hora, dentro do próprio navegador. A planilha enviada, guardada como uma cópia daquele momento, e a gerada ficam salvas para consultas e downloads futuros.

### Envio pelo link do Google

- A planilha precisa estar em **Compartilhar → Acesso geral → Qualquer pessoa com o link (Leitor)**.
- A leitura usa a API oficial do Google Sheets, com uma chave de API cadastrada em **Configurações**. A chave é gratuita, é feita uma única vez e fica restrita a este site e à Google Sheets API. Os passos estão na própria tela.
- A plataforma lê o nome da planilha (de onde tira o mês), todas as abas e os valores exatos.

### Atualizar a própria planilha do Google ("Entrar com Google")

Com o botão **Entrar com Google** (no topo), a plataforma usa a conta de quem entrou. Assim a planilha não precisa ficar aberta para qualquer pessoa, e a plataforma pode **atualizar a planilha no mesmo link**:

- **Faturas Pendentes:** pinta a aba *Semana N* da conferência. Azul para quem tem fatura do mês, branco para quem não tem. As cores alternadas antigas daquela aba são removidas, e as outras semanas não são tocadas.
- **Contratos sem Faturas:** cria (ou recria) a aba *Contratos sem Fatura – Semana N* na própria planilha, só com os clientes com contrato e sem fatura.
- Antes de alterar, a plataforma guarda uma **cópia em Excel** de como a planilha estava (*Baixar enviada*), além do Excel gerado.

A configuração é feita uma vez, em **Configurações → ID do cliente**: um cliente OAuth do tipo *Aplicativo da Web* no projeto *WattWise Plataforma*, com a origem `https://danielamotaxp-code.github.io`.

| Aba | O que recebe | O que gera |
|---|---|---|
| **Faturas Pendentes** | Arquivo da planilha mensal de faturas (ex.: *Clientes Não Faturados – OUT 2026.xlsx*), com abas *Semana 1*, *Semana 2*… | **Faturas Pendentes – Outubro 2026 – Semana N.xlsx**, com todas as semanas. Instalações com fatura do mês ficam com todas as linhas em **azul** e as que ainda não têm ficam em **branco**. Inclui as abas *Resumo* e *Pendentes – Semana N*. |
| **Contratos sem Faturas** | Arquivo com as abas *Contratos – Semana N* e *Faturas – Semana N* (gateway) | **Contratos sem Faturas – Outubro 2026 – Semana N.xlsx**, só com os contratos vinculados que não têm fatura. Tem uma aba por semana e a aba *Resumo*. |
| **Progresso** | Histórico de todas as conferências | Números por semana e por mês (sem fatura, resolvidos, novos, que continuam e cobertura) e a lista de clientes recorrentes sem fatura, que pode ser baixada. |
| **Auditoria XML** | Planilha de Contratos Pendentes do mês (link ou Excel) + pasta do mês com os XMLs da CEMIG (uma pasta por gerador: zip com o Relatório GD + XMLs das faturas de cada dia) | **Auditoria XML - Contratos Pendentes MÊS AAAA.xlsx** com as abas *Resumo XML*, *Legenda* e *Faturas não geradas* (classificação por cor, justificativa, recebimento no mês de referência e no seguinte, histórico por período de uso, pasta e arquivo de cada XML, dados das faturas). Fica salvo na lista do mês e pode virar planilha no Google. |

## Regras

- **O mês vem do nome do arquivo.** O nome precisa ter o mês e o ano, por exemplo *OUT 2026*.
- **O cliente é identificado pela instalação** (*Instalação* / *Número instalação*).
- **Faturas Pendentes usa só os últimos 3 meses**: o mês da planilha e os dois anteriores (ex.: OUT 2026 → agosto, setembro e outubro). As linhas de outros meses, ou sem mês, ficam fora da planilha gerada, e a aba *Resumo* mostra quantas saíram. No Google, só as linhas desses 3 meses são pintadas.
- **Contratos sem Faturas compara só com as faturas do mês da planilha**: o gateway pode trazer vários meses, e só valem as faturas do mês. Se a aba de contratos não tiver contratos (por exemplo, linhas que repetem o cabeçalho, ou colunas de fatura no lugar das de contrato), a plataforma avisa e não gera nada.
- **Fatura com status *Cancelado* conta como fatura gerada.**
- **A semana é definida pela data do envio**: dias 1–7 = Semana 1, 8–14 = Semana 2, 15–21 = Semana 3, 22 em diante = Semana 4. Também dá para escolher a semana no campo *Semana* ou no botão *+ Inserir planilha* da lista. O nome das abas da planilha enviada não importa: a plataforma usa a aba *Semana N* da semana escolhida, se existir, ou a mais recente.
- Cada envio gera uma **planilha nova e completa do mês**, com as semanas anteriores (copiadas das planilhas já geradas, com as cores delas) e a semana atual. As anteriores continuam guardadas na lista.
- **O cabeçalho fica fixo** ao rolar, em todas as abas do Excel gerado e nas abas do Google que a plataforma pinta ou cria.
- **CPF/CNPJ sempre completos.** Quando a planilha original guarda o documento como número e perde os zeros do começo, a plataforma recoloca esses zeros e confere os dígitos verificadores. Instalação e unidade consumidora são gravadas como texto, sem notação científica.
- A lista de planilhas é organizada por **mês → Semana 1 a 4 (ou mais)**. Cada semana tem o botão **+ Inserir planilha**, e cada planilha tem o botão **Excluir**, que pede confirmação. Ao excluir um envio, o progresso daquela semana volta para o envio anterior, se houver um.
- No Google Planilhas, baixe o arquivo em **Arquivo → Fazer download → Microsoft Excel (.xlsx)**, para que todas as abas venham juntas.

### Auditoria XML

**Parte 1 – Montar a pasta do mês.** A pessoa baixa no CEMIG Atende (acesso da cooperativa → instalação do gerador no topo → Mini / Micro Geração Distribuída → Consulta Saldo GD) o arquivo de cada gerador e coloca aqui, sem descompactar nem renomear, junto com a lista de geradores (planilha com *Número instalação* e *Gerador*, salva em `dados/auditoria-xml/geradores.json` para as próximas vezes). A plataforma reconhece o gerador pela instalação escrita no Relatório GD, mostra quem falta baixar e monta a pasta *Auditoria XML - MÊS ANO / instalação - nome / relatório / (zip + XMLs do dia)*: salva direto no computador (Chrome/Edge), baixa em zip ou envia para a Parte 2. Lógica em `assets/auditoria-xml-pasta.js`.

**Parte 2 – Auditoria:**

- **Para que serve:** conferir se os contratos *sem fatura* do mês receberam injeção de energia nos XMLs da CEMIG.
- **Mês:** vale sempre o **período de uso** do Relatório GD: o mês de referência e o seguinte (ex.: OUT/2026 → usos 2026/10 e 2026/11). O mês é lido do nome da planilha ou da pasta, e dá para trocar.
- **Linhas auditadas:** as que têm "Contrato sem faturas" na coluna *Mês de referência* (dá para desmarcar e auditar todas). A busca é pela *Instalação*; sem instalação, pela *UC*. Procura em todos os geradores da pasta.
- **Pasta:** escolhida no Chrome/Edge; os XMLs são lidos no navegador e não são enviados para lugar nenhum. A plataforma lê o zip do Relatório GD (XML grande) e os XMLs `_AAAAMMDD.xml` (XMLs pequenos) de cada gerador.
- **Classificação:** 1 verde (teve no mês e no seguinte) · 2 azul (não teve no mês, teve no seguinte) · 3 amarelo (não teve nos dois, mas aparece no rateio em outros meses — entrou depois, teve antes e parou, recebimento zero ou teve no mês e não no seguinte) · 4 vermelho (não aparece em nenhum mês).
- **Guardado em** `faturas-contratos-acessos/dados/auditoria-xml/` (`indice.json` + o Excel de cada auditoria, por mês). **Criar planilha no Google** envia o Excel para o Drive de quem está conectado (a planilha fica só com essa pessoa).
- Arquivos: `assets/auditoria-xml.js` (regras e Excel) e `assets/auditoria-xml-tela.js` (tela).

## Onde fica cada coisa

| Repositório | Visibilidade | Conteúdo |
|---|---|---|
| `faturas-contratos` | público | O site (`index.html`, `assets/`) e o `assets/cofre.json`, que tem só o token **criptografado**. Não guarda nenhum dado de cliente. |
| `faturas-contratos-acessos` | **privado** | Os dados, na pasta `dados/`: planilhas enviadas e geradas (`dados/arquivos/AAAA-MM/`), lista de planilhas (`indice.json`), histórico do progresso (`historico.json`) e cadastro dos clientes pendentes (`clientes.json`). |

### Arquivos do site

- `assets/regras.js`: regras de conferência (cores, cruzamento, progresso).
- `assets/planilhas.js`: lê o arquivo enviado e gera o .xlsx com as cores.
- `assets/armazenamento.js`: grava e lê os arquivos no repositório privado e cuida do cofre de acesso.
- `assets/app.js`: as telas.
- `assets/vendor/`: biblioteca de planilhas [xlsx-js-style](https://github.com/gitbrent/xlsx-js-style), licença Apache 2.0, e [JSZip](https://stuk.github.io/jszip/) (leitura do zip na Auditoria XML), licença MIT.

## Acesso

O login tem as usuárias **Daniela**, **Paula** e **Ytala**, com uma senha da equipe.

A senha abre o cofre (AES-256-GCM, com chave derivada por PBKDF2 em 600 mil iterações). Dentro dele está o token do GitHub que lê e grava no repositório privado.

### Configuração inicial ou troca de senha

1. No GitHub, acesse **Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token**.
   - Em *Repository access*, escolha **Only select repositories** e marque `faturas-contratos` e `faturas-contratos-acessos`.
   - Em *Permissions → Repository permissions → Contents*, escolha **Read and write**.
   - Escolha a validade mais longa disponível.
2. Abra o site com **#configurar** no final do endereço (https://danielamotaxp-code.github.io/faturas-contratos/#configurar). Essa tela não aparece em nenhum botão. Cole o token; a senha da equipe já vem preenchida com **102030**.
3. A plataforma confere o token, criptografa e publica o cofre. Em cerca de 1 minuto, as demais usuárias já conseguem entrar.

Quando o token vencer, repita esses passos. Os dados já guardados não são perdidos.
