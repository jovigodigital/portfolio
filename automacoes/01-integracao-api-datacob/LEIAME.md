# Atualização automática da carteira DataCob

O robô consulta a sua base de CPFs/contratos pela API, atualiza um banco local e gera três saídas por execução:
o **dashboard** (`saida/dashboard_atual.html`), o **Excel da posição** e o **e-mail** com a posição.
Ele não depende de uma lista de CPFs ou contratos.

## Passo a passo

1. **Veja a demonstração**: clique duas vezes em `1_demonstracao.bat`. Ela usa dados fictícios e não faz login.
   O dashboard abre sozinho. A prévia do e-mail fica em `saida_demo\<data>\email_previa.html`.
2. **Configure**: copie `config_exemplo.ini` para `config.ini` e preencha:
   - `login`, `senha`, `empresa` e `apikey` fornecidos pelo DataCob;
   - `lista_contratos` com o caminho da sua base de contratos (ex.: o arquivo de estoque) - **obrigatório**;
   - a seção `[regras]`, depois de confirmar o significado dos status das parcelas.

   De preferência, guarde a senha na variável de ambiente `DATACOB_SENHA`, e não no arquivo.
3. **Carga inicial**: rode `2_carga_inicial.bat` uma vez. Pode demorar, porque consulta cada CPF/contrato da base
   (cerca de 0,2 s por consulta).
4. **Teste o diário**: rode `3_atualizacao_diaria.bat` e confira as saídas.
5. **Ligue o e-mail**: em `config.ini`, preencha a seção `[email]` e troque `enviar = nao` por `enviar = sim`.
6. **Agende**: rode `5_agendar_no_windows.bat`. Ele cria uma tarefa diária de segunda a sábado e
   uma semanal no domingo, as duas às 07:10.

## O que foi confirmado na API

- O login usa usuário, senha e o código da empresa no campo ApiKey. O token vale 20 minutos,
  e o robô renova sozinho.
- Cada usuário enxerga os grupos e clientes liberados para ele; o robô lista e percorre todos.
- O limite é de **500 registros por chamada**. A paginação usa o token do cabeçalho `continue`, já implementada.
- APIs usadas: login, grupos, clientes por grupo, obter-contrato (por CPF ou contrato) e recibos emitidos.

## Como ele garante que nada fica de fora

- **Universo**: a base de CPFs/contratos apontada no `config.ini`, reimportada sempre que o arquivo muda.
  Por CPF, entram todos os contratos da pessoa. Contratos que aparecem nos recibos também entram.
- **Diário**: consulta os contratos com pagamento desde a última execução (2 dias de sobreposição), os
  CPFs/contratos novos da base e os que falharam antes.
- **Semanal**: reconsulta todos os CPFs da base e todos os contratos em aberto.
- **Alertas** no e-mail e no dashboard aparecem quando:
  - algum contrato não foi consultado;
  - a quantidade de contratos cai mais de 10% de um dia para o outro;
  - os números divergem dos valores de controle.

  Para usar os valores de controle, monte uma planilha com as colunas `idGrupo`, `qtdContratos` e
  `saldo` e rode `python sincronizar.py controle arquivo.xlsx`.
- Se a execução **falhar**, nenhuma posição é enviada. Um e-mail de falha vai para os responsáveis
  (se o e-mail estiver ligado), e o detalhe fica na pasta `logs`.

## O que sai em cada execução

**Dashboard** (`saida/dashboard_atual.html`), com filtros de fundo e de convênio:
- **Visão geral**: contratos (total, em aberto, liquidados, devolvidos), saldo, inadimplência, over 30 e over 90,
  PDD, contratos em atraso, liquidados e recebido. Cada indicador mostra a variação contra o dia anterior, 7 dias
  ou 30 dias. Também tem o aging com nível de risco e PDD, a situação dos contratos e os recebimentos.
- **Por fundo** e **Por convênio**: os mesmos indicadores em tabela, mais o aging de cada linha. Clique numa linha
  para filtrar.
- **Evolução**: inadimplência, over 30 e over 90, saldo e PDD, contratos em aberto, liquidados por dia, e uma
  tabela semanal com variações.
- **Definições**: como cada indicador é calculado.

**Excel**: Visão geral (hoje x dia anterior x 7 dias x 30 dias), Aging e PDD, Por fundo, Por convênio,
Aging por fundo, Aging por convênio, Evolução diária, Evolução por fundo, Contratos (com situação, faixa, risco
e PDD), Parcelas em aberto, Recebimentos, Alertas e Definições.

**E-mail executivo**: cabeçalho com status (com ou sem alertas), um parágrafo-resumo gerado automaticamente,
cartões com os indicadores principais e a variação, o gráfico de evolução da inadimplência (imagem embutida, que
funciona no Outlook), o aging com barras, a tabela por fundo e os convênios em destaque. Vão anexados o Excel e,
opcionalmente, o painel em HTML.
- **Envio**: `metodo = outlook` usa o Outlook instalado no computador, sem senha no config. Com
  `outlook_so_rascunho = sim`, o e-mail fica nos rascunhos para você revisar antes de enviar.
  `metodo = smtp` usa um servidor SMTP.

**Tipos de e-mail**:
- **Diário** (`3_atualizacao_diaria.bat`): "Posição da carteira", comparando com o dia anterior.
- **Semanal** (`4_atualizacao_semanal.bat`): "Resumo semanal da carteira", comparando com 7 dias atrás, com os
  destaques de piora e melhora por fundo e por convênio.

A **evolução** é montada a partir das fotos diárias, então começa a ter histórico na primeira execução desta
versão e vai crescendo a cada dia.

## PDD

A PDD é calculada pelo saldo total do contrato vezes o % da faixa de atraso. A faixa é dada pela parcela em
aberto mais atrasada do contrato. O padrão segue os níveis de risco da Res. CMN 2.682: em dia e 1-14 dias = A 0,5%;
15-30 = B 1%; 31-60 = C 3%; 61-90 = D 10%; 91-120 = E 30%; 121-150 = F 50%; 151-180 = G 70%; acima de 180 = H 100%.
**Ajuste a seção `[pdd]` do `config.ini` conforme o regulamento e a política de PDD de cada fundo.**

## Arquivos

| Arquivo | Para quê |
|---|---|
| `sincronizar.py` | rotina principal (modos: inicial, diario, semanal, relatorio, controle, demo) |
| `datacob_api.py` | conexão com a API, retentativas e paginação por período |
| `banco.py` | banco local `carteira.db` (SQLite) e cálculo da foto diária e do aging |
| `relatorios.py` | dashboard, Excel e e-mail |
| `dashboard_modelo.html` | modelo visual do dashboard |
| `demo.py` | API simulada para demonstração |
