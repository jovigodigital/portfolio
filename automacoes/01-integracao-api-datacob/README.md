# Integração API DataCob → posição diária da carteira

Robô em Python que lê pela API do **DataCob** (sistema de cobrança da PH3A) todos os contratos de uma carteira de
crédito consignado e entrega todo dia, sem ninguém mexer, o **dashboard**, o **Excel** e o **e-mail executivo** com a posição.

> Todos os prints usam o **modo demonstração** (`1_demonstracao.bat`), que troca a API real por uma API simulada
> com contratos fictícios.

## O problema

A posição da carteira (saldo, inadimplência, aging, PDD por fundo e por convênio) era montada à mão: exportação no
sistema de cobrança, cruzamento no Excel e envio por e-mail. Isso tomava horas, dava margem a erro e não deixava
histórico para comparar com o dia anterior ou com a semana passada.

## A solução

```
base de CPFs (xlsx/csv) ──► API DataCob ──► banco local SQLite ──► foto diária ──► dashboard HTML
                             (login, token,      (contratos,          (aging, PDD,     Excel da posição
                              paginação,          parcelas,            variações)      e-mail executivo
                              retentativas)       recibos)
```

- **Integração com a API:** autenticação com renovação automática do token (válido por 20 min), paginação de
  500 registros pelo cabeçalho `continue`, retentativas com espera progressiva, várias consultas ao mesmo tempo com
  pausa configurável para respeitar o limite da API.
- **Rotina diária:** só reconsulta o que mudou, ou seja, contratos com recibo desde a última execução, CPFs novos na
  base e consultas que falharam antes.
  **Rotina semanal:** varre a carteira inteira para garantir que nada ficou de fora.
- **Retomada:** uma carga interrompida continua de onde parou e pula o que já foi consultado com sucesso nas últimas N horas.
- **Regras de negócio configuráveis** no `config.ini`: status de parcela que entram no saldo, faixas e % de **PDD**
  (padrão da Res. CMN 2.682, níveis A a H) e campo de convênio.
- **Classificação das baixas** (`tipos_baixa.py`): os recibos são separados por motivo (quitação, repasse de
  convênio, refinanciamento, venda de carteira etc.).
- **Controles de qualidade:** alertas quando um CPF não retorna contrato, quando o número de contratos cai mais de
  10% de um dia para o outro ou quando os números divergem de valores de controle. Se a execução falha, nenhuma
  posição é enviada e vai um e-mail de falha no lugar.
- **Saídas:**
  - **Dashboard HTML**, um arquivo único que abre no navegador, com filtros por fundo e convênio e comparação com o
    dia anterior, 7 dias ou 30 dias;
  - **Excel** com 13 abas (visão geral, aging e PDD, por fundo, por convênio, evolução, contratos, parcelas, recebimentos, alertas);
  - **E-mail executivo** no Outlook, com resumo automático, gráfico embutido e o Excel anexado. Pode ser enviado
    direto ou ficar como rascunho para revisão.

## Telas (dados fictícios)

| Visão geral | Por fundo |
|---|---|
| ![Visão geral](imagens/dash_geral.png) | ![Por fundo](imagens/dash_fundo.png) |

![Evolução](imagens/dash_evolucao.png)

## Como rodar a demonstração

```bash
pip install openpyxl matplotlib
python sincronizar.py demo          # gera saida_demo/dashboard_atual.html e o Excel
```

No Windows, basta clicar duas vezes em `1_demonstracao.bat`. Para usar com a API real, copie `config_exemplo.ini`
para `config.ini` e siga o [LEIAME.md](LEIAME.md). A senha deve ficar na variável de ambiente `DATACOB_SENHA`.

## Arquivos

| Arquivo | Função |
|---|---|
| `sincronizar.py` | rotina principal (modos `inicial`, `diario`, `semanal`, `recibos`, `relatorio`, `controle`, `demo`) |
| `datacob_api.py` | cliente da API: login, token, retentativas, paginação |
| `banco.py` | banco SQLite, foto diária, aging e PDD |
| `relatorios.py` | dashboard, Excel e e-mail |
| `tipos_baixa.py` | classificação dos recibos por tipo de baixa |
| `demo.py` | API simulada com dados fictícios |
| `dashboard_modelo.html` | modelo visual do dashboard |
| `*.bat` | atalhos para Windows: demonstração, carga inicial, diário, semanal, agendamento |

Os horários de execução, o encadeamento e o histórico ficam com a [Central de Robôs](../central-de-robos).
