# Portfólio · Jonas Godinho

Backoffice financeiro, conciliação e automação de processos. São cerca de 6 anos em operações de crédito
(cessão, FIDCs, consignado), hoje na liderança de uma área de Conciliação.

Este repositório reúne duas frentes:

1. **Automações e integrações em Python** que eu uso no dia a dia da operação: código completo, com os dados reais
   trocados por dados fictícios.
2. **Projetos web da [Jovigo Soluções Digitais](https://jovigo-site.jovigo.workers.dev)**, minha empresa de sites,
   catálogos e dashboards: vitrine com prints, decisões técnicas e links. O código-fonte desses projetos é privado.

---

## Automações e integrações

| Projeto | O que resolve | Tecnologias |
|---|---|---|
| [**Integração API DataCob → posição da carteira**](automacoes/01-integracao-api-datacob) | Consulta todos os contratos da carteira pela API do sistema de cobrança, guarda um histórico diário e gera dashboard, Excel e e-mail executivo com inadimplência, aging e PDD (Res. CMN 2.682) | Python, API REST (token, paginação, retentativas, concorrência), SQLite, openpyxl, matplotlib, HTML/JS, Outlook (COM) |
| [**Consolidador de extratos bancários**](automacoes/02-consolidador-extratos-bancarios) | Junta extratos do Banco Arbi (CSV recebido por e-mail), BB e C6 numa base única, sem duplicar lançamentos, confere o saldo, identifica CPF/CNPJ da contraparte e consulta a Receita para os CNPJs novos | Python, openpyxl, Outlook (COM), API pública de CNPJ |
| [**Conversor CNAB 444 → Excel**](automacoes/03-conversor-cnab-444) | Lê a remessa de cessão (layout posicional de 444 colunas), valida header, trailer e sequencial e gera uma planilha com resumo, detalhe e fórmulas de conferência | HTML/JavaScript (100% no navegador), SheetJS |
| [**Central de Robôs**](automacoes/central-de-robos) | Painel local para agendar, encadear, executar, parar e acompanhar os robôs acima, com histórico e logs | Python (biblioteca padrão: http.server, threading, sqlite3), HTML/JS |

<p align="center"><img src="automacoes/01-integracao-api-datacob/imagens/dash_geral.png" width="85%" alt="Dashboard da carteira gerado pela integração com o DataCob (dados fictícios)"></p>

## Projetos web (Jovigo)

| Projeto | Tipo | No ar |
|---|---|---|
| [**KONAX Detail**](projetos-web/konax-detail) | Site institucional de estética automotiva | [konax-site.jovigo.workers.dev](https://konax-site.jovigo.workers.dev) |
| [**Candy's Maíra**](projetos-web/candys-maira) | Catálogo digital com carrinho, pedido pelo WhatsApp e painel de gestão com usuários e permissões | — |
| [**Jovigo Soluções Digitais**](projetos-web/jovigo) | Site institucional da própria empresa | [jovigo-site.jovigo.workers.dev](https://jovigo-site.jovigo.workers.dev) |

<p align="center">
<img src="projetos-web/konax-detail/imagens/konax_desktop.png" width="48%" alt="Site KONAX Detail">
<img src="projetos-web/candys-maira/imagens/candys_admin.png" width="48%" alt="Painel do catálogo Candy's Maíra">
</p>

---

### Sobre os dados

Nenhum dado real de cliente, contrato, fundo ou empresa está neste repositório. Os nomes de fundos, CPFs, CNPJs,
valores e arquivos de exemplo foram **gerados por scripts de demonstração** que estão em cada pasta. Credenciais
ficam sempre fora do código, em `config.ini` (não versionado) ou em variáveis de ambiente.

### Contato

- Instagram da Jovigo: [@jovigo.digital](https://www.instagram.com/jovigo.digital/)
- Site: [jovigo-site.jovigo.workers.dev](https://jovigo-site.jovigo.workers.dev)

© Jonas Godinho. Código publicado para consulta e avaliação. Todos os direitos reservados.
