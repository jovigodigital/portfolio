# Consolidador de extratos bancários (Arbi, BB e C6)

Robô em Python que junta numa **planilha única** os extratos de três bancos, em formatos diferentes, sem duplicar
lançamentos e identificando quem pagou ou recebeu cada valor.

![Planilha consolidada (dados fictícios)](imagens/planilha_consolidada.png)

## O problema

A conciliação precisava olhar ao mesmo tempo:

- o CSV de fechamento diário do **Banco Arbi**, que chega por e-mail;
- o extrato `.xlsx` do **Banco do Brasil**, com colunas próprias e linhas de saldo misturadas;
- o extrato `.xlsx` do **C6 Bank**, com agência e conta escritas no cabeçalho.

Juntar isso à mão todo dia era lento. Arquivos baixados duas vezes geravam lançamentos repetidos, e era difícil
saber de quem era cada crédito.

## A solução

1. **Coleta:** lê no Outlook do computador só os e-mails do Arbi (filtrados por assunto e domínio do remetente) e
   salva os anexos CSV. Também aproveita os arquivos baixados à mão na pasta Downloads.
2. **Leitura de cada banco:** um leitor para cada formato reconhece o cabeçalho sozinho, trata vírgula decimal,
   datas dd/mm/aaaa, crédito/débito e linhas que são só saldo.
3. **Sem duplicidade:** um lançamento só entra se a chave dele (banco, conta, data, D/C, valor, documento,
   descrição) ainda não existir na base. Repetições legítimas dentro do mesmo arquivo são respeitadas.
4. **Conferência de saldo do BB:** saldo anterior + movimentos = saldo final. Se não fechar, o robô avisa.
5. **Contraparte:** extrai CPF/CNPJ do texto do lançamento, valida o dígito verificador e consulta os **CNPJs
   novos** numa API pública da Receita (razão social, nome fantasia, município). O resultado fica num cadastro local.
6. **Saída:** planilha nova com o extrato consolidado, abas separadas por empresa, CNPJs, recebimentos por mês,
   resumo mensal e o registro dos arquivos processados. A versão anterior vai para `Legado/` e os arquivos lidos
   vão para `Processados/`.

## Como rodar com dados fictícios

```bash
pip install openpyxl
cd exemplo
python gerar_exemplo.py                          # cria ./demo com extratos inventados dos 3 bancos
python ../_Rotina/consolidar_arbi.py demo executar
```

Estrutura de pastas esperada:

```
Extratos/
├── Entrada Arbi/   Entrada BB/   Entrada C6/     ← arquivos novos
├── Extratos_Consolidados_*.xlsx                   ← base mais recente
├── Legado/
└── _Rotina/        consolidar_arbi.py · robo_extratos.py · config.ini · cadastro_cnpjs.json
```

| Arquivo | Função |
|---|---|
| `_Rotina/consolidar_arbi.py` | leitura dos 3 bancos, eliminação de duplicados e geração da planilha |
| `_Rotina/robo_extratos.py` | robô completo: Outlook → Downloads → consolidação → consulta de CNPJ → resumo em HTML |
| `_Rotina/config_exemplo.ini` | opções (copie para `config.ini`) |
| `exemplo/gerar_exemplo.py` | gera os extratos fictícios para teste |

Roda sozinho ou pela [Central de Robôs](../central-de-robos).
