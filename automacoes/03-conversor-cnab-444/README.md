# Conversor CNAB 444 → Excel

Ferramenta web, um único arquivo HTML, que transforma a **remessa CNAB 444 de cessão de recebíveis** (layout
posicional usado na cessão para FIDCs) numa planilha Excel pronta para conferência. Tudo roda no navegador: o
arquivo não sai do computador.

![Conversor CNAB 444 com uma remessa fictícia](imagens/conversor.png)

## O problema

Na cessão de carteira para fundos, a remessa chega como um `.txt` de linhas com 444 posições fixas. Para conferir
quantidade de títulos, valor de face, valor presente e deságio contra o Termo de Cessão, era preciso cortar as
colunas à mão.

## A solução

- **Leitura posicional** de header, detalhe (tipo 1) e trailer, com 42 campos do detalhe mapeados (início, fim e
  formato de cada um). Valores divididos por 100, taxa por 10⁷, datas DDMMAA convertidas e codificação Windows-1252.
- **5 validações automáticas:** todas as linhas com 444 posições, header válido, trailer presente, trailer igual a
  títulos + 2, sequencial contínuo.
- **Planilha com 5 abas:**
  - **Resumo** com **fórmulas vivas** (CONT.VALORES, SOMA e conferência do trailer), para a conferência continuar
    válida dentro do Excel;
  - **Detalhe** com autofiltro e formatos de data e moeda;
  - **Header**, **Trailer** e **Layout**, que documenta o mapa de posições usado.

## Como testar

1. Abra o `index.html` no navegador.
2. Arraste o arquivo `exemplo/remessa_exemplo.txt`, uma remessa **fictícia** com 40 títulos, gerada por
   `exemplo/gerar_remessa_exemplo.py`.
3. Clique em **Baixar Excel**.

**Tecnologias:** HTML, CSS e JavaScript puros, com [SheetJS](https://sheetjs.com/) para gerar o `.xlsx`.
