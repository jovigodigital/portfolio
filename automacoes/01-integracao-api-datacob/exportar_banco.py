# -*- coding: utf-8 -*-
"""Exporta todas as tabelas do banco local (carteira.db) para um Excel, uma aba por tabela.
Uso: python exportar_banco.py            -> exporta tudo
     python exportar_banco.py "SELECT ..." -> exporta o resultado de uma consulta SQL
"""

import configparser
import os
import sqlite3
import sys
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PASTA = os.path.dirname(os.path.abspath(__file__))
LIMITE_EXCEL = 1_048_000

DESCRICAO = {
    "contratos": "Universo de contratos: fundo (cliente), convênio, CPF, fase, situação, última consulta e erro",
    "parcelas": "Parcelas de cada contrato: vencimento, valor original, saldo, status (P/D/I)",
    "documentos": "CPFs/CNPJs da base: quando foram consultados, quantos contratos, erro",
    "recebimentos": "Recibos lidos da API: data de pagamento, valor, contratos",
    "foto_carteira": "Posição diária por fundo x convênio x faixa de atraso: contratos, saldo, vencido, PDD (base do dashboard)",
    "foto_situacao": "Situação diária por fundo x convênio: total, em aberto, liquidados, devolvidos, liquidados no dia",
    "foto_diaria": "(versão anterior da foto diária - não é mais usada)",
    "campos_auxiliares": "Nomes de campos encontrados nos dados auxiliares dos contratos",
    "grupos": "Grupos do DataCob",
    "clientes": "Clientes (credores) de cada grupo",
    "execucoes": "Histórico de execuções do robô: modo, status, erros",
    "erros": "Erros registrados em cada execução",
    "controle": "Valores de controle para conferência de completude",
    "parametros": "Controles internos do robô",
}


def aba(wb, nome, cur):
    ws = wb.create_sheet(nome[:31])
    cols = [c[0] for c in cur.description]
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    n = 0
    for linha in cur:
        if n >= LIMITE_EXCEL:
            ws.append(["(cortado: limite de linhas do Excel)"])
            break
        ws.append(list(linha))
        n += 1
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(max(len(c) + 4, 12), 40)
    ws.freeze_panes = "A2"
    if n:
        ws.auto_filter.ref = ws.dimensions
    return n


def main():
    cfg = configparser.ConfigParser()
    cfg.read(os.path.join(PASTA, "config.ini"), encoding="utf-8")
    caminho = os.path.join(PASTA, cfg.get("geral", "banco", fallback="carteira.db"))
    if not os.path.exists(caminho):
        sys.exit("Banco ainda não existe: rode a carga inicial primeiro.")
    con = sqlite3.connect(caminho)
    wb = Workbook()
    wb.remove(wb.active)
    os.makedirs(os.path.join(PASTA, "saida"), exist_ok=True)
    saida = os.path.join(PASTA, "saida", f"Banco_{datetime.now():%Y%m%d_%H%M}.xlsx")

    if len(sys.argv) > 1:
        sql = " ".join(sys.argv[1:])
        if not sql.strip().lower().startswith(("select", "with")):
            sys.exit("Só consultas de leitura (SELECT) são permitidas.")
        n = aba(wb, "Consulta", con.execute(sql))
        print(f"Consulta: {n} linha(s)")
    else:
        indice = wb.create_sheet("Indice")
        indice.append(["Aba", "Linhas", "O que tem"])
        for c in indice[1]:
            c.font = Font(bold=True)
        tabelas = [r[0] for r in con.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")]
        for t in tabelas:
            n = aba(wb, t, con.execute(f'SELECT * FROM "{t}"'))
            indice.append([t, n, DESCRICAO.get(t, "")])
            print(f"  {t}: {n} linha(s)")
        indice.column_dimensions["A"].width = 16
        indice.column_dimensions["C"].width = 90
    wb.save(saida)
    print(f"\nExcel gerado: {saida}")
    os.startfile(saida) if hasattr(os, "startfile") else None


if __name__ == "__main__":
    main()
