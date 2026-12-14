# -*- coding: utf-8 -*-
"""Mostra o resultado das últimas execuções do robô e os erros registrados."""

import configparser
import os
import sqlite3

PASTA = os.path.dirname(os.path.abspath(__file__))


def main():
    cfg = configparser.ConfigParser()
    cfg.read(os.path.join(PASTA, "config.ini"), encoding="utf-8")
    nome = cfg.get("geral", "banco", fallback="carteira.db")
    caminho = os.path.join(PASTA, nome)
    if not os.path.exists(caminho):
        print(f"Banco {nome} ainda não existe: rode a carga inicial primeiro.")
        return
    con = sqlite3.connect(caminho)
    con.row_factory = sqlite3.Row

    print("=" * 96)
    print(" ÚLTIMAS EXECUÇÕES")
    print("=" * 96)
    print(f"{'Nº':>4}  {'Modo':<9} {'Início':<20} {'Fim':<20} {'Status':<8} {'Atualiz.':>8} {'Erros':>6}  Mensagem")
    print("-" * 96)
    execs = con.execute("SELECT * FROM execucoes ORDER BY id DESC LIMIT 10").fetchall()
    for e in execs:
        status = {"ok": "OK", "falhou": "FALHOU", "rodando": "PARADA?", "interrompida": "INTERROMP."}.get(e["status"], e["status"])
        print(f"{e['id']:>4}  {e['modo'] or '':<9} {(e['inicio'] or '').replace('T', ' '):<20} "
              f"{(e['fim'] or '').replace('T', ' '):<20} {status:<8} {e['contratos_atualizados'] or 0:>8} "
              f"{e['erros'] or 0:>6}  {(e['mensagem'] or '')[:60]}")
    if not execs:
        print("Nenhuma execução registrada.")

    ult = execs[0] if execs else None
    if ult:
        print()
        if ult["status"] == "ok" and not ult["erros"]:
            print(f">>> Última execução ({ult['modo']}) concluída SEM erros.")
        elif ult["status"] == "ok":
            print(f">>> Última execução ({ult['modo']}) concluída, mas com {ult['erros']} erro(s) de consulta - veja abaixo.")
        elif ult["status"] == "interrompida":
            print(">>> Última execução foi INTERROMPIDA (Ctrl+C). O que já foi consultado está salvo; "
                  "rode o mesmo .bat de novo para continuar.")
        elif ult["status"] == "rodando":
            print(">>> Última execução não terminou (ainda rodando, ou a janela foi fechada no meio).")
        else:
            print(f">>> Última execução FALHOU: {ult['mensagem']}")

        erros = con.execute("SELECT * FROM erros WHERE id_execucao=? ORDER BY quando LIMIT 30", (ult["id"],)).fetchall()
        if erros:
            print()
            print("Erros da última execução (até 30):")
            for r in erros:
                print(f"  - {r['quando'].replace('T', ' ')}  {r['contexto']}: {r['mensagem'][:150]}")

    pend_c = con.execute("SELECT COUNT(*) FROM contratos WHERE ultima_consulta IS NULL OR ultimo_erro IS NOT NULL").fetchone()[0]
    pend_d = con.execute("SELECT COUNT(*) FROM documentos WHERE ultimo_erro IS NOT NULL").fetchone()[0]
    print()
    print(f"Contratos sem consulta válida: {pend_c}   |   CPFs/CNPJs sem contrato ou com erro: {pend_d}")
    print("(lista completa na aba Alertas do Excel; detalhes linha a linha na pasta logs)")


if __name__ == "__main__":
    main()
