# -*- coding: utf-8 -*-
"""Saídas gerenciais: dashboard HTML, Excel e e-mail (diário e resumo semanal).

Todas as visões (geral, por fundo, por convênio) usam a MESMA função de indicadores,
então os números sempre batem entre si (geral = soma dos fundos = soma dos convênios)."""

import json
import os
import smtplib
from datetime import date, datetime, timedelta
from email.message import EmailMessage

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import banco
import sys as _sys
_sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # tipos_baixa.py fica nesta pasta
try:
    import tipos_baixa as TB
except ImportError:          # cópia do robô sem o arquivo: tudo fica "Sem classificação"
    TB = None

DIAS_HISTORICO = 180     # quantos dias de evolução vão para o dashboard e o Excel


# ============================================================ formatação
def brl(v):
    return ("R$ {:,.2f}".format(v or 0)).replace(",", "X").replace(".", ",").replace("X", ".")


def inteiro(n):
    return "{:,}".format(int(n or 0)).replace(",", ".")


def pct(v, casas=1):
    return ("{:.%df}%%" % casas).format((v or 0) * 100).replace(".", ",")


def pp(v, sinal=True):
    """Variação em pontos percentuais (ex.: +0,25 p.p.)."""
    if v is None:
        return "—"
    return ("{:+.2f}" if sinal else "{:.2f}").format(v * 100).replace(".", ",") + " p.p."


# ============================================================ indicadores
# (chave, nome, tipo, "subir é ruim?")  -> tipo: n = quantidade, r = R$, p = %
INDICADORES = [
    ("total", "Contratos na carteira", "n", None),
    ("em_aberto", "Contratos em aberto", "n", None),
    ("liquidados", "Contratos liquidados (acumulado)", "n", None),
    ("devolvidos", "Contratos devolvidos/encerrados", "n", None),
    ("liq_periodo", "Liquidados no período", "n", None),
    ("em_atraso", "Contratos em atraso (1+ dia)", "n", True),
    ("pct_contr_atraso", "% contratos em atraso", "p", True),
    ("saldo", "Saldo em aberto", "r", None),
    ("vencido", "Saldo vencido (parcelas vencidas)", "r", True),
    ("inad", "Inadimplência (saldo vencido / saldo)", "p", True),
    ("over30", "Over 30 (saldo de contratos com atraso > 30 dias)", "p", True),
    ("over60", "Over 60", "p", True),
    ("over90", "Over 90", "p", True),
    ("pdd", "PDD (R$)", "r", True),
    ("pct_pdd", "PDD / saldo", "p", True),
    ("recebido", "Recebido no período", "r", False),
]
NOMES = {k: n for k, n, _, _ in INDICADORES}

DEFINICOES = [
    ("Contratos na carteira", "Todos os contratos consultados no DataCob (em aberto + liquidados + devolvidos/encerrados)."),
    ("Contratos em aberto", "Contratos com saldo em aberto pelas regras do config.ini (sem parcelas 'D', sem contrato fechado)."),
    ("Liquidados", "Contratos sem saldo em aberto e sem parcela devolvida com saldo."),
    ("Devolvidos/encerrados", "Contratos sem saldo considerado, mas com parcela 'D' (Devolvido) com saldo, ou fechados no DataCob."),
    ("Liquidados no período", "Contratos que passaram de 'Em aberto' para 'Liquidado' entre as duas datas comparadas."),
    ("Faixa de atraso", "Pelo maior atraso entre as parcelas em aberto do contrato (visão por contrato)."),
    ("Inadimplência", "Saldo das parcelas vencidas (1+ dia) ÷ saldo em aberto total."),
    ("Over 30/60/90", "Saldo TOTAL dos contratos cuja parcela mais atrasada passou de 30/60/90 dias ÷ saldo em aberto."),
    ("PDD", "Saldo total do contrato × % da faixa de atraso (nível de risco A–H, régua da Res. CMN 2.682). "
            "Os percentuais ficam no config.ini, seção [pdd], e devem seguir o regulamento/política do fundo."),
    ("Recebido", "Soma dos recibos não cancelados (data de pagamento), atribuídos ao fundo/convênio do contrato."),
    ("Tipo de baixa", "Classificação do recibo pelo tipo de pagamento do DataCob, para recibos emitidos a partir de 15/10/2026: "
                      "B/P = Quitação/Antecipação/Cobrança; S = Repasse convênio; D = Refinanciamento; N = Venda de Carteira; "
                      "E = Baixa Operacional; T = Cancelamento 7 dias; C = Serasa. Emitidos antes: Sem classificação."),
]


def _soma_ind(cart, sit, receb, liq_periodo=0):
    """Calcula os indicadores a partir das linhas já filtradas."""
    s = {"total": 0, "em_aberto": 0, "liquidados": 0, "devolvidos": 0}
    for r in sit:
        s["total"] += r["total"]; s["em_aberto"] += r["em_aberto"]
        s["liquidados"] += r["liquidados"]; s["devolvidos"] += r["devolvidos"]
    saldo = sum(r["saldo"] for r in cart)
    venc = sum(r["saldo_vencido"] for r in cart)
    pdd = sum(r["pdd"] for r in cart)
    em_atraso = sum(r["qtd_contratos"] for r in cart if r["ordem_faixa"] > 0)
    over = lambda dias: sum(r["saldo"] for r in cart if banco.FAIXAS[r["ordem_faixa"]][0] > dias)
    div = lambda a, b: a / b if b else 0.0
    s.update({
        "liq_periodo": liq_periodo, "em_atraso": em_atraso, "pct_contr_atraso": div(em_atraso, s["em_aberto"]),
        "saldo": saldo, "vencido": venc, "inad": div(venc, saldo),
        "over30": div(over(30), saldo), "over60": div(over(60), saldo), "over90": div(over(90), saldo),
        "pdd": pdd, "pct_pdd": div(pdd, saldo), "recebido": sum(r["valor"] for r in receb),
    })
    return s


class Base:
    """Carrega as fotos do banco e responde indicadores por data e filtro."""

    def __init__(self, con):
        self.datas = [r[0] for r in con.execute("SELECT DISTINCT data FROM foto_situacao ORDER BY data")]
        self.hoje = self.datas[-1] if self.datas else date.today().isoformat()
        ini = (date.fromisoformat(self.hoje) - timedelta(days=DIAS_HISTORICO)).isoformat()
        self.cart = [dict(r) for r in con.execute("SELECT * FROM foto_carteira WHERE data >= ?", (ini,))]
        self.sit = [dict(r) for r in con.execute("SELECT * FROM foto_situacao WHERE data >= ?", (ini,))]
        self.receb = [dict(r) for r in con.execute(f"""
            SELECT r.data_pagamento data, COALESCE(c.cliente, 'Sem fundo') fundo,
                   COALESCE(c.convenio_base, c.convenio, '{banco.SEM_CONVENIO}') convenio,
                   {TB.sql_classe() if TB else "'sem_class'"} tipo_baixa,
                   SUM(r.valor_pago) valor, COUNT(*) qtd
            FROM recebimentos r
            LEFT JOIN contratos c ON c.id_grupo = r.id_grupo AND c.nr_contrato =
                 CASE WHEN instr(r.contratos, ',') > 0 THEN substr(r.contratos, 1, instr(r.contratos, ',') - 1)
                      ELSE r.contratos END
            WHERE r.cancelado = 0 AND r.data_pagamento >= ?
            GROUP BY 1, 2, 3, 4""", (ini,))]   # já agregado: dia x fundo x convênio x tipo de baixa
        self.fundos = sorted({r["fundo"] for r in self.sit})
        self.convenios = sorted({r["convenio"] for r in self.sit})
        # índices por data (evita varrer todo o histórico a cada indicador)
        self.cart_d, self.sit_d, self.receb_d = {}, {}, {}
        for r in self.cart:
            self.cart_d.setdefault(r["data"], []).append(r)
        for r in self.sit:
            self.sit_d.setdefault(r["data"], []).append(r)
        for r in self.receb:
            self.receb_d.setdefault(r["data"], []).append(r)

    def data_ref(self, dias_atras):
        """Foto mais próxima de 'hoje - dias' (a mais antiga disponível, se não houver)."""
        alvo = (date.fromisoformat(self.hoje) - timedelta(days=dias_atras)).isoformat()
        antes = [d for d in self.datas if d <= alvo]
        if antes:
            return antes[-1]
        return self.datas[0] if self.datas and self.datas[0] < self.hoje else None

    def ind(self, data, ini_periodo=None, fundo=None, convenio=None):
        """Indicadores na data. Liquidados/recebido: do 1º dia do mês até a data, ou, se
        ini_periodo for informado, de ini_periodo (exclusive) até a data."""
        if not data:
            return None
        ok = lambda r: (fundo is None or r["fundo"] == fundo) and (convenio is None or r["convenio"] == convenio)
        cart = [r for r in self.cart_d.get(data, []) if ok(r)]
        sit = [r for r in self.sit_d.get(data, []) if ok(r)]
        if ini_periodo:
            no_periodo = lambda dt: ini_periodo < dt <= data
        else:
            ini = data[:8] + "01"
            no_periodo = lambda dt: ini <= dt <= data
        liq = sum(r["liquidados_no_dia"] for dt, rs in self.sit_d.items() if no_periodo(dt) for r in rs if ok(r))
        receb = [r for dt, rs in self.receb_d.items() if no_periodo(dt) for r in rs if ok(r)]
        return _soma_ind(cart, sit, receb, liq)

    def aging(self, data, fundo=None, convenio=None):
        out = []
        for i, (a, b, nome, rating, chave) in enumerate(banco.FAIXAS):
            linhas = [r for r in self.cart_d.get(data, []) if r["ordem_faixa"] == i
                      and (fundo is None or r["fundo"] == fundo) and (convenio is None or r["convenio"] == convenio)]
            out.append({"Faixa": nome, "Nível de risco": rating, "% PDD": banco.PDD.get(chave, 0) / 100,
                        "Contratos": sum(r["qtd_contratos"] for r in linhas),
                        "Saldo": round(sum(r["saldo"] for r in linhas), 2),
                        "Saldo vencido": round(sum(r["saldo_vencido"] for r in linhas), 2),
                        "PDD": round(sum(r["pdd"] for r in linhas), 2)})
        tot = sum(x["Saldo"] for x in out)
        for x in out:
            x["% do saldo"] = x["Saldo"] / tot if tot else 0
        return out


def montar_dados(con, modo="diario"):
    B = Base(con)
    d = {"hoje": B.hoje, "modo": modo, "gerado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "base": B}
    d["ref"] = {"dia": B.data_ref(1), "sem": B.data_ref(7), "mes": B.data_ref(30)}
    # visão geral: hoje (mês corrente para liquidados/recebido) e comparações
    d["geral"] = {"hoje": B.ind(B.hoje)}
    for k, ref in d["ref"].items():
        d["geral"][k] = B.ind(ref) if ref else None
        # período entre a data de referência e hoje (liquidados e recebido "desde então")
        d["geral"][k + "_periodo"] = B.ind(B.hoje, ini_periodo=ref) if ref else None

    comp = "sem" if modo == "semanal" else "dia"
    def visao(chave, valores):
        linhas = []
        for v in valores:
            kw = {chave: v}
            h = B.ind(B.hoje, **kw)
            if not h["total"]:
                continue
            r = B.ind(d["ref"][comp], **kw) if d["ref"][comp] else None
            per = B.ind(B.hoje, ini_periodo=d["ref"][comp], **kw) if d["ref"][comp] else None
            linhas.append({"nome": v, "hoje": h, "ref": r, "periodo": per})
        return sorted(linhas, key=lambda x: -x["hoje"]["saldo"])
    d["por_fundo"] = visao("fundo", B.fundos)
    d["por_convenio"] = visao("convenio", B.convenios)
    d["aging"] = B.aging(B.hoje)
    d["comp"] = comp
    ult = con.execute("SELECT * FROM execucoes WHERE status='ok' ORDER BY id DESC LIMIT 1").fetchone()
    d["ultima_execucao"] = dict(ult) if ult else None
    return d


# ============================================================ Excel
AZUL = PatternFill("solid", fgColor="1F4E78")
CINZA = PatternFill("solid", fgColor="F2F2F2")


def _fmt(tipo):
    return {"r": '#,##0.00;[Red]-#,##0.00', "p": '0.00%', "n": '#,##0', "pp": '+0.00%;[Red]-0.00%'}.get(tipo)


def _cabecalho(ws, linha=1):
    for c in ws[linha]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = AZUL
        c.alignment = Alignment(vertical="center", wrap_text=True)


def _aba(wb, nome, linhas, colunas=None, formatos=None, largura=None):
    ws = wb.create_sheet(nome[:31])
    if not linhas:
        ws.append(["(sem registros)"]); return ws
    colunas = colunas or list(linhas[0].keys())
    ws.append(colunas); _cabecalho(ws)
    for l in linhas:
        ws.append([l.get(c) for c in colunas])
    formatos = formatos or {}
    for i, c in enumerate(colunas, 1):
        w = largura or min(max(len(str(c)) + 2, *(len(str(l.get(c) or "")) + 2 for l in linhas[:300])), 48)
        ws.column_dimensions[get_column_letter(i)].width = max(w, 11)
        if formatos.get(c):
            for (cel,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                cel.number_format = _fmt(formatos[c])
    ws.freeze_panes = "B2"; ws.auto_filter.ref = ws.dimensions
    return ws


def _linha_visao(nome_col, nome, h, r, per):
    tipo = {k: t for k, _, t, _ in INDICADORES}
    out = {nome_col: nome}
    for k in ("total", "em_aberto", "liquidados", "devolvidos", "em_atraso", "pct_contr_atraso", "saldo",
              "vencido", "inad", "over30", "over60", "over90", "pdd", "pct_pdd"):
        out[NOMES[k]] = h[k]
    out["Liquidados no período"] = per["liq_periodo"] if per else None
    out["Recebido no período"] = per["recebido"] if per else None
    out["Var. inadimplência (p.p.)"] = (h["inad"] - r["inad"]) if r else None
    out["Var. over 90 (p.p.)"] = (h["over90"] - r["over90"]) if r else None
    out["Var. saldo"] = (h["saldo"] - r["saldo"]) if r else None
    return out


def _formatos_visao():
    f = {NOMES[k]: t for k, _, t, _ in INDICADORES}
    f.update({"Liquidados no período": "n", "Recebido no período": "r", "Var. inadimplência (p.p.)": "pp",
              "Var. over 90 (p.p.)": "pp", "Var. saldo": "r"})
    return f


def gerar_excel(con, d, alertas, caminho):
    B = d["base"]
    wb = Workbook(); wb.remove(wb.active)
    rot = {"dia": "Dia anterior", "sem": "7 dias atrás", "mes": "30 dias atrás"}

    # ---- Visão geral
    ws = wb.create_sheet("Visão geral")
    cab = ["Indicador", f"Hoje ({_br(d['hoje'])})"]
    for k in ("dia", "sem", "mes"):
        cab += [f"{rot[k]} ({_br(d['ref'][k]) if d['ref'][k] else '—'})", "Variação"]
    ws.append(cab); _cabecalho(ws)
    g = d["geral"]
    for k, nome, tipo, _ in INDICADORES:
        if k in ("liq_periodo", "recebido"):
            linha = [nome + " (no mês)", g["hoje"][k]]
            for p in ("dia", "sem", "mes"):
                per = g.get(p + "_periodo")
                linha += [per[k] if per else None, "desde a data ao lado"]
        else:
            linha = [nome, g["hoje"][k]]
            for p in ("dia", "sem", "mes"):
                r = g.get(p)
                linha += [r[k] if r else None, (g["hoje"][k] - r[k]) if r else None]
        ws.append(linha)
        for col in range(2, len(linha) + 1):
            cel = ws.cell(row=ws.max_row, column=col)
            if isinstance(cel.value, (int, float)):
                cel.number_format = _fmt("pp" if (tipo == "p" and col in (4, 6, 8)) else tipo)
    ws.column_dimensions["A"].width = 52
    for col in range(2, len(cab) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20
    ws.freeze_panes = "B2"

    # ---- Aging e PDD (geral)
    _aba(wb, "Aging e PDD", d["aging"],
         colunas=["Faixa", "Nível de risco", "% PDD", "Contratos", "Saldo", "% do saldo", "Saldo vencido", "PDD"],
         formatos={"% PDD": "p", "Contratos": "n", "Saldo": "r", "% do saldo": "p", "Saldo vencido": "r", "PDD": "r"})

    # ---- Por fundo / por convênio
    f = _formatos_visao()
    _aba(wb, "Por fundo", [_linha_visao("Fundo", x["nome"], x["hoje"], x["ref"], x["periodo"]) for x in d["por_fundo"]],
         formatos=f, largura=18)
    _aba(wb, "Por convênio", [_linha_visao("Convênio", x["nome"], x["hoje"], x["ref"], x["periodo"]) for x in d["por_convenio"]],
         formatos=f, largura=18)

    # ---- Aging por fundo / por convênio (saldo por faixa + PDD)
    for titulo, chave, lista_ in (("Aging por fundo", "fundo", B.fundos), ("Aging por convênio", "convenio", B.convenios)):
        linhas = []
        for v in lista_:
            ag = B.aging(d["hoje"], **{chave: v})
            tot = sum(a["Saldo"] for a in ag)
            if not tot:
                continue
            l = {titulo.split(" por ")[1].capitalize(): v, "Saldo em aberto": tot}
            for a in ag:
                l[a["Faixa"]] = a["Saldo"]
            l["PDD"] = sum(a["PDD"] for a in ag)
            l["PDD / saldo"] = l["PDD"] / tot
            linhas.append(l)
        linhas.sort(key=lambda x: -x["Saldo em aberto"])
        fm = {fx[2]: "r" for fx in banco.FAIXAS}
        fm.update({"Saldo em aberto": "r", "PDD": "r", "PDD / saldo": "p"})
        _aba(wb, titulo, linhas, formatos=fm, largura=16)

    # ---- Evolução diária (geral) e por fundo
    evol = []
    for dt in B.datas[-DIAS_HISTORICO:]:
        i = B.ind(dt)
        evol.append({"Data": _br(dt), **{NOMES[k]: i[k] for k, _, _, _ in INDICADORES if k not in ("liq_periodo", "recebido")},
                     "Liquidados no dia": sum(r["liquidados_no_dia"] for r in B.sit_d.get(dt, [])),
                     "Recebido no dia": sum(r["valor"] for r in B.receb_d.get(dt, []))})
    fe = {NOMES[k]: t for k, _, t, _ in INDICADORES}
    fe.update({"Liquidados no dia": "n", "Recebido no dia": "r"})
    _aba(wb, "Evolução diária", evol, formatos=fe, largura=16)
    evf = []
    for dt in B.datas[-DIAS_HISTORICO:]:
        for fu in B.fundos:
            i = B.ind(dt, fundo=fu)
            if i["total"]:
                evf.append({"Data": _br(dt), "Fundo": fu, "Contratos em aberto": i["em_aberto"], "Saldo em aberto": i["saldo"],
                            "Inadimplência": i["inad"], "Over 30": i["over30"], "Over 90": i["over90"],
                            "PDD": i["pdd"], "PDD / saldo": i["pct_pdd"]})
    _aba(wb, "Evolução por fundo", evf, formatos={"Contratos em aberto": "n", "Saldo em aberto": "r", "Inadimplência": "p",
                                                  "Over 30": "p", "Over 90": "p", "PDD": "r", "PDD / saldo": "p"}, largura=16)

    # ---- Contratos e parcelas
    hoje = date.fromisoformat(d["hoje"])
    contratos = []
    for r in con.execute(f"""SELECT c.cliente fundo, COALESCE(c.convenio_base, c.convenio, '{banco.SEM_CONVENIO}') convenio,
                                    c.nr_contrato, c.cpf_cnpj, c.nome, c.fase, c.situacao, c.situacao_desde,
                                    COUNT(p.id_parcela) parcelas_abertas, SUM(p.vl_saldo) saldo,
                                    SUM(CASE WHEN p.vencimento < ? THEN p.vl_saldo ELSE 0 END) vencido,
                                    MIN(p.vencimento) venc_mais_antigo
                             FROM contratos c LEFT JOIN parcelas p ON p.id_grupo = c.id_grupo AND p.nr_contrato = c.nr_contrato
                                  AND {banco.filtro_aberto()}
                             WHERE c.ultima_consulta IS NOT NULL
                             GROUP BY c.id_grupo, c.nr_contrato ORDER BY vencido DESC""", (d["hoje"],)):
        dias = max(0, (hoje - date.fromisoformat(r["venc_mais_antigo"])).days) if r["venc_mais_antigo"] else 0
        _, faixa, rating, perc = banco.faixa_info(dias)
        aberto = (r["saldo"] or 0) > 0.004
        contratos.append({"Fundo": r["fundo"], "Convênio": r["convenio"], "Contrato": r["nr_contrato"],
                          "CPF/CNPJ": r["cpf_cnpj"], "Nome": r["nome"], "Fase": r["fase"],
                          "Situação": r["situacao"], "Situação desde": r["situacao_desde"],
                          "Parcelas em aberto": r["parcelas_abertas"] if aberto else 0,
                          "Saldo em aberto": round(r["saldo"] or 0, 2), "Saldo vencido": round(r["vencido"] or 0, 2),
                          "Dias de atraso": dias if aberto else None, "Faixa": faixa if aberto else None,
                          "Nível de risco": rating if aberto else None,
                          "PDD": round((r["saldo"] or 0) * perc, 2) if aberto else 0})
    _aba(wb, "Contratos", contratos, formatos={"Saldo em aberto": "r", "Saldo vencido": "r", "PDD": "r",
                                               "Parcelas em aberto": "n", "Dias de atraso": "n"})
    # Todas as parcelas em aberto passam de 1 milhão de linhas (limite do Excel):
    # vão completas num CSV ao lado, e no Excel ficam só as VENCIDAS.
    sql_parc = f"""SELECT p.*, c.cliente, COALESCE(c.convenio_base, c.convenio, '{banco.SEM_CONVENIO}') convenio
                   FROM parcelas p JOIN contratos c USING (id_grupo, nr_contrato)
                   WHERE {banco.filtro_aberto()} {{extra}} ORDER BY c.cliente, p.nr_contrato, p.nr_parcela"""
    csv_parc = os.path.join(os.path.dirname(caminho), f"Parcelas_em_aberto_{d['hoje'].replace('-', '')}.csv")
    import csv
    with open(csv_parc, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Fundo", "Convênio", "Contrato", "Parcela", "Vencimento", "Valor original", "Saldo", "Status", "Tipo", "Acordo"])
        for r in con.execute(sql_parc.format(extra="")):
            w.writerow([r["cliente"], r["convenio"], r["nr_contrato"], r["nr_parcela"], r["vencimento"],
                        f"{r['vl_original'] or 0:.2f}".replace(".", ","), f"{r['vl_saldo'] or 0:.2f}".replace(".", ","),
                        r["status"], r["tipo"], r["id_acordo"]])
    LIMITE = 1_000_000
    vencidas = []
    for r in con.execute(sql_parc.format(extra="AND p.vencimento < ?"), (d["hoje"],)):
        if len(vencidas) >= LIMITE:
            vencidas.append({"Fundo": f"(cortado em {LIMITE:,} linhas - lista completa no CSV {os.path.basename(csv_parc)})".replace(",", ".")})
            break
        vencidas.append({"Fundo": r["cliente"], "Convênio": r["convenio"], "Contrato": r["nr_contrato"], "Parcela": r["nr_parcela"],
                         "Vencimento": r["vencimento"], "Dias de atraso": (hoje - date.fromisoformat(r["vencimento"])).days,
                         "Valor original": r["vl_original"], "Saldo": r["vl_saldo"], "Status": r["status"], "Acordo": r["id_acordo"]})
    _aba(wb, "Parcelas vencidas", vencidas, formatos={"Valor original": "r", "Saldo": "r", "Dias de atraso": "n"})
    _aba(wb, "Recebimentos", sorted([{"Data": r["data"], "Fundo": r["fundo"], "Convênio": r["convenio"],
                                      "Tipo de baixa": TB.nome(r["tipo_baixa"]) if TB else "Sem classificação",
                                      "Recibos": r["qtd"], "Valor recebido": r["valor"]} for r in B.receb],
                                    key=lambda x: (x["Data"], x["Fundo"], x["Convênio"], x["Tipo de baixa"]), reverse=True),
         formatos={"Recibos": "n", "Valor recebido": "r"})

    # ---- Alertas e definições
    pend = [{"Contrato": r["nr_contrato"], "Origem": r["origem"], "Problema": r["ultimo_erro"] or "nunca consultado"}
            for r in con.execute("SELECT * FROM contratos WHERE ultima_consulta IS NULL OR ultimo_erro IS NOT NULL")]
    pend += [{"CPF/CNPJ": r["cpf_cnpj"], "Origem": r["origem"], "Problema": r["ultimo_erro"]}
             for r in con.execute("SELECT * FROM documentos WHERE ultimo_erro IS NOT NULL")]
    _aba(wb, "Alertas", [{"Alerta": a} for a in alertas] + ([{}] if alertas and pend else []) + pend,
         colunas=["Alerta", "Contrato", "CPF/CNPJ", "Origem", "Problema"]) if (alertas or pend) else _aba(wb, "Alertas", [])
    ws = _aba(wb, "Definições", [{"Indicador": a, "Como é calculado": b} for a, b in DEFINICOES])
    ws.column_dimensions["A"].width = 28; ws.column_dimensions["B"].width = 120
    wb.save(caminho)


def _br(iso):
    return date.fromisoformat(iso).strftime("%d/%m/%Y") if iso else "—"


# ============================================================ Dashboard
def dados_dashboard(d):
    """Cubos compactos para o dashboard filtrar no navegador."""
    B = d["base"]
    # carteira por data x fundo x convênio x faixa
    cart = [[r["data"], r["fundo"], r["convenio"], r["ordem_faixa"], r["qtd_contratos"],
             round(r["saldo"], 2), round(r["saldo_vencido"], 2), round(r["pdd"], 2)] for r in B.cart]
    sit = [[r["data"], r["fundo"], r["convenio"], r["total"], r["em_aberto"], r["liquidados"], r["devolvidos"],
            r["liquidados_no_dia"]] for r in B.sit]
    tipos = TB.ORDEM if TB else ["sem_class"]
    receb = {}
    for r in B.receb:
        k = (r["data"], r["fundo"], r["convenio"], tipos.index(r["tipo_baixa"]) if r["tipo_baixa"] in tipos else len(tipos) - 1)
        v = receb.setdefault(k, [0.0, 0])
        v[0] += r["valor"]; v[1] += r["qtd"]
    return {"hoje": d["hoje"], "gerado_em": d["gerado_em"], "alertas": d.get("alertas", []), "demo": d.get("demo", False),
            "faixas": [{"nome": f[2], "rating": f[3], "min": f[0], "pdd": banco.PDD.get(f[4], 0) / 100} for f in banco.FAIXAS],
            "cart": cart, "sit": sit, "receb": [[k[0], k[1], k[2], round(v[0], 2), k[3], v[1]] for k, v in receb.items()],
            "tiposBaixa": [TB.nome(t) for t in tipos] if TB else ["Sem classificação"],
            "definicoes": DEFINICOES}


def gerar_dashboard(d, caminho, pasta):
    with open(os.path.join(pasta, "dashboard_modelo.html"), encoding="utf-8") as f:
        html = f.read()
    html = html.replace("/*__DADOS__*/null", json.dumps(dados_dashboard(d), ensure_ascii=False, separators=(",", ":")))
    with open(caminho, "w", encoding="utf-8") as f:
        f.write(html)


# ============================================================ E-mail
TD = "padding:6px 9px;border-bottom:1px solid #e7e7e7;font-size:12.5px"
TH = TD + ";background:#f3f5f8;text-align:left;font-weight:600;white-space:nowrap"
NUM = ";text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap"


def _fmt_val(tipo, v):
    if v is None:
        return "—"
    return {"n": inteiro, "r": brl, "p": pct}[tipo](v)


def _delta(tipo, ruim_sobe, v):
    if v is None:
        return "<span style='color:#666'>—</span>"
    if abs(v) < (0.00005 if tipo == "p" else 0.005):
        return "<span style='color:#666'>estável</span>"
    txt = pp(abs(v), sinal=False) if tipo == "p" else _fmt_val(tipo, abs(v))
    if ruim_sobe is None:
        cor = "#444"
    else:
        cor = "#b42318" if (v > 0) == ruim_sobe else "#006c10"
    seta = "▲" if v > 0 else "▼"
    return f"<span style='color:{cor}'>{seta} {txt}</span>"


def _tabela_visao(titulo, linhas, d):
    rot = "vs. 7 dias" if d["comp"] == "sem" else "vs. dia anterior"
    cab = (f"<tr><th style='{TH}'>{titulo}</th><th style='{TH}{NUM}'>Em aberto</th><th style='{TH}{NUM}'>Saldo</th>"
           f"<th style='{TH}{NUM}'>Inadimpl.</th><th style='{TH}{NUM}'>Var. {rot}</th><th style='{TH}{NUM}'>Over 90</th>"
           f"<th style='{TH}{NUM}'>PDD</th><th style='{TH}{NUM}'>Liquidados*</th></tr>")
    corpo = ""
    for x in linhas:
        h, r, per = x["hoje"], x["ref"], x["periodo"]
        corpo += (f"<tr><td style='{TD}'>{x['nome']}</td><td style='{TD}{NUM}'>{inteiro(h['em_aberto'])}</td>"
                  f"<td style='{TD}{NUM}'>{brl(h['saldo'])}</td><td style='{TD}{NUM}'>{pct(h['inad'])}</td>"
                  f"<td style='{TD}{NUM}'>{_delta('p', True, (h['inad'] - r['inad']) if r else None)}</td>"
                  f"<td style='{TD}{NUM}'>{pct(h['over90'])}</td><td style='{TD}{NUM}'>{brl(h['pdd'])}</td>"
                  f"<td style='{TD}{NUM}'>{inteiro(per['liq_periodo']) if per else '—'}</td></tr>")
    return f"<table cellspacing='0' cellpadding='0' style='border-collapse:collapse;width:100%;margin-bottom:6px'>{cab}{corpo}</table>"


def _destaques(d):
    """Maiores pioras/melhoras de inadimplência por fundo e convênio no período comparado."""
    itens = []
    for tipo, linhas in (("Fundo", d["por_fundo"]), ("Convênio", d["por_convenio"])):
        varis = [(x["nome"], x["hoje"]["inad"] - x["ref"]["inad"], x["hoje"]["saldo"])
                 for x in linhas if x["ref"] and x["hoje"]["saldo"] > 0]
        varis = [v for v in varis if abs(v[1]) >= 0.0005]
        for nome, v, _ in sorted(varis, key=lambda t: -t[1])[:3]:
            if v > 0:
                itens.append(f"{tipo} <b>{nome}</b>: inadimplência subiu {pp(v, sinal=False)}")
        for nome, v, _ in sorted(varis, key=lambda t: t[1])[:2]:
            if v < 0:
                itens.append(f"{tipo} <b>{nome}</b>: inadimplência caiu {pp(abs(v), sinal=False)}")
    return itens


# ------------------------------------------------------------ e-mail executivo
AZUL_ESC = "#0f2f57"
COR = {"s1": "#257de0", "s2": "#f47230", "s3": "#00b894", "bom": "#006c10", "ruim": "#b42318",
       "txt": "#191919", "sec": "#666666", "linha": "#e7e7e7", "fundo": "#f4f6f9"}
SEQ = ["#c4defa", "#9dc8f7", "#84b9f3", "#519ced", "#2370cd", "#1b64be", "#1757ac", "#0f4a96", "#0b3a78"]


def _brl_curto(v):
    a = abs(v or 0)
    if a >= 1e9:
        return ("R$ {:.2f} bi".format(v / 1e9)).replace(".", ",")
    if a >= 1e6:
        return ("R$ {:.2f} mi".format(v / 1e6)).replace(".", ",")
    if a >= 1e3:
        return ("R$ {:.1f} mil".format(v / 1e3)).replace(".", ",")
    return brl(v)


def _seta(v, ruim_sobe, tipo):
    """Texto colorido de variação para o e-mail."""
    if v is None:
        return f"<span style='color:{COR['sec']}'>sem comparação</span>"
    lim = 0.00005 if tipo == "p" else 0.5
    if abs(v) < lim:
        return f"<span style='color:{COR['sec']}'>estável</span>"
    txt = pp(abs(v), sinal=False) if tipo == "p" else (_brl_curto(abs(v)) if tipo == "r" else inteiro(abs(v)))
    cor = COR["sec"] if ruim_sobe is None else (COR["ruim"] if (v > 0) == ruim_sobe else COR["bom"])
    return f"<span style='color:{cor};font-weight:600'>{'▲' if v > 0 else '▼'} {txt}</span>"


def _resumo_texto(d):
    """Parágrafo executivo gerado a partir dos números."""
    g, comp = d["geral"], d["comp"]
    h, r = g["hoje"], g.get(comp)
    quando = "na semana" if comp == "sem" else "desde ontem"
    def var(k, tipo="p"):
        if not r:
            return ""
        v = h[k] - r[k]
        if abs(v) < (0.00005 if tipo == "p" else 0.5):
            return " (estável " + quando + ")"
        return f" ({'alta' if v > 0 else 'queda'} de {pp(abs(v), sinal=False) if tipo == 'p' else _brl_curto(abs(v))} {quando})"
    partes = [f"A carteira fecha {_br(d['hoje'])} com <b>{_brl_curto(h['saldo'])}</b> em aberto em "
              f"<b>{inteiro(h['em_aberto'])}</b> contratos.",
              f"A inadimplência está em <b>{pct(h['inad'], 2)}</b>{var('inad')} e o over 90 em "
              f"<b>{pct(h['over90'], 2)}</b>{var('over90')}.",
              f"A PDD soma <b>{_brl_curto(h['pdd'])}</b>, {pct(h['pct_pdd'], 1)} do saldo{var('pdd', 'r')}."]
    per = g.get(comp + "_periodo")
    if per:
        partes.append(f"{'Na semana' if comp == 'sem' else 'Desde a foto anterior'}, foram <b>{inteiro(per['liq_periodo'])}</b> "
                      f"contrato(s) liquidado(s) e <b>{_brl_curto(per['recebido'])}</b> recebidos.")
    piora = [(x["nome"], x["hoje"]["inad"] - x["ref"]["inad"]) for x in d["por_fundo"] if x["ref"]]
    piora = sorted([p for p in piora if p[1] >= 0.0005], key=lambda t: -t[1])
    if piora:
        partes.append(f"Maior piora entre os fundos: <b>{piora[0][0]}</b> (+{pp(piora[0][1], sinal=False)}).")
    return " ".join(partes)


def grafico_evolucao(d, caminho, dias=90):
    """PNG da evolução de inadimplência, over 30 e over 90 (imagem embutida no e-mail)."""
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib.ticker import FuncFormatter
    except ImportError:
        return None
    B = d["base"]
    ini = (date.fromisoformat(d["hoje"]) - timedelta(days=dias)).isoformat()
    datas = [x for x in B.datas if x >= ini]
    if len(datas) < 2:
        return None
    serie = [B.ind(x) for x in datas]
    xs = [date.fromisoformat(x) for x in datas]
    fig, ax = plt.subplots(figsize=(7.2, 2.6), dpi=150)
    for k, cor, nome in (("inad", COR["s1"], "Inadimplência"), ("over30", COR["s2"], "Over 30"), ("over90", COR["s3"], "Over 90")):
        ys = [s[k] * 100 for s in serie]
        ax.plot(xs, ys, color=cor, lw=2, label=nome)
        ax.plot(xs[-1], ys[-1], "o", color=cor, ms=5, mec="white", mew=1.5)
        ax.annotate(f"{ys[-1]:.1f}%".replace(".", ","), (xs[-1], ys[-1]), xytext=(6, 0), textcoords="offset points",
                    va="center", fontsize=8, color=COR["txt"])
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0f}%"))
    ax.grid(axis="y", color=COR["linha"], lw=0.8); ax.set_axisbelow(True)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#c2c2c2")
    ax.tick_params(colors=COR["sec"], labelsize=8, length=0)
    ax.xaxis.set_major_formatter(matplotlib.dates.DateFormatter("%d/%m"))
    ax.set_ylim(bottom=0)
    ax.legend(loc="upper left", frameon=False, fontsize=8, ncol=3, bbox_to_anchor=(0, 1.16))
    fig.tight_layout()
    fig.savefig(caminho, facecolor="white")
    plt.close(fig)
    return caminho


def montar_email_html(d, alertas, cid_grafico=None):
    g, comp = d["geral"], d["comp"]
    h, r = g["hoje"], g.get(comp)
    semanal = d["modo"] == "semanal"
    rot = "vs. 7 dias" if comp == "sem" else "vs. dia anterior"
    F = "font-family:Segoe UI,Arial,sans-serif"
    blocos = []

    # Cabeçalho
    status = (f"<span style='background:#fdecec;color:{COR['ruim']};padding:3px 10px;border-radius:12px;font-size:12px;font-weight:600'>"
              f"⚠ {len(alertas)} alerta(s)</span>") if alertas else \
             (f"<span style='background:#e8f5ea;color:{COR['bom']};padding:3px 10px;border-radius:12px;font-size:12px;font-weight:600'>"
              "✓ Sem alertas</span>")
    demo = "<div style='color:#fbb315;font-size:12px;font-weight:700;margin-bottom:4px'>DADOS DE DEMONSTRAÇÃO</div>" if d.get("demo") else ""
    blocos.append(
        f"<tr><td style='background:{AZUL_ESC};padding:20px 24px;color:#fff'>{demo}"
        f"<div style='font-size:12px;opacity:.8;letter-spacing:.04em;text-transform:uppercase'>"
        f"{'Resumo semanal' if semanal else 'Posição diária'} da carteira</div>"
        f"<table width='100%' cellspacing='0' cellpadding='0'><tr><td style='font-size:22px;font-weight:700;color:#fff;{F}'>"
        f"{_br(d['hoje'])}</td><td align='right'>{status}</td></tr></table></td></tr>")

    # Alertas
    if alertas:
        blocos.append(f"<tr><td style='padding:14px 24px 0'><div style='border-left:4px solid #dc3c3d;background:#fdf0f0;"
                      f"padding:10px 14px;font-size:13px'><b>Conferir antes de usar os números</b><ul style='margin:6px 0 0 18px;padding:0'>"
                      + "".join(f"<li>{a}</li>" for a in alertas) + "</ul></div></td></tr>")

    # Resumo executivo
    blocos.append(f"<tr><td style='padding:18px 24px 6px;font-size:14px;line-height:1.55;color:{COR['txt']}'>{_resumo_texto(d)}</td></tr>")

    # Cartões de indicadores (2 linhas x 4)
    def cartao(titulo, valor, sub):
        return (f"<td width='25%' valign='top' style='padding:6px'><div style='border:1px solid {COR['linha']};border-radius:8px;"
                f"padding:12px 12px 10px;background:#fff'><div style='font-size:11.5px;color:{COR['sec']}'>{titulo}</div>"
                f"<div style='font-size:20px;font-weight:700;margin:4px 0 3px;color:{COR['txt']};white-space:nowrap'>{valor}</div>"
                f"<div style='font-size:11.5px'>{sub}</div></div></td>")
    dv = lambda k, ruim, t: _seta((h[k] - r[k]) if r else None, ruim, t)
    per = g.get(comp + "_periodo")
    linha1 = [cartao("Saldo em aberto", _brl_curto(h["saldo"]), dv("saldo", None, "r")),
              cartao("Inadimplência", pct(h["inad"], 2), dv("inad", True, "p")),
              cartao("Over 90", pct(h["over90"], 2), dv("over90", True, "p")),
              cartao("PDD", _brl_curto(h["pdd"]), f"<span style='color:{COR['sec']}'>{pct(h['pct_pdd'])} do saldo</span> · " + dv("pdd", True, "r"))]
    linha2 = [cartao("Contratos em aberto", inteiro(h["em_aberto"]), f"<span style='color:{COR['sec']}'>de {inteiro(h['total'])} na carteira</span>"),
              cartao("Em atraso", inteiro(h["em_atraso"]), f"<span style='color:{COR['sec']}'>{pct(h['pct_contr_atraso'])} dos em aberto</span> · " + dv("em_atraso", True, "n")),
              cartao("Liquidados", inteiro(per["liq_periodo"] if per else h["liq_periodo"]),
                     f"<span style='color:{COR['sec']}'>{'na semana' if semanal else 'desde a foto anterior'} · {inteiro(h['liq_periodo'])} no mês</span>"),
              cartao("Recebido", _brl_curto(per["recebido"] if per else h["recebido"]),
                     f"<span style='color:{COR['sec']}'>{'na semana' if semanal else 'desde a foto anterior'} · {_brl_curto(h['recebido'])} no mês</span>")]
    blocos.append(f"<tr><td style='padding:8px 18px 0'><table width='100%' cellspacing='0' cellpadding='0'>"
                  f"<tr>{''.join(linha1)}</tr><tr>{''.join(linha2)}</tr></table>"
                  f"<div style='font-size:11px;color:{COR['sec']};padding:2px 6px 0'>Variações {rot}"
                  f"{' (' + _br(d['ref'][comp]) + ')' if d['ref'][comp] else ''}.</div></td></tr>")

    def secao(titulo, corpo, sub=""):
        return (f"<tr><td style='padding:20px 24px 0'><div style='font-size:15px;font-weight:700;color:{COR['txt']};"
                f"border-bottom:2px solid {AZUL_ESC};padding-bottom:5px;margin-bottom:8px'>{titulo}"
                + (f" <span style='font-size:12px;font-weight:400;color:{COR['sec']}'>{sub}</span>" if sub else "")
                + f"</div>{corpo}</td></tr>")

    # Gráfico de evolução
    if cid_grafico:
        blocos.append(secao("Evolução da inadimplência", f"<img src='cid:{cid_grafico}' width='672' style='width:100%;max-width:672px;display:block' "
                                                         "alt='Evolução de inadimplência, over 30 e over 90'>", "últimos 90 dias, % do saldo em aberto"))

    # Aging com barras
    tot = sum(a["Saldo"] for a in d["aging"]) or 1
    mx = max(a["Saldo"] for a in d["aging"]) or 1
    linhas = ""
    for i, a in enumerate(d["aging"]):
        w = int(round(a["Saldo"] / mx * 100))
        barra = (f"<table width='100%' cellspacing='0' cellpadding='0'><tr>"
                 + (f"<td width='{max(w, 1)}%' style='background:{SEQ[min(i, 8)]};height:12px;font-size:1px;line-height:1px'>&nbsp;</td>" if w else "")
                 + f"<td style='font-size:1px'>&nbsp;</td></tr></table>")
        linhas += (f"<tr><td style='padding:4px 8px 4px 0;font-size:12px;white-space:nowrap'>{a['Faixa']} <span style='color:{COR['sec']}'>({a['Nível de risco']})</span></td>"
                   f"<td width='45%' style='padding:4px 0'>{barra}</td>"
                   f"<td align='right' style='padding:4px 0 4px 8px;font-size:12px;white-space:nowrap'>{_brl_curto(a['Saldo'])}</td>"
                   f"<td align='right' style='padding:4px 0 4px 8px;font-size:12px;color:{COR['sec']}'>{pct(a['Saldo'] / tot)}</td>"
                   f"<td align='right' style='padding:4px 0 4px 8px;font-size:12px;white-space:nowrap'>{_brl_curto(a['PDD'])}</td></tr>")
    blocos.append(secao("Aging e PDD", f"<table width='100%' cellspacing='0' cellpadding='0'>"
                        f"<tr><td style='font-size:11px;color:{COR['sec']};padding-bottom:4px'>Faixa (risco)</td><td></td>"
                        f"<td align='right' style='font-size:11px;color:{COR['sec']}'>Saldo</td><td align='right' style='font-size:11px;color:{COR['sec']}'>%</td>"
                        f"<td align='right' style='font-size:11px;color:{COR['sec']}'>PDD</td></tr>{linhas}</table>",
                        "pelo maior atraso de cada contrato"))

    # Por fundo
    def tabela(lista_, col):
        tot_s = h["saldo"] or 1          # participação sempre sobre o saldo total da carteira
        th = f"style='font-size:11px;color:{COR['sec']};font-weight:600;padding:6px 6px;border-bottom:1px solid {COR['linha']};text-align:right;white-space:nowrap'"
        cab = (f"<tr><th style='font-size:11px;color:{COR['sec']};font-weight:600;padding:6px 6px;border-bottom:1px solid {COR['linha']};text-align:left'>{col}</th>"
               f"<th {th}>Saldo</th><th {th}>Part.</th><th {th}>Inadimpl.</th><th {th}>Var.</th><th {th}>Over 90</th><th {th}>PDD/saldo</th></tr>")
        td = f"style='padding:6px;border-bottom:1px solid {COR['linha']};font-size:12.5px;text-align:right;white-space:nowrap'"
        corpo = ""
        for x in lista_:
            hh, rr = x["hoje"], x["ref"]
            part = hh["saldo"] / tot_s
            corpo += (f"<tr><td style='padding:6px;border-bottom:1px solid {COR['linha']};font-size:12.5px'>{x['nome']}</td>"
                      f"<td {td}>{_brl_curto(hh['saldo'])}</td><td {td}>{pct(part)}</td>"
                      f"<td {td}><b>{pct(hh['inad'], 2)}</b></td><td {td}>{_seta((hh['inad'] - rr['inad']) if rr else None, True, 'p')}</td>"
                      f"<td {td}>{pct(hh['over90'], 2)}</td><td {td}>{pct(hh['pct_pdd'])}</td></tr>")
        return f"<table width='100%' cellspacing='0' cellpadding='0'>{cab}{corpo}</table>"
    blocos.append(secao("Por fundo", tabela(d["por_fundo"], "Fundo"), f"variação {rot}"))

    # Convênios: maiores saldos e maiores pioras
    top = d["por_convenio"][:5]
    piores = sorted([x for x in d["por_convenio"] if x["ref"] and x["hoje"]["inad"] - x["ref"]["inad"] >= 0.0005],
                    key=lambda x: -(x["hoje"]["inad"] - x["ref"]["inad"]))[:5]
    corpo = tabela(top, "Convênio (5 maiores saldos)")
    if piores:
        corpo += "<div style='height:10px'></div>" + tabela(piores, "Convênio (maiores pioras)")
    blocos.append(secao("Convênios em destaque", corpo,
                        f"{len(d['por_convenio'])} convênios no total – lista completa no Excel"))

    # Rodapé
    blocos.append(f"<tr><td style='padding:22px 24px 20px;font-size:11.5px;color:{COR['sec']};line-height:1.5'>"
                  "Detalhe por fundo, convênio, contrato e parcela no Excel anexo (abas “Por fundo”, “Por convênio”, "
                  "“Evolução diária” e “Definições”). PDD pela régua do config.ini (padrão: níveis de risco da Res. CMN 2.682). "
                  f"Fonte: DataCob · gerado automaticamente em {d['gerado_em']}.</td></tr>")

    return (f"<div style='background:{COR['fundo']};padding:20px 0;{F}'>"
            f"<table align='center' width='720' cellspacing='0' cellpadding='0' style='width:720px;max-width:100%;background:#fff;"
            f"border:1px solid {COR['linha']};{F};color:{COR['txt']}'>" + "".join(blocos) + "</table></div>")


def _cfg_email(cfg):
    return cfg["email"] if cfg.has_section("email") else {}


def _ligado(e, chave, padrao="nao"):
    return str(e.get(chave, padrao)).strip().lower() in ("sim", "s", "true", "1")


def enviar_ou_salvar(cfg, assunto, d, alertas, anexos, pasta_saida, log, extras=()):
    """Monta o e-mail executivo (com gráfico embutido), salva a prévia e envia
    por SMTP ou pelo Outlook instalado no computador (config.ini [email] metodo)."""
    e = _cfg_email(cfg)
    png = grafico_evolucao(d, os.path.join(pasta_saida, "grafico_evolucao.png"))
    cid = "grafico_evolucao" if png else None
    html = montar_email_html(d, alertas, cid)
    anexos = list(anexos) + [x for x in extras if x and os.path.exists(x)]
    # prévia local (a imagem aponta para o arquivo ao lado)
    with open(os.path.join(pasta_saida, "email_previa.html"), "w", encoding="utf-8") as f:
        f.write(html.replace("cid:grafico_evolucao", "grafico_evolucao.png"))
    modo = modo_email(e)
    if modo == "arquivo":
        log("E-mail não enviado (modo_email = arquivo). Prévia salva em email_previa.html")
        return False
    metodo = str(e.get("metodo", "outlook")).strip().lower()
    if modo == "rascunho" or metodo == "outlook":
        return _enviar_outlook(e, assunto, html, png, cid, anexos, log, so_rascunho=(modo == "rascunho"))
    msg = EmailMessage()
    msg["Subject"], msg["From"], msg["To"] = assunto, e.get("remetente", ""), e.get("destinatarios", "")
    if e.get("copia"):
        msg["Cc"] = e.get("copia")
    msg.set_content("Este e-mail precisa de um leitor com suporte a HTML.")
    msg.add_alternative(html, subtype="html")
    if png:
        with open(png, "rb") as f:
            msg.get_payload()[1].add_related(f.read(), "image", "png", cid=f"<{cid}>")
    for a in anexos:
        with open(a, "rb") as f:
            sub = "html" if a.endswith(".html") else "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            msg.add_attachment(f.read(), maintype="text" if sub == "html" else "application", subtype=sub,
                               filename=os.path.basename(a))
    with smtplib.SMTP(e.get("smtp_host"), int(e.get("smtp_porta", 587)), timeout=60) as s:
        s.starttls()
        if e.get("usuario"):
            s.login(e.get("usuario"), os.environ.get("DATACOB_SMTP_SENHA") or e.get("senha", ""))
        s.send_message(msg)
    log(f"E-mail enviado (SMTP) para {msg['To']}.")
    return True


def modo_email(e):
    """arquivo = só gera a prévia | rascunho = cria o e-mail nos Rascunhos do Outlook | enviar = envia.
    Compatível com as opções antigas (enviar / outlook_so_rascunho)."""
    m = str(e.get("modo_email", "")).strip().lower()
    if m in ("arquivo", "rascunho", "enviar"):
        return m
    if not _ligado(e, "enviar"):
        return "arquivo"
    return "rascunho" if _ligado(e, "outlook_so_rascunho") else "enviar"


def _conta_outlook(ol, email_desejado):
    """Procura, entre as contas logadas no Outlook, a que tem o e-mail informado."""
    contas = [ol.Session.Accounts.Item(i) for i in range(1, ol.Session.Accounts.Count + 1)]
    disponiveis = [str(c.SmtpAddress or c.DisplayName) for c in contas]
    alvo = email_desejado.strip().lower()
    for c in contas:
        if alvo in (str(c.SmtpAddress or "").lower(), str(c.DisplayName or "").lower()):
            return c, disponiveis
    raise RuntimeError(f"A conta '{email_desejado}' não está logada no Outlook. "
                       f"Contas disponíveis: {', '.join(disponiveis)} (ajuste conta_outlook no config.ini).")


def _enviar_outlook(e, assunto, html, png, cid, anexos, log, so_rascunho=True):
    """Envia pelo Outlook da área de trabalho (Windows). Com 'conta_outlook' no config.ini,
    usa essa conta como remetente e salva o rascunho na pasta Rascunhos dela."""
    try:
        import win32com.client
    except ImportError:
        raise RuntimeError("Para enviar pelo Outlook, instale: py -m pip install pywin32")
    ol = win32com.client.Dispatch("Outlook.Application")
    conta = None
    desejada = str(e.get("conta_outlook", "")).strip()
    if desejada:
        conta, _ = _conta_outlook(ol, desejada)
        try:     # cria o e-mail já dentro da pasta Rascunhos da conta escolhida
            m = conta.DeliveryStore.GetDefaultFolder(16).Items.Add(0)
        except Exception:
            m = ol.CreateItem(0)
        try:
            m.SendUsingAccount = conta
        except Exception:
            pass
        try:     # alternativa para versões do pywin32 em que a atribuição direta não funciona
            if str(m.SendUsingAccount.SmtpAddress).lower() != str(conta.SmtpAddress).lower():
                m._oleobj_.Invoke(64209, 0, 8, 0, conta)
        except Exception:
            m._oleobj_.Invoke(64209, 0, 8, 0, conta)
    else:
        m = ol.CreateItem(0)
    m.To = e.get("destinatarios", "")
    if e.get("copia"):
        m.CC = e.get("copia")
    m.Subject = assunto
    if png:
        anexo = m.Attachments.Add(os.path.abspath(png))
        anexo.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", cid)
    for a in anexos:
        m.Attachments.Add(os.path.abspath(a))
    m.HTMLBody = html
    de = f" (de: {conta.SmtpAddress})" if conta is not None else " (conta padrão do Outlook)"
    if so_rascunho:
        m.Save()
        log(f"E-mail salvo nos RASCUNHOS do Outlook{de}. Revise e clique em Enviar.")
    else:
        m.Send()
        log(f"E-mail enviado pelo Outlook para {m.To}{de}.")
    return True


def _limpar_saidas_antigas(raiz, hoje, log):
    """Mantém só a pasta de saída do dia (saida/AAAA-MM-DD); as dos dias anteriores são apagadas.
    A evolução da carteira continua guardada no banco (foto diária)."""
    import re as _re, shutil
    for nome in os.listdir(raiz):
        cam = os.path.join(raiz, nome)
        if os.path.isdir(cam) and _re.fullmatch(r"\d{4}-\d{2}-\d{2}", nome) and nome < hoje:
            try:
                shutil.rmtree(cam)
                log(f"Saída antiga apagada: {nome}")
            except Exception as e:
                log(f"Não consegui apagar a saída antiga {nome} (arquivo aberto?): {e}")


def gerar_tudo(con, cfg, alertas, log, pasta, demo=False, modo="diario"):
    d = montar_dados(con, modo)
    d["alertas"], d["demo"] = alertas, demo
    raiz = os.path.join(pasta, "saida_demo" if demo else "saida")
    pasta_saida = os.path.join(raiz, d["hoje"])
    os.makedirs(pasta_saida, exist_ok=True)
    sufixo = "_semanal" if modo == "semanal" else ""
    xlsx = os.path.join(pasta_saida, f"Posicao_Carteira_{d['hoje'].replace('-', '')}{sufixo}.xlsx")
    gerar_excel(con, d, alertas, xlsx)
    dash = os.path.join(pasta_saida, f"Painel_Carteira_{d['hoje'].replace('-', '')}.html")
    gerar_dashboard(d, dash, pasta)
    gerar_dashboard(d, os.path.join(raiz, "dashboard_atual.html"), pasta)
    tipo = "Resumo semanal da carteira" if modo == "semanal" else "Posição da carteira"
    assunto = ("[ALERTA] " if alertas else "") + f"{tipo} – {_br(d['hoje'])}"
    extras = [dash] if _ligado(_cfg_email(cfg), "anexar_dashboard") else []
    if modo == "diario" and not _ligado(_cfg_email(cfg), "email_diario", "nao"):
        log("E-mail da rotina diária desligado (config.ini [email] email_diario = nao). Excel e painel gerados normalmente.")
    else:
        enviar_ou_salvar(cfg, assunto, d, alertas, [xlsx], pasta_saida, log, extras)
    log(f"Excel: {xlsx}")
    _limpar_saidas_antigas(raiz, d["hoje"], log)
    return {"pasta": pasta_saida, "excel": xlsx}


def avisar_falha(cfg, erro, log):
    e = _cfg_email(cfg)
    if modo_email(e) != "enviar" or str(e.get("metodo", "outlook")).lower() == "outlook":
        if modo_email(e) == "arquivo":
            return
        try:   # Outlook: rascunho (modo rascunho) ou envio (modo enviar)
            corpo = (f"<p>A atualização automática da carteira falhou em {datetime.now():%d/%m/%Y %H:%M}.</p>"
                     f"<p><b>Erro:</b> {erro}</p><p>Nenhuma posição foi gerada hoje. Verifique a pasta logs.</p>")
            _enviar_outlook(e, "[FALHA] Atualização da carteira DataCob não concluída", corpo, None, None, [], log,
                            so_rascunho=(modo_email(e) == "rascunho"))
        except Exception as ex:
            log(f"Não foi possível registrar o aviso de falha no Outlook: {ex}")
        return
    try:
        msg = EmailMessage()
        msg["Subject"] = "[FALHA] Atualização da carteira DataCob não concluída"
        msg["From"], msg["To"] = e.get("remetente", ""), e.get("destinatarios_falha") or e.get("destinatarios", "")
        msg.set_content(f"A atualização automática falhou em {datetime.now():%d/%m/%Y %H:%M}.\n\nErro: {erro}\n\n"
                        "Nenhuma posição foi enviada hoje. Verifique a pasta logs.")
        with smtplib.SMTP(e.get("smtp_host"), int(e.get("smtp_porta", 587)), timeout=60) as s:
            s.starttls()
            if e.get("usuario"):
                s.login(e.get("usuario"), os.environ.get("DATACOB_SMTP_SENHA") or e.get("senha", ""))
            s.send_message(msg)
    except Exception as ex:
        log(f"Não foi possível enviar o aviso de falha: {ex}")
