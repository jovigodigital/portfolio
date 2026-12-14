# -*- coding: utf-8 -*-
"""Banco local (SQLite) com o universo de contratos, parcelas e a foto diária da carteira."""

import sqlite3
from datetime import date, datetime

ESQUEMA = """
CREATE TABLE IF NOT EXISTS grupos (
    id_grupo INTEGER PRIMARY KEY, descricao TEXT, atualizado_em TEXT);

CREATE TABLE IF NOT EXISTS clientes (
    id_cliente INTEGER, id_grupo INTEGER, cpf_cnpj TEXT, razao TEXT,
    nome_resumido TEXT, atualizado_em TEXT, PRIMARY KEY (id_grupo, id_cliente));

-- Universo: todo contrato que o robô já descobriu, por qualquer fonte
CREATE TABLE IF NOT EXISTS contratos (
    id_grupo INTEGER NOT NULL, nr_contrato TEXT NOT NULL,
    id_contrato INTEGER, id_financiado INTEGER, cpf_cnpj TEXT, nome TEXT,
    id_cliente INTEGER, cliente TEXT, fase TEXT, aberto INTEGER,
    origem TEXT, descoberto_em TEXT, ultima_consulta TEXT, ultimo_erro TEXT,
    PRIMARY KEY (id_grupo, nr_contrato));

CREATE TABLE IF NOT EXISTS parcelas (
    id_parcela INTEGER PRIMARY KEY, id_grupo INTEGER, nr_contrato TEXT,
    nr_parcela INTEGER, plano INTEGER, vencimento TEXT, vl_original REAL, vl_saldo REAL,
    status TEXT, tipo TEXT, id_acordo INTEGER, id_boleto INTEGER,
    motivo_devolucao TEXT, motivo_inibicao TEXT, atualizado_em TEXT);
CREATE INDEX IF NOT EXISTS ix_parc_contrato ON parcelas(id_grupo, nr_contrato);

CREATE TABLE IF NOT EXISTS recebimentos (
    id_recibo INTEGER PRIMARY KEY, id_grupo INTEGER, data_pagamento TEXT,
    valor_pago REAL, tipo_pagamento TEXT, contratos TEXT, cancelado INTEGER);

-- Parcelas pagas em cada recibo (base do "esperado = saldo no fim do mês anterior" do painel de conciliação)
CREATE TABLE IF NOT EXISTS recibo_parcelas (
    id_recibo INTEGER, id_parcela INTEGER, id_grupo INTEGER, nr_contrato TEXT, nr_parcela INTEGER, plano INTEGER,
    vencimento TEXT, data_pagamento TEXT, vl_original REAL, vl_saldo REAL, vl_atualizado REAL, vl_principal REAL,
    vl_juros REAL, vl_multa REAL, vl_mora REAL, cancelado INTEGER,
    PRIMARY KEY (id_recibo, id_parcela));
CREATE INDEX IF NOT EXISTS ix_recparc_parcela ON recibo_parcelas(id_parcela);
CREATE INDEX IF NOT EXISTS ix_recparc_venc ON recibo_parcelas(vencimento);

-- Foto diária da carteira (base do dashboard e da comparação com o dia anterior)
CREATE TABLE IF NOT EXISTS foto_diaria (
    data TEXT, id_grupo INTEGER, cliente TEXT, faixa TEXT, ordem_faixa INTEGER,
    qtd_contratos INTEGER, qtd_parcelas INTEGER, saldo REAL, saldo_vencido REAL,
    PRIMARY KEY (data, id_grupo, cliente, faixa));

CREATE INDEX IF NOT EXISTS ix_receb_data ON recebimentos(data_pagamento);

-- Foto diária gerencial: por fundo (cliente) x convênio x faixa de atraso do contrato
CREATE TABLE IF NOT EXISTS foto_carteira (
    data TEXT, id_grupo INTEGER, fundo TEXT, convenio TEXT, faixa TEXT, ordem_faixa INTEGER, rating TEXT,
    qtd_contratos INTEGER, saldo REAL, saldo_vencido REAL, pdd REAL,
    PRIMARY KEY (data, id_grupo, fundo, convenio, faixa));

-- Foto diária da situação dos contratos (em aberto / liquidado / devolvido-encerrado)
CREATE TABLE IF NOT EXISTS foto_situacao (
    data TEXT, id_grupo INTEGER, fundo TEXT, convenio TEXT,
    total INTEGER, em_aberto INTEGER, liquidados INTEGER, devolvidos INTEGER,
    liquidados_no_dia INTEGER, novos_no_dia INTEGER,
    PRIMARY KEY (data, id_grupo, fundo, convenio));

-- Dias de recibos que não puderam ser lidos por completo (relidos na próxima execução)
CREATE TABLE IF NOT EXISTS recibos_pendentes (
    dia TEXT, id_grupo INTEGER, lidos INTEGER, erro TEXT, quando TEXT, PRIMARY KEY (dia, id_grupo));

-- Base por CPF/CNPJ: cada documento é consultado e todos os contratos dele entram no universo
CREATE TABLE IF NOT EXISTS documentos (
    id_grupo INTEGER NOT NULL, cpf_cnpj TEXT NOT NULL, origem TEXT, descoberto_em TEXT,
    ultima_consulta TEXT, qtd_contratos INTEGER, ultimo_erro TEXT,
    PRIMARY KEY (id_grupo, cpf_cnpj));

-- Valores de controle para conferir se nada ficou de fora (opcional)
-- Nomes de campos vistos nos dados auxiliares dos contratos (para localizar o convênio)
CREATE TABLE IF NOT EXISTS campos_auxiliares (
    nome TEXT PRIMARY KEY, exemplo TEXT, qtd INTEGER);

CREATE TABLE IF NOT EXISTS controle (
    id_grupo INTEGER PRIMARY KEY, qtd_contratos_esperada INTEGER,
    saldo_esperado REAL, fonte TEXT, atualizado_em TEXT);

CREATE TABLE IF NOT EXISTS execucoes (
    id INTEGER PRIMARY KEY AUTOINCREMENT, modo TEXT, inicio TEXT, fim TEXT,
    periodo_ini TEXT, periodo_fim TEXT, chamadas INTEGER, contratos_novos INTEGER,
    contratos_atualizados INTEGER, erros INTEGER, status TEXT, mensagem TEXT);

CREATE TABLE IF NOT EXISTS erros (
    id_execucao INTEGER, quando TEXT, contexto TEXT, mensagem TEXT);
"""

# Faixas de atraso do CONTRATO (maior atraso entre as parcelas em aberto), alinhadas à régua de
# níveis de risco da Res. CMN 2.682 (A..H). O % de PDD de cada faixa é ajustável no config.ini [pdd].
FAIXAS = [(-10**6, 0, "Em dia", "A", "em_dia"), (1, 14, "01-14 dias", "A", "1_14"),
          (15, 30, "15-30 dias", "B", "15_30"), (31, 60, "31-60 dias", "C", "31_60"),
          (61, 90, "61-90 dias", "D", "61_90"), (91, 120, "91-120 dias", "E", "91_120"),
          (121, 150, "121-150 dias", "F", "121_150"), (151, 180, "151-180 dias", "G", "151_180"),
          (181, 10**6, "Acima de 180 dias", "H", "acima_180")]
PDD_PADRAO = {"em_dia": 0.5, "1_14": 0.5, "15_30": 1, "31_60": 3, "61_90": 10,
              "91_120": 30, "121_150": 50, "151_180": 70, "acima_180": 100}
PDD = dict(PDD_PADRAO)      # % por faixa (substituído pelo config.ini, se informado)
SEM_CONVENIO = "(não identificado)"


# Convênio: nome do campo dos dados auxiliares (vazio = primeiro campo com "conveni" no nome)
CONVENIO = {"campo": ""}


def convenio_aux(dados_aux, con=None):
    """Procura o convênio nos dados auxiliares do contrato (lista de {key, value}).
    Registra os nomes de campos vistos, para diagnóstico."""
    pares = []
    for it in dados_aux or []:
        if isinstance(it, dict):
            k = it.get("key") or it.get("Key") or it.get("Nome")
            v = it.get("value") or it.get("Value") or it.get("Valor")
            if k:
                pares.append((str(k), "" if v is None else str(v).strip()))
    if con is not None:
        for k, v in pares:
            con.execute("INSERT INTO campos_auxiliares VALUES (?,?,1) ON CONFLICT(nome) DO UPDATE SET qtd=qtd+1",
                        (k, v[:60]))
    alvo = CONVENIO["campo"].strip().lower()
    for k, v in pares:
        if v and ((alvo and k.strip().lower() == alvo) or (not alvo and "conveni" in k.lower())):
            return v
    return None


def limpar_convenio(valor):
    if valor in (None, ""):
        return None
    v = str(valor).strip()
    return (v[:-2] if v.endswith(".0") else v) or None


def aplicar_convenio_base(con):
    """Leva o convênio informado por CPF na base para todos os contratos desse CPF."""
    con.execute("""UPDATE contratos SET convenio_base = (
                       SELECT d.convenio FROM documentos d
                       WHERE d.id_grupo = contratos.id_grupo AND d.cpf_cnpj = contratos.cpf_cnpj)
                   WHERE EXISTS (
                       SELECT 1 FROM documentos d WHERE d.id_grupo = contratos.id_grupo
                       AND d.cpf_cnpj = contratos.cpf_cnpj AND d.convenio IS NOT NULL)""")
    con.commit()


# Regras do que conta como saldo em aberto (ajustáveis no config.ini, seção [regras])
# Status das parcelas no DataCob: P = Pago, D = Devolvido, I = Inibido
REGRAS = {"status_em_aberto": [], "status_excluidos": ["D"], "incluir_contratos_fechados": False}


def filtro_aberto(alias_p="p", alias_c="c"):
    """Trecho SQL que seleciona só as parcelas que compõem a posição da carteira."""
    f = f"{alias_p}.vl_saldo > 0.004"
    if REGRAS["status_em_aberto"]:
        f += f" AND {alias_p}.status IN (" + ",".join("'%s'" % s.replace("'", "") for s in REGRAS["status_em_aberto"]) + ")"
    if REGRAS["status_excluidos"]:
        f += f" AND COALESCE({alias_p}.status, '') NOT IN (" + ",".join("'%s'" % s.replace("'", "") for s in REGRAS["status_excluidos"]) + ")"
    if not REGRAS["incluir_contratos_fechados"]:
        f += f" AND COALESCE({alias_c}.aberto, 1) = 1"
    return f


def faixa_de(dias):
    """Devolve (ordem, nome da faixa) para os dias de atraso do contrato."""
    for i, (a, b, nome, _, _) in enumerate(FAIXAS):
        if a <= dias <= b:
            return i, nome
    return 0, "Em dia"


def faixa_info(dias):
    for i, (a, b, nome, rating, chave) in enumerate(FAIXAS):
        if a <= dias <= b:
            return i, nome, rating, PDD.get(chave, PDD_PADRAO[chave]) / 100.0
    return 0, "Em dia", "A", PDD["em_dia"] / 100.0


def agora():
    return datetime.now().isoformat(timespec="seconds")


def conectar(caminho):
    con = sqlite3.connect(caminho)
    con.row_factory = sqlite3.Row
    con.executescript(ESQUEMA)
    # bancos criados antes da coluna de convênio
    cols = [r[1] for r in con.execute("PRAGMA table_info(contratos)")]
    if "convenio" not in cols:
        con.execute("ALTER TABLE contratos ADD COLUMN convenio TEXT")        # convênio dos dados auxiliares
    if "convenio_base" not in cols:
        con.execute("ALTER TABLE contratos ADD COLUMN convenio_base TEXT")   # convênio da sua base (prioridade)
    if "convenio" not in [r[1] for r in con.execute("PRAGMA table_info(documentos)")]:
        con.execute("ALTER TABLE documentos ADD COLUMN convenio TEXT")
    if "data_emissao" not in [r[1] for r in con.execute("PRAGMA table_info(recebimentos)")]:
        con.execute("ALTER TABLE recebimentos ADD COLUMN data_emissao TEXT")   # quando o recibo entrou no DataCob
    if "situacao" not in cols:
        con.execute("ALTER TABLE contratos ADD COLUMN situacao TEXT")         # Em aberto / Liquidado / Devolvido-encerrado
    if "situacao_desde" not in cols:
        con.execute("ALTER TABLE contratos ADD COLUMN situacao_desde TEXT")
    return con


def registrar_contrato(con, id_grupo, nr_contrato, origem, cpf=None):
    """Inclui no universo se ainda não existir. Devolve True se é novo."""
    if not nr_contrato:
        return False
    cur = con.execute(
        "INSERT OR IGNORE INTO contratos (id_grupo, nr_contrato, cpf_cnpj, origem, descoberto_em) "
        "VALUES (?,?,?,?,?)", (int(id_grupo), str(nr_contrato).strip(), cpf, origem, agora()))
    return cur.rowcount == 1


def normalizar_documento(valor):
    """Só dígitos; recompõe zeros à esquerda que o Excel costuma apagar (CPF 11, CNPJ 14)."""
    if valor in (None, ""):
        return None
    s = str(valor).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = "".join(ch for ch in s if ch.isdigit())
    if not s:
        return None
    return s.zfill(11) if len(s) <= 11 else s.zfill(14)


def registrar_documento(con, id_grupo, doc, origem):
    if not doc:
        return False
    cur = con.execute("INSERT OR IGNORE INTO documentos (id_grupo, cpf_cnpj, origem, descoberto_em) VALUES (?,?,?,?)",
                      (int(id_grupo), doc, origem, agora()))
    return cur.rowcount == 1


def salvar_consulta_contrato(con, id_grupo, base, contrato):
    """Grava o retorno de obter-contrato: dados do contrato + substitui as parcelas."""
    nr = str(contrato.get("Numero_Contrato")).strip()
    con.execute("""INSERT INTO contratos (id_grupo, nr_contrato, origem, descoberto_em)
                   VALUES (?,?, 'consulta', ?) ON CONFLICT DO NOTHING""", (int(id_grupo), nr, agora()))
    con.execute("""UPDATE contratos SET id_contrato=?, id_financiado=?, cpf_cnpj=?, nome=?, id_cliente=?,
                   cliente=?, fase=?, aberto=?, ultima_consulta=?, ultimo_erro=NULL,
                   convenio=COALESCE(?, convenio)
                   WHERE id_grupo=? AND nr_contrato=?""",
                (contrato.get("Id_Contrato"), base.get("Id_Financiado"), base.get("CpfCnpj"), base.get("Nome"),
                 contrato.get("Id_Cliente"), contrato.get("Nome_Resumido_Cliente"), contrato.get("Fase"),
                 1 if contrato.get("Contrato_Aberto") in (True, None) else 0, agora(),
                 convenio_aux(contrato.get("Dados_Auxiliares"), con), int(id_grupo), nr))
    con.execute("DELETE FROM parcelas WHERE id_grupo=? AND nr_contrato=?", (int(id_grupo), nr))
    for p in contrato.get("Parcelas") or []:
        con.execute("""INSERT OR REPLACE INTO parcelas VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (p.get("Id_Parcela"), int(id_grupo), nr, p.get("Nr_Parcela"), p.get("Plano"),
                     str(p.get("Dt_Vencimento") or "")[:10], float(p.get("Vl_Original") or 0),
                     float(p.get("Vl_Saldo") or 0), p.get("Status"), p.get("Descricao_Tipo_Parcela"),
                     p.get("Id_Acordo"), p.get("Id_Boleto"), p.get("Motivo_Devolucao"),
                     p.get("Motivo_Inibicao"), agora()))


def gerar_foto(con, data_ref=None, registrar_mudancas=True):
    """Calcula a posição da carteira na data de referência:
    - situação de cada contrato (Em aberto / Liquidado / Devolvido-encerrado);
    - faixa de atraso do contrato (maior atraso entre as parcelas em aberto), nível de risco e PDD;
    e grava em foto_carteira e foto_situacao (por fundo x convênio)."""
    data_ref = data_ref or date.today()
    d_iso = data_ref.isoformat()
    filtro = filtro_aberto()
    contratos = {}
    for r in con.execute(f"""SELECT c.id_grupo, c.nr_contrato, COALESCE(c.cliente, 'Sem fundo') fundo,
                                   COALESCE(c.convenio_base, c.convenio, '{SEM_CONVENIO}') convenio,
                                   c.situacao, c.descoberto_em
                            FROM contratos c WHERE c.ultima_consulta IS NOT NULL"""):
        contratos[(r["id_grupo"], r["nr_contrato"])] = {
            "fundo": r["fundo"], "convenio": r["convenio"], "sit_ant": r["situacao"],
            "novo": (r["descoberto_em"] or "")[:10] == d_iso,
            "saldo": 0.0, "vencido": 0.0, "atraso": -10**6, "tem_dev": False}
    # parcelas que compõem a posição (regras do config: sem 'D', sem contrato fechado...)
    for r in con.execute(f"""SELECT p.id_grupo, p.nr_contrato, p.vencimento, p.vl_saldo
                             FROM parcelas p JOIN contratos c USING (id_grupo, nr_contrato) WHERE {filtro}"""):
        c = contratos.get((r["id_grupo"], r["nr_contrato"]))
        if c is None:
            continue
        try:
            venc = date.fromisoformat(r["vencimento"])
        except ValueError:
            venc = data_ref
        dias = (data_ref - venc).days
        c["saldo"] += r["vl_saldo"]
        if dias > 0:
            c["vencido"] += r["vl_saldo"]
        c["atraso"] = max(c["atraso"], dias)
    # contratos com parcela devolvida com saldo (para separar de "liquidado")
    for r in con.execute("""SELECT DISTINCT id_grupo, nr_contrato FROM parcelas
                            WHERE vl_saldo > 0.004 AND status = 'D'"""):
        c = contratos.get((r["id_grupo"], r["nr_contrato"]))
        if c:
            c["tem_dev"] = True

    cart, sit = {}, {}
    for (g, nr), c in contratos.items():
        if c["saldo"] > 0.004:
            situacao = "Em aberto"
        elif c["tem_dev"]:
            situacao = "Devolvido/encerrado"
        else:
            situacao = "Liquidado"
        s = sit.setdefault((g, c["fundo"], c["convenio"]),
                           {"total": 0, "Em aberto": 0, "Liquidado": 0, "Devolvido/encerrado": 0, "liq_dia": 0, "novos": 0})
        s["total"] += 1
        s[situacao] += 1
        s["novos"] += 1 if c["novo"] else 0
        if registrar_mudancas and situacao != c["sit_ant"]:
            if situacao == "Liquidado" and c["sit_ant"] == "Em aberto":
                s["liq_dia"] += 1
            con.execute("UPDATE contratos SET situacao=?, situacao_desde=? WHERE id_grupo=? AND nr_contrato=?",
                        (situacao, d_iso, g, nr))
        if situacao != "Em aberto":
            continue
        ordem, faixa, rating, perc = faixa_info(c["atraso"])
        a = cart.setdefault((g, c["fundo"], c["convenio"], faixa),
                            {"ordem": ordem, "rating": rating, "qtd": 0, "saldo": 0.0, "vencido": 0.0, "pdd": 0.0})
        a["qtd"] += 1
        a["saldo"] += c["saldo"]
        a["vencido"] += c["vencido"]
        a["pdd"] += c["saldo"] * perc          # PDD sobre o saldo total do contrato, pelo nível de risco

    con.execute("DELETE FROM foto_carteira WHERE data=?", (d_iso,))
    con.execute("DELETE FROM foto_situacao WHERE data=?", (d_iso,))
    con.executemany("INSERT INTO foto_carteira VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    [(d_iso, g, f, cv, fx, a["ordem"], a["rating"], a["qtd"], round(a["saldo"], 2),
                      round(a["vencido"], 2), round(a["pdd"], 2)) for (g, f, cv, fx), a in cart.items()])
    con.executemany("INSERT INTO foto_situacao VALUES (?,?,?,?,?,?,?,?,?,?)",
                    [(d_iso, g, f, cv, s["total"], s["Em aberto"], s["Liquidado"], s["Devolvido/encerrado"],
                      s["liq_dia"], s["novos"]) for (g, f, cv), s in sit.items()])
    con.commit()
