# -*- coding: utf-8 -*-
"""
Atualização automática da carteira DataCob -> banco local -> dashboard + Excel + e-mail.

Modos:
  python sincronizar.py inicial [--desde AAAA-MM-DD] [--lista arquivo.xlsx]
        Lê a base de CPFs/contratos (lista_contratos do config.ini) e os recibos desde
        a data inicial, e consulta cada um. Rodar uma vez, ou quando quiser refazer.
  python sincronizar.py diario
        Busca os recebimentos desde a última execução, consulta os contratos pagos,
        os CPFs/contratos novos da base, e gera a foto do dia, o dashboard, o Excel e o e-mail.
  python sincronizar.py semanal
        Igual ao diário + reconsulta todos os contratos em aberto (rede de segurança).
  python sincronizar.py relatorio
        Só gera dashboard, Excel e e-mail a partir do banco, sem consultar a API.
  python sincronizar.py recibos --de AAAA-MM-DD --ate AAAA-MM-DD
        Relê os recibos de um período (ex.: um período que falhou) e refaz os relatórios.
  python sincronizar.py controle arquivo.xlsx
        Importa os valores de controle (idGrupo, qtdContratos, saldo) para a
        conferência de completude.
  python sincronizar.py demo
        Roda tudo com uma API simulada (sem login) para você ver o resultado.
"""

import argparse
import configparser
import os
import sys
import time
import traceback
from datetime import date, datetime, timedelta

import banco
import relatorios
from datacob_api import DataCob, ErroAPI, dias_entre, lista

PASTA = os.path.dirname(os.path.abspath(__file__))


# ---------------------------------------------------------------------------
class Execucao:
    def __init__(self, con, modo):
        self.con, self.modo = con, modo
        self.novos = self.atualizados = self.erros = 0
        self.alertas = []
        cur = con.execute("INSERT INTO execucoes (modo, inicio, status) VALUES (?,?, 'rodando')",
                          (modo, banco.agora()))
        self.id = cur.lastrowid
        con.commit()

    def log(self, msg):
        linha = f"[{datetime.now():%H:%M:%S}] {msg}"
        print(linha, flush=True)
        with open(os.path.join(PASTA, "logs", f"{date.today():%Y%m%d}.log"), "a", encoding="utf-8") as f:
            f.write(linha + "\n")

    def erro(self, contexto, msg):
        self.erros += 1
        self.con.execute("INSERT INTO erros VALUES (?,?,?,?)", (self.id, banco.agora(), contexto, str(msg)[:500]))
        self.log(f"  ! {contexto}: {msg}")

    def fechar(self, api, status, msg="", periodo=(None, None)):
        self.con.execute("""UPDATE execucoes SET fim=?, periodo_ini=?, periodo_fim=?, chamadas=?,
                            contratos_novos=?, contratos_atualizados=?, erros=?, status=?, mensagem=?
                            WHERE id=?""",
                         (banco.agora(), *(p.isoformat() if p else None for p in periodo),
                          getattr(api, "chamadas", 0), self.novos, self.atualizados, self.erros,
                          status, msg[:1000], self.id))
        self.con.commit()


# ---------------------------------------------------------------------------
def carregar_config():
    cfg = configparser.ConfigParser()
    caminho = os.path.join(PASTA, "config.ini")
    if not os.path.exists(caminho):
        sys.exit("Arquivo config.ini não encontrado. Copie config_exemplo.ini para config.ini e preencha.")
    cfg.read(caminho, encoding="utf-8")
    return cfg


def conectar_api(cfg, ex):
    d = cfg["datacob"]
    senha = os.environ.get("DATACOB_SENHA") or d.get("senha", "")
    if not senha:
        sys.exit("Senha não informada (variável DATACOB_SENHA ou config.ini).")
    api = DataCob(d.get("url", "https://express.datacob.com.br"), d["login"], senha,
                  d.get("empresa", ""), pausa=d.getfloat("pausa_entre_chamadas", 0.15), log=ex.log,
                  apikey_login=d.get("apikey", ""))
    api.autenticar()
    ex.log("Login realizado.")
    return api


def grupos_ativos(cfg, con):
    filtro = [g.strip() for g in cfg["datacob"].get("grupos", "").split(",") if g.strip()]
    ids = [r["id_grupo"] for r in con.execute("SELECT id_grupo FROM grupos")]
    return [g for g in ids if not filtro or str(g) in filtro]


def nr_de(item):
    for k in ("NrContrato", "NumeroContrato", "Numero_Contrato", "NrContratoCliente"):
        if isinstance(item, dict) and item.get(k):
            return str(item[k]).strip()
    return None


# ---------------------------------------------------------------- etapas
def atualizar_grupos_clientes(api, con, ex):
    for g in lista(api.get("/api/parametros/v1/obter-grupos")):
        gid = g.get("Id_Grupo") or g.get("IdGrupo")
        con.execute("INSERT OR REPLACE INTO grupos VALUES (?,?,?)", (gid, g.get("Descricao"), banco.agora()))
        try:
            for c in lista(api.get("/api/parametros/v1/clientes-por-grupo", idGrupo=gid)):
                con.execute("INSERT OR REPLACE INTO clientes VALUES (?,?,?,?,?,?)",
                            (c.get("IdCliente"), gid, c.get("CpfCnpj"), c.get("Razao"),
                             c.get("NomeResumido"), banco.agora()))
        except ErroAPI as e:
            ex.erro(f"clientes do grupo {gid}", e)
    con.commit()
    ex.log(f"Grupos: {con.execute('SELECT COUNT(*) FROM grupos').fetchone()[0]} | "
           f"clientes: {con.execute('SELECT COUNT(*) FROM clientes').fetchone()[0]}")


def descobrir_por_periodo(api, con, ex, grupos, ini, fim):
    """Recebimentos (recibos emitidos), lidos DIA A DIA: grava os pagamentos e devolve
    os contratos que tiveram pagamento, para serem reconsultados.
    Dias que a API não deixou ler por completo ficam pendentes e são relidos na próxima vez."""
    tocados, emissoes = set(), {}
    pend = {(date.fromisoformat(r[0]), r[1]) for r in con.execute("SELECT dia, id_grupo FROM recibos_pendentes")}
    tarefas = sorted({(dia, g) for dia in dias_entre(ini, fim) for g in grupos} | {p for p in pend if p[1] in grupos})
    extras = len([p for p in pend if p[0] < ini and p[1] in grupos])
    ex.log(f"Etapa 1/3 - lendo recibos dia a dia de {ini:%d/%m/%Y} a {fim:%d/%m/%Y}"
           + (f" + {extras} dia(s) pendente(s) de execuções anteriores" if extras else "") + "...")
    total_rec, incompletos = 0, 0
    for n, (dia, gid) in enumerate(tarefas, 1):
        try:
            recs, completo, erro = api.por_dia("/api/pagamento/v1/recibos-emitidos", "dataInicio", "dataFim", dia, idGrupo=gid)
        except ErroAPI as e:
            recs, completo, erro = [], False, str(e)
        for r in recs:
            nrs = [nr_de(c) for c in r.get("Contratos") or []]
            emissao = str(r.get("DataEmissao") or "")[:19] or None
            con.execute("""INSERT OR REPLACE INTO recebimentos
                           (id_recibo, id_grupo, data_pagamento, valor_pago, tipo_pagamento, contratos, cancelado, data_emissao)
                           VALUES (?,?,?,?,?,?,?,?)""",
                        (r.get("IdRecibo"), gid, str(r.get("DataPagamento") or "")[:10],
                         float(r.get("ValorPago") or 0), r.get("TipoPagamento"),
                         ",".join(x for x in nrs if x), 1 if r.get("MotivoCancelamento") else 0, emissao))
            # parcelas pagas pelo recibo (o recibo relido substitui o que havia)
            con.execute("DELETE FROM recibo_parcelas WHERE id_recibo=?", (r.get("IdRecibo"),))
            dp = str(r.get("DataPagamento") or "")[:10]
            canc = 1 if r.get("MotivoCancelamento") else 0
            for c in r.get("Contratos") or []:
                nrc = nr_de(c)
                for p in c.get("Parcelas") or []:
                    f_ = lambda k: float(p.get(k) or 0)
                    con.execute("""INSERT OR REPLACE INTO recibo_parcelas VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                (r.get("IdRecibo"), p.get("IdParcela"), gid, nrc, p.get("Numero"), p.get("Plano"),
                                 str(p.get("DtVencimento") or "")[:10], dp, f_("ValorOriginal"), f_("ValorSaldo"),
                                 f_("ValorAtualizado"), f_("ValorPrincipal"), f_("ValorJuros"), f_("ValorMulta"),
                                 f_("ValorMora"), canc))
            for nr in nrs:
                if nr:
                    ex.novos += banco.registrar_contrato(con, gid, nr, "recibo")
                    k = (gid, nr)
                    # guarda a emissão mais recente de recibo de cada contrato
                    if emissao is None:
                        emissoes[k] = None
                    elif k not in emissoes or (emissoes[k] is not None and emissao > emissoes[k]):
                        emissoes[k] = emissao
        total_rec += len(recs)
        if completo:
            con.execute("DELETE FROM recibos_pendentes WHERE dia=? AND id_grupo=?", (dia.isoformat(), gid))
        else:
            incompletos += 1
            con.execute("INSERT OR REPLACE INTO recibos_pendentes VALUES (?,?,?,?,?)",
                        (dia.isoformat(), gid, len(recs), (erro or "")[:300], banco.agora()))
            ex.erro(f"recibos grupo {gid} {dia:%d/%m/%Y} (lidos {len(recs)}, dia fica pendente)", erro)
        con.commit()
        if recs or not completo:
            ex.log(f"  [{n}/{len(tarefas)}] {dia:%d/%m/%Y}: {len(recs)} recibo(s)" + ("" if completo else " - INCOMPLETO"))
    # Só reconsulta o contrato se algum recibo foi EMITIDO depois da última consulta dele
    # (recibo emitido hoje de pagamento antigo também dispara a reconsulta).
    ultimas = {}
    for k in emissoes:
        r = con.execute("SELECT ultima_consulta, ultimo_erro FROM contratos WHERE id_grupo=? AND nr_contrato=?", k).fetchone()
        ultimas[k] = (r[0] if r else None, r[1] if r else None)
    for k, em in emissoes.items():
        ult, erro = ultimas[k]
        if ult is None or erro is not None or em is None or em >= ult[:19]:
            tocados.add(k)
    ja_atual = len(emissoes) - len(tocados)
    ex.log(f"Recebimentos: {total_rec} recibo(s) de {len(emissoes)} contrato(s); "
           f"{len(tocados)} com recibo emitido após a última consulta serão reconsultados"
           + (f" ({ja_atual} já estavam atualizados)" if ja_atual else "") + "; "
           f"{ex.novos} novo(s) no universo" + (f"; {incompletos} dia(s) incompleto(s) ficam para a próxima execução." if incompletos else "."))
    return tocados


def _norm(txt):
    import unicodedata
    t = unicodedata.normalize("NFKD", str(txt or "")).encode("ascii", "ignore").decode().lower()
    return "".join(ch for ch in t if ch.isalnum())


def ler_tabela(caminho):
    """Lê .xlsx/.xlsm ou .csv (separador ; ou ,) e devolve lista de dicionários."""
    import csv
    if caminho.lower().endswith((".xlsx", ".xlsm")):
        from openpyxl import load_workbook
        ws = load_workbook(caminho, read_only=True, data_only=True).active
        it = ws.iter_rows(values_only=True)
        cab = [_norm(c) for c in next(it)]
        return [dict(zip(cab, r)) for r in it if any(v not in (None, "") for v in r)]
    for enc in ("utf-8-sig", "latin-1"):
        try:
            with open(caminho, encoding=enc) as f:
                amostra = f.read(4096); f.seek(0)
                sep = ";" if amostra.count(";") > amostra.count(",") else ","
                rd = csv.reader(f, delimiter=sep)
                cab = [_norm(c) for c in next(rd)]
                return [dict(zip(cab, r)) for r in rd if any(r)]
        except UnicodeDecodeError:
            continue
    return []


COLS_CONTRATO = ("numerocontrato", "nrcontrato", "contrato", "numerodocontrato", "ccb", "numeroccb")
COLS_GRUPO = ("idgrupo", "grupo", "codgrupo")
COLS_CONVENIO = ("convenio", "nomeconvenio", "convenios", "codconvenio", "codigoconvenio", "nomedoconvenio")
COLS_DOC = ("cpfcnpj", "cpf", "cnpj", "cpfcliente", "cpfdocliente", "documento", "doccliente", "cpfsacado")


def importar_lista(con, ex, caminho, grupo_padrao=None):
    """Inclui no universo os contratos e/ou CPFs de uma planilha (ex.: base de estoque).
    Colunas aceitas: Número Contrato / NrContrato / Contrato / CCB  e/ou  CPF / CNPJ / CpfCnpj / Documento;
    opcionalmente IdGrupo. Com CPF, o robô consulta a pessoa e traz todos os contratos dela."""
    linhas = ler_tabela(caminho)
    if not linhas:
        ex.log(f"Lista {os.path.basename(caminho)} vazia ou ilegível."); return 0
    col_c = next((c for c in COLS_CONTRATO if c in linhas[0]), None)
    col_d = next((c for c in COLS_DOC if c in linhas[0]), None)
    col_g = next((c for c in COLS_GRUPO if c in linhas[0]), None)
    col_l = next((c for c in COLS_CONVENIO if c in linhas[0]), None)
    if not col_c and not col_d:
        ex.erro("lista de contratos", f"nenhuma coluna de contrato ou CPF em {os.path.basename(caminho)} "
                                      f"(colunas: {', '.join(list(linhas[0])[:15])})")
        return 0
    n = novos_c = novos_d = n_conv = 0
    for d in linhas:
        g = d.get(col_g) if col_g else grupo_padrao
        try:
            g = int(float(str(g)))
        except (TypeError, ValueError):
            continue
        conv = banco.limpar_convenio(d.get(col_l)) if col_l else None
        nr = d.get(col_c) if col_c else None
        if nr not in (None, ""):
            nr = str(nr).strip()
            nr = nr[:-2] if nr.endswith(".0") else nr
            novos_c += banco.registrar_contrato(con, g, nr, "lista")
            if conv:
                con.execute("UPDATE contratos SET convenio_base=? WHERE id_grupo=? AND nr_contrato=?", (conv, g, nr))
                n_conv += 1
        doc = banco.normalizar_documento(d.get(col_d)) if col_d else None
        if doc:
            novos_d += banco.registrar_documento(con, g, doc, "lista")
            if nr in (None, ""):
                con.execute("UPDATE documentos SET convenio=? WHERE id_grupo=? AND cpf_cnpj=?", (conv, g, doc))
                n_conv += 1 if conv else 0
        n += 1
    ex.novos += novos_c
    con.commit()
    ex.log(f"Lista {os.path.basename(caminho)}: {n} linha(s); {novos_c} contrato(s) e {novos_d} CPF/CNPJ novo(s)"
           + (f"; convênio informado em {n_conv} linha(s)." if col_l else "; sem coluna Convênio."))
    return n


PARALELO = {"consultas": 4, "horas": 12.0}   # ajustados pelo config.ini [datacob]


def _em_paralelo(ex, chaves, buscar, gravar, rotulo):
    """Faz as consultas à API em paralelo (várias ao mesmo tempo) e grava no banco
    aqui na linha principal, uma por vez (o SQLite não aceita gravação simultânea)."""
    from concurrent.futures import ThreadPoolExecutor, as_completed
    total = len(chaves)
    n = max(1, int(PARALELO["consultas"]))
    inicio = time.time()
    pool = ThreadPoolExecutor(max_workers=n)
    futuros = {pool.submit(buscar, k): k for k in chaves}
    try:
        for i, fut in enumerate(as_completed(futuros), 1):
            k = futuros[fut]
            try:
                gravar(k, fut.result(), None)
            except ErroAPI as e:
                gravar(k, None, e)
            if i % 50 == 0 or i == total:
                ex.con.commit()              # grava no banco a cada 50: interrupção perde no máximo isso
            if i % 100 == 0 or i == total:
                decorrido = time.time() - inicio
                falta = decorrido / i * (total - i)
                ex.log(f"  {i}/{total} ({i / total:.0%}) · {i / max(decorrido, 0.001):.1f} {rotulo}/s · "
                       f"faltam ~{int(falta // 60)} min {int(falta % 60)} s")
    except KeyboardInterrupt:
        # Ctrl+C: salva o que já chegou e cancela as consultas que ainda não começaram
        pool.shutdown(wait=False, cancel_futures=True)
        for fut, k in futuros.items():
            if fut.done() and not fut.cancelled():
                try:
                    gravar(k, fut.result(), None)
                except Exception:
                    pass
        ex.con.commit()
        raise
    pool.shutdown(wait=True)
    ex.con.commit()


def consultar_documentos(api, con, ex, chaves):
    """Consulta por CPF/CNPJ e grava todos os contratos da pessoa. Devolve os contratos gravados."""
    chaves = sorted(chaves)
    gravados = set()
    if not chaves:
        return gravados
    ex.log(f"Etapa 2/3 - consultando {len(chaves)} CPF/CNPJ na API ({PARALELO['consultas']} por vez)...")

    def buscar(k):
        gid, doc = k
        return api.get("/api/negociacao/v1/obter-contrato", idGrupo=gid, cpfCnpj=doc, include="Dados_Auxiliares")

    def gravar(k, resp, erro):
        gid, doc = k
        if erro:
            con.execute("UPDATE documentos SET ultimo_erro=? WHERE id_grupo=? AND cpf_cnpj=?", (str(erro)[:300], gid, doc))
            ex.erro(f"CPF/CNPJ {gid}/{doc[:3]}***", erro)
            return
        qtd = 0
        for base in ([resp] if isinstance(resp, dict) else lista(resp)):
            for c in base.get("Contratos") or []:
                ex.novos += banco.registrar_contrato(con, gid, c.get("Numero_Contrato"), "cpf", doc)
                banco.salvar_consulta_contrato(con, gid, base, c)
                gravados.add((gid, str(c.get("Numero_Contrato")).strip()))
                qtd += 1
        ex.atualizados += qtd
        con.execute("UPDATE documentos SET ultima_consulta=?, qtd_contratos=?, ultimo_erro=? WHERE id_grupo=? AND cpf_cnpj=?",
                    (banco.agora(), qtd, None if qtd else "nenhum contrato encontrado", gid, doc))

    _em_paralelo(ex, chaves, buscar, gravar, "CPFs")
    return gravados


def documentos_alvo(con, todos=False):
    sql = "SELECT id_grupo, cpf_cnpj FROM documentos"
    if not todos:
        sql += " WHERE ultima_consulta IS NULL OR ultimo_erro IS NOT NULL"
    return {(r[0], r[1]) for r in con.execute(sql)}


def importar_lista_config(cfg, con, ex, grupos):
    """Se o config.ini apontar uma base de contratos, importa a cada execução
    (só quando o arquivo mudou desde a última vez)."""
    caminho = cfg["geral"].get("lista_contratos", "").strip().strip('"')
    if not caminho:
        return
    if not os.path.exists(caminho):
        ex.erro("lista de contratos", f"arquivo não encontrado: {caminho} - confira o caminho e o nome em "
                                      f"lista_contratos no config.ini (a base de CPFs NÃO foi usada nesta execução)"); return
    marca = f"{os.path.getmtime(caminho):.0f}"
    con.execute("CREATE TABLE IF NOT EXISTS parametros (chave TEXT PRIMARY KEY, valor TEXT)")
    ant = con.execute("SELECT valor FROM parametros WHERE chave='lista_mtime'").fetchone()
    if ant and ant[0] == marca:
        return
    padrao = cfg["geral"].get("grupo_padrao_lista", "").strip() or (str(grupos[0]) if len(grupos) == 1 else None)
    importar_lista(con, ex, caminho, padrao)
    con.execute("INSERT OR REPLACE INTO parametros VALUES ('lista_mtime', ?)", (marca,))
    con.commit()


def consultar_contratos(api, con, ex, chaves):
    chaves = sorted(chaves)
    ex.log(f"Etapa 3/3 - consultando {len(chaves)} contrato(s) na API ({PARALELO['consultas']} por vez)...")
    if not chaves:
        return

    def buscar(k):
        gid, nr = k
        return api.get("/api/negociacao/v1/obter-contrato", idGrupo=gid, numeroContrato=nr, include="Dados_Auxiliares")

    def gravar(k, resp, erro):
        gid, nr = k
        if erro:
            con.execute("UPDATE contratos SET ultimo_erro=? WHERE id_grupo=? AND nr_contrato=?", (str(erro)[:300], gid, nr))
            ex.erro(f"contrato {gid}/{nr}", erro)
            return
        achou = False
        for base in ([resp] if isinstance(resp, dict) else lista(resp)):
            for c in base.get("Contratos") or []:
                banco.salvar_consulta_contrato(con, gid, base, c)
                achou = True
        if achou:
            ex.atualizados += 1
        else:
            con.execute("UPDATE contratos SET ultimo_erro='não encontrado na consulta', ultima_consulta=? "
                        "WHERE id_grupo=? AND nr_contrato=?", (banco.agora(), gid, nr))

    _em_paralelo(ex, chaves, buscar, gravar, "contratos")


def consultados_recentemente(con, tabela, horas):
    """Chaves consultadas com sucesso nas últimas N horas (para retomar sem repetir)."""
    limite = (datetime.now() - timedelta(hours=horas)).isoformat(timespec="seconds")
    col = "cpf_cnpj" if tabela == "documentos" else "nr_contrato"
    return {(r[0], r[1]) for r in con.execute(
        f"SELECT id_grupo, {col} FROM {tabela} WHERE ultimo_erro IS NULL AND ultima_consulta >= ?", (limite,))}


def pendentes(con):
    """Contratos do universo nunca consultados ou que falharam na última vez."""
    return {(r[0], r[1]) for r in con.execute(
        "SELECT id_grupo, nr_contrato FROM contratos WHERE ultima_consulta IS NULL OR ultimo_erro IS NOT NULL")}


def conferir_completude(con, ex):
    """Gera alertas: contratos sem consulta, valores de controle divergentes, queda brusca."""
    al = []
    n = con.execute("SELECT COUNT(*) FROM contratos WHERE ultima_consulta IS NULL OR ultimo_erro IS NOT NULL").fetchone()[0]
    if n:
        al.append(f"{n} contrato(s) do universo sem consulta válida (ver aba Alertas do Excel).")
    nd = con.execute("SELECT COUNT(*) FROM documentos WHERE ultimo_erro IS NOT NULL").fetchone()[0]
    if nd:
        al.append(f"{nd} CPF/CNPJ da base sem contrato encontrado ou com erro na consulta (ver aba Alertas do Excel).")
    for r in con.execute("""SELECT ct.id_grupo, ct.qtd_contratos_esperada esp, ct.saldo_esperado sesp,
                                   COUNT(DISTINCT c.nr_contrato) qtd,
                                   (SELECT COALESCE(SUM(vl_saldo),0) FROM parcelas p WHERE p.id_grupo=ct.id_grupo) saldo
                            FROM controle ct LEFT JOIN contratos c ON c.id_grupo=ct.id_grupo AND c.aberto=1
                            GROUP BY ct.id_grupo"""):
        if r["esp"] and r["qtd"] < r["esp"]:
            al.append(f"Grupo {r['id_grupo']}: {r['qtd']} contratos em aberto no robô x {r['esp']} no controle.")
        if r["sesp"] and abs(r["saldo"] - r["sesp"]) > max(1.0, 0.005 * r["sesp"]):
            al.append(f"Grupo {r['id_grupo']}: saldo R$ {r['saldo']:,.2f} x R$ {r['sesp']:,.2f} no controle.")
    datas = [r[0] for r in con.execute("SELECT DISTINCT data FROM foto_situacao ORDER BY data DESC LIMIT 2")]
    if len(datas) == 2:
        s = {d: con.execute("SELECT SUM(em_aberto) FROM foto_situacao WHERE data=?", (d,)).fetchone()[0] or 0
             for d in datas}
        if s[datas[1]] and s[datas[0]] < 0.9 * s[datas[1]]:
            al.append(f"Queda de {1 - s[datas[0]] / s[datas[1]]:.0%} na quantidade de contratos em aberto "
                      f"de {datas[1]} para {datas[0]} - conferir antes de usar os números.")
    if ex.erros:
        al.append(f"{ex.erros} erro(s) de consulta nesta execução (ver logs).")
    ex.alertas = al
    for a in al:
        ex.log("ALERTA: " + a)
    return al


def importar_controle(con, caminho):
    from openpyxl import load_workbook
    ws = load_workbook(caminho, read_only=True, data_only=True).active
    it = ws.iter_rows(values_only=True)
    cab = [str(c or "").strip().lower() for c in next(it)]
    for r in it:
        d = dict(zip(cab, r))
        if d.get("idgrupo"):
            con.execute("INSERT OR REPLACE INTO controle VALUES (?,?,?,?,?)",
                        (int(d["idgrupo"]), d.get("qtdcontratos"), d.get("saldo"),
                         os.path.basename(caminho), banco.agora()))
    con.commit()
    print("Controle importado.")


# ---------------------------------------------------------------------------
def ultimo_periodo(con):
    r = con.execute("SELECT MAX(periodo_fim) FROM execucoes WHERE status='ok' AND periodo_fim IS NOT NULL").fetchone()[0]
    return date.fromisoformat(r) if r else None


def aplicar_regras(cfg):
    r = cfg["regras"] if cfg.has_section("regras") else {}
    banco.REGRAS["status_em_aberto"] = [x.strip() for x in str(r.get("status_em_aberto", "")).split(",") if x.strip()]
    banco.REGRAS["status_excluidos"] = [x.strip() for x in str(r.get("status_excluidos", "D")).split(",") if x.strip()]
    banco.CONVENIO["campo"] = cfg.get("convenio", "campo_auxiliar", fallback="")
    PARALELO["consultas"] = cfg.getint("datacob", "consultas_simultaneas", fallback=4)
    PARALELO["horas"] = cfg.getfloat("datacob", "reconsultar_apos_horas", fallback=12)
    banco.PDD = dict(banco.PDD_PADRAO)
    if cfg.has_section("pdd"):
        for chave in banco.PDD_PADRAO:
            v = cfg.get("pdd", chave, fallback="").strip().replace(",", ".")
            if v:
                banco.PDD[chave] = float(v)
    banco.REGRAS["incluir_contratos_fechados"] = str(r.get("incluir_contratos_fechados", "nao")).lower() in ("sim", "s", "1", "true")


def rodar(modo, args, cfg, api=None, banco_arq=None):
    os.makedirs(os.path.join(PASTA, "logs"), exist_ok=True)
    aplicar_regras(cfg)
    con = banco.conectar(banco_arq or os.path.join(PASTA, cfg["geral"].get("banco", "carteira.db")))
    ex = Execucao(con, modo)
    periodo = (None, None)
    try:
        if modo == "recibos":
            api = api or conectar_api(cfg, ex)
            atualizar_grupos_clientes(api, con, ex)
            de = date.fromisoformat(args.de)
            ate = date.fromisoformat(args.ate) if args.ate else de
            descobrir_por_periodo(api, con, ex, grupos_ativos(cfg, con), de, ate)
        elif modo != "relatorio":
            api = api or conectar_api(cfg, ex)
            atualizar_grupos_clientes(api, con, ex)
            grupos = grupos_ativos(cfg, con)
            hoje = date.today()
            if modo == "inicial":
                ini = date.fromisoformat(args.desde or cfg["geral"].get("desde", "2020-01-01"))
                ult = ultimo_periodo(con)
                if ult and not args.desde and ult - timedelta(days=2) > ini:
                    ex.log(f"Recibos até {ult:%d/%m/%Y} já lidos em execução anterior; lendo a partir de "
                           f"{ult - timedelta(days=2):%d/%m/%Y} (use --desde para forçar outra data).")
                    ini = ult - timedelta(days=2)
                tocados = descobrir_por_periodo(api, con, ex, grupos, ini, hoje)
                importar_lista_config(cfg, con, ex, grupos)
                if args.lista:
                    importar_lista(con, ex, args.lista, str(grupos[0]) if len(grupos) == 1 else None)
                alvo = tocados | pendentes(con)
            else:
                ult = ultimo_periodo(con)
                if not ult:
                    raise RuntimeError("Nenhuma carga inicial concluída. Rode primeiro: sincronizar.py inicial")
                ini = ult - timedelta(days=2)          # sobreposição de 2 dias por segurança
                tocados = descobrir_por_periodo(api, con, ex, grupos, ini, hoje)
                importar_lista_config(cfg, con, ex, grupos)
                alvo = tocados | pendentes(con)
                if modo == "semanal":
                    alvo |= {(r[0], r[1]) for r in con.execute(
                        "SELECT id_grupo, nr_contrato FROM contratos WHERE aberto=1 "
                        "OR EXISTS (SELECT 1 FROM parcelas p WHERE p.id_grupo=contratos.id_grupo "
                        "AND p.nr_contrato=contratos.nr_contrato AND p.vl_saldo>0)")}
            # CPFs: na carga inicial e no semanal, todos (pega contratos novos da mesma pessoa);
            # no diário, só os novos ou que falharam
            docs = documentos_alvo(con, todos=modo in ("inicial", "semanal"))
            docs = {k for k in docs if not grupos or k[0] in grupos}
            if modo in ("inicial", "semanal") and PARALELO["horas"] > 0:
                recentes_d = consultados_recentemente(con, "documentos", PARALELO["horas"])
                pulados = len(docs & recentes_d)
                docs -= recentes_d
                recentes_c = consultados_recentemente(con, "contratos", PARALELO["horas"])
                pulados_c = len(alvo & recentes_c)
                alvo -= recentes_c
                if pulados or pulados_c:
                    ex.log(f"Retomando: {pulados} CPF(s) e {pulados_c} contrato(s) já consultados nas últimas "
                           f"{PARALELO['horas']:g} h foram pulados (reconsultar_apos_horas no config.ini).")
            ja = consultar_documentos(api, con, ex, docs)
            if grupos:
                alvo = {k for k in alvo if k[0] in grupos}
            consultar_contratos(api, con, ex, alvo - ja)
            periodo = (ini, hoje)

        banco.aplicar_convenio_base(con)
        com_conv = con.execute("SELECT COUNT(*) FROM contratos WHERE COALESCE(convenio_base, convenio) IS NOT NULL").fetchone()[0]
        total_c = con.execute("SELECT COUNT(*) FROM contratos WHERE ultima_consulta IS NOT NULL").fetchone()[0]
        campos = [r[0] for r in con.execute("SELECT nome FROM campos_auxiliares ORDER BY qtd DESC LIMIT 15")]
        ex.log(f"Convênio identificado em {com_conv} de {total_c} contrato(s). "
               f"Campos dos dados auxiliares: {', '.join(campos) if campos else '(nenhum)'}")
        ex.log("Gerando a foto do dia, o dashboard, o Excel e o e-mail...")
        banco.gerar_foto(con)
        alertas = conferir_completude(con, ex)
        saidas = relatorios.gerar_tudo(con, cfg, alertas, ex.log, PASTA,
                                       modo="semanal" if modo == "semanal" else "diario")
        ex.fechar(api, "ok", f"{len(alertas)} alerta(s)", periodo)
        ex.log(f"Concluído. Arquivos em: {saidas['pasta']}")
    except KeyboardInterrupt:
        con.commit()
        ex.fechar(api, "interrompida", "interrompida pelo usuário (Ctrl+C)", periodo)
        ex.log("INTERROMPIDO pelo usuário. Tudo o que já foi consultado está salvo no banco.")
        ex.log("Para continuar, rode o mesmo .bat de novo: o que foi consultado nas últimas "
               f"{PARALELO['horas']:g} h será pulado.")
        raise SystemExit(2)
    except Exception as e:
        ex.fechar(api, "falhou", str(e), periodo)
        ex.log("FALHOU: " + str(e))
        ex.log(traceback.format_exc())
        relatorios.avisar_falha(cfg, str(e), ex.log)
        raise SystemExit(1)
    finally:
        con.close()


def _tratar_sinal_de_parada():
    """A Central de Robôs para o robô enviando CTRL_BREAK (Windows) ou SIGTERM:
    tratamos como Ctrl+C, para salvar o que já foi consultado e marcar como interrompida."""
    import signal
    def parar(*_):
        raise KeyboardInterrupt
    for nome in ("SIGBREAK", "SIGTERM"):
        if hasattr(signal, nome):
            try:
                signal.signal(getattr(signal, nome), parar)
            except (ValueError, OSError):
                pass


def _normalizar_args(av):
    """Aceita as datas digitadas de forma livre no painel: "2026-01-01 ate 2026-12-07", "de 2026-01-01 até ...",
    "01/01/2026 a 07/12/2026" ou só as duas datas. Converte para --de / --ate (AAAA-MM-DD)."""
    import re as _re
    def data(t):
        m = _re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", t)
        return f"{m[3]}-{m[2]}-{m[1]}" if m else t
    out, soltas = [], []
    for t in av:
        tl = t.strip().lower()
        if tl in ("de", "ate", "até", "a"):
            continue
        if _re.fullmatch(r"\d{4}-\d{2}-\d{2}|\d{2}/\d{2}/\d{4}", t.strip()) and (not out or out[-1] not in ("--de", "--ate", "--desde")):
            soltas.append(data(t.strip()))
            continue
        out.append(data(t.strip()) if out and out[-1] in ("--de", "--ate", "--desde") else t)
    if soltas:
        if "--de" not in out:
            out += ["--de", soltas.pop(0)]
        if soltas and "--ate" not in out:
            out += ["--ate", soltas.pop(0)]
    return out


def main():
    _tratar_sinal_de_parada()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("modo", choices=["inicial", "diario", "semanal", "relatorio", "controle", "recibos", "demo"])
    ap.add_argument("--de", help="modo recibos: primeiro dia a reler (AAAA-MM-DD)")
    ap.add_argument("--ate", help="modo recibos: último dia a reler (AAAA-MM-DD)")
    ap.add_argument("arquivo", nargs="?", help="arquivo de controle (modo controle)")
    ap.add_argument("--desde", help="data inicial da varredura (modo inicial)")
    ap.add_argument("--lista", help="planilha extra com idGrupo e numeroContrato (modo inicial)")
    args = ap.parse_args(_normalizar_args(sys.argv[1:]))

    if args.modo == "demo":
        import demo
        demo.executar(PASTA)
        return
    cfg = carregar_config()
    if args.modo == "recibos" and not args.de:
        sys.exit("Informe o período: sincronizar.py recibos --de 2026-09-08 --ate 2026-09-14")
    if args.modo == "controle":
        if not args.arquivo:
            sys.exit("Informe o arquivo: sincronizar.py controle controle.xlsx")
        importar_controle(banco.conectar(os.path.join(PASTA, cfg["geral"].get("banco", "carteira.db"))),
                          args.arquivo)
        return
    rodar(args.modo, args, cfg)


if __name__ == "__main__":
    main()
