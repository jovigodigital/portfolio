# -*- coding: utf-8 -*-
"""
Central de Robôs - orquestrador
--------------------------------
Um único programa que:
  * mantém o cadastro dos robôs (robos.json);
  * dispara cada robô nos dias e horários configurados (e recupera execução perdida no mesmo dia);
  * permite executar / parar / encadear robôs;
  * guarda histórico e logs de cada execução (painel.db + pasta logs);
  * serve o painel em http://localhost:8765 (só neste computador).

Uso:  python orquestrador.py            (ou iniciar_central.bat)
Só usa a biblioteca padrão do Python.
"""

import json
import os
import re
import signal
import sqlite3
import subprocess
import sys
import threading
import time
import traceback
import urllib.parse
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PASTA = os.path.dirname(os.path.abspath(__file__))
ARQ_ROBOS = os.path.join(PASTA, "robos.json")
ARQ_DB = os.path.join(PASTA, "painel.db")
PASTA_LOGS = os.path.join(PASTA, "logs")
PORTA = int(os.environ.get("CENTRAL_PORTA", "8765"))
WINDOWS = os.name == "nt"
DIAS = ["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]
TOLERANCIA_MIN = 5          # atraso aceito para disparar um horário (se "recuperar" estiver desligado)

_trava = threading.RLock()
_rodando = {}               # id do robô -> {"proc", "exec_id", "inicio", "log", "origem"}
_fila = []                  # [(id, args, origem)] aguardando o grupo liberar


def agora():
    return datetime.now().replace(microsecond=0)


def log_central(msg):
    linha = f"[{agora():%d/%m %H:%M:%S}] {msg}"
    print(linha, flush=True)
    os.makedirs(PASTA_LOGS, exist_ok=True)
    with open(os.path.join(PASTA_LOGS, "central.log"), "a", encoding="utf-8") as f:
        f.write(linha + "\n")


# ============================================================ banco do painel
def db():
    con = sqlite3.connect(ARQ_DB, timeout=30)
    con.row_factory = sqlite3.Row
    con.executescript("""
        CREATE TABLE IF NOT EXISTS execucoes (
            id INTEGER PRIMARY KEY AUTOINCREMENT, robo TEXT, inicio TEXT, fim TEXT, status TEXT,
            origem TEXT, argumentos TEXT, codigo INTEGER, log TEXT);
        CREATE INDEX IF NOT EXISTS ix_exec_robo ON execucoes(robo, id);
        CREATE TABLE IF NOT EXISTS disparos (robo TEXT, horario TEXT, PRIMARY KEY (robo, horario));
    """)
    return con


# ============================================================ cadastro de robôs
ROBOS_PADRAO = [
    {"id": "datacob_diario", "nome": "DataCob – Atualização diária",
     "descricao": "Lê os recibos, atualiza os contratos que mudaram e gera dashboard, Excel e e-mail da posição.",
     "pasta": "../01-integracao-api-datacob", "comando": "sincronizar.py diario", "config": "config.ini",
     "grupo": "datacob", "ativo": True, "recuperar_perdida": True,
     "agenda": [{"dias": [0, 1, 2, 3, 4], "hora": "07:10"}], "depois_de": [],
     "saidas": [{"nome": "Painel da carteira", "arquivo": "saida/dashboard_atual.html"}]},
    {"id": "datacob_semanal", "nome": "DataCob – Resumo semanal",
     "descricao": "Varre todos os CPFs da base, reconsulta os contratos em aberto e gera o resumo semanal.",
     "pasta": "../01-integracao-api-datacob", "comando": "sincronizar.py semanal", "config": "config.ini",
     "grupo": "datacob", "ativo": True, "recuperar_perdida": True,
     "agenda": [{"dias": [0], "hora": "10:00"}], "depois_de": [],
     "saidas": [{"nome": "Painel da carteira", "arquivo": "saida/dashboard_atual.html"}]},
    {"id": "datacob_reler_recibos", "nome": "DataCob – Reler recibos de um período",
     "descricao": "Execução manual. Informe em 'argumentos': --de AAAA-MM-DD --ate AAAA-MM-DD",
     "pasta": "../01-integracao-api-datacob", "comando": "sincronizar.py recibos", "config": "config.ini",
     "grupo": "datacob", "ativo": True, "recuperar_perdida": False, "agenda": [], "depois_de": [],
     "pedir_argumentos": True, "saidas": []},
]


def carregar_robos():
    if not os.path.exists(ARQ_ROBOS):
        salvar_robos(ROBOS_PADRAO)
    with open(ARQ_ROBOS, encoding="utf-8") as f:
        robos = json.load(f)
    # "agenda_desde": horários anteriores a este momento nunca são recuperados
    # (evita disparar ao instalar a Central no meio do dia ou ao mudar um horário para antes de agora)
    if any(not r.get("agenda_desde") for r in robos):
        for r in robos:
            r.setdefault("agenda_desde", agora().isoformat())
        salvar_robos(robos)
    return robos


def salvar_robos(robos):
    tmp = ARQ_ROBOS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(robos, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ARQ_ROBOS)


def robo_por_id(rid):
    return next((r for r in carregar_robos() if r["id"] == rid), None)


def pasta_do_robo(r):
    p = r.get("pasta") or "."
    return os.path.normpath(p if os.path.isabs(p) else os.path.join(PASTA, p))


# ============================================================ agenda
def proximos_horarios(r, a_partir=None, dias=8):
    """Horários agendados do robô a partir de um momento (ordenados)."""
    a_partir = a_partir or agora()
    out = []
    for item in r.get("agenda") or []:
        try:
            h, m = [int(x) for x in str(item.get("hora", "")).split(":")[:2]]
        except ValueError:
            continue
        for d in range(-1, dias):
            dia = (a_partir + timedelta(days=d)).date()
            if dia.weekday() in (item.get("dias") or []):
                out.append(datetime(dia.year, dia.month, dia.day, h, m))
    return sorted(out)


def proxima_execucao(r):
    if not r.get("ativo", True):
        return None
    n = agora()
    futuros = [x for x in proximos_horarios(r) if x > n]
    return futuros[0] if futuros else None


def verificar_agenda():
    """Dispara os horários vencidos ainda não disparados."""
    n = agora()
    con = db()
    try:
        for r in carregar_robos():
            if not r.get("ativo", True):
                continue
            desde = datetime.fromisoformat(r.get("agenda_desde") or n.isoformat())
            for h in proximos_horarios(r, n, dias=1):
                if h > n or h < desde - timedelta(minutes=TOLERANCIA_MIN):
                    continue
                atraso = (n - h).total_seconds() / 60
                mesmo_dia = h.date() == n.date()
                if not (atraso <= TOLERANCIA_MIN or (r.get("recuperar_perdida", True) and mesmo_dia)):
                    continue
                chave = h.strftime("%Y-%m-%dT%H:%M")
                ja = con.execute("SELECT 1 FROM disparos WHERE robo=? AND horario=?", (r["id"], chave)).fetchone()
                if ja:
                    continue
                con.execute("INSERT INTO disparos VALUES (?,?)", (r["id"], chave))
                con.commit()
                origem = "agenda" if atraso <= TOLERANCIA_MIN else f"agenda (recuperada, horário {h:%H:%M})"
                solicitar(r["id"], "", origem)
    finally:
        con.close()


# ============================================================ execução
def _comando(r, args_extra):
    pasta = pasta_do_robo(r)
    partes = [p for p in re.split(r"\s+", (r.get("comando") or "").strip()) if p]
    if args_extra:
        partes += [p for p in re.split(r"\s+", args_extra.strip()) if p]
    if not partes:
        raise ValueError("Robô sem comando configurado.")
    if partes[0].lower().endswith((".bat", ".cmd")):
        return ["cmd", "/c"] + partes, pasta
    if partes[0].lower().endswith(".py"):
        py = sys.executable
        if WINDOWS and py.lower().endswith("pythonw.exe"):
            py = py[:-5] + ".exe"            # robôs rodam com python.exe (sem janela, ver creationflags)
        return [py, "-u"] + partes, pasta
    return partes, pasta


def grupo_ocupado(r):
    g = r.get("grupo")
    if not g:
        return False
    for rid in _rodando:
        outro = robo_por_id(rid)
        if outro and outro.get("grupo") == g:
            return True
    return False


def solicitar(rid, args="", origem="manual"):
    """Executa já, ou coloca na fila se o robô (ou outro do mesmo grupo) estiver rodando."""
    with _trava:
        r = robo_por_id(rid)
        if not r:
            return False, "Robô não encontrado."
        if rid in _rodando or grupo_ocupado(r):
            if any(f[0] == rid for f in _fila):
                return False, "Já está na fila."
            _fila.append((rid, args, origem))
            log_central(f"{r['nome']}: na fila ({origem}) - aguardando outro robô do grupo terminar")
            return True, "Na fila: começa assim que o robô do mesmo grupo terminar."
        return _iniciar(r, args, origem)


def args_das_opcoes(r, selecionados=None):
    """Argumento das caixas de seleção do robô (ex.: --tipos-baixa repasse,quitacao).
    selecionados=None usa o padrão salvo (agendamentos e execuções em sequência). Tudo marcado = sem filtro."""
    o = r.get("opcoes")
    if not o:
        return ""
    todos = [i[0] for i in o.get("itens", [])]
    sel = [i for i in (o.get("padrao") or todos if selecionados is None else selecionados) if i in todos]
    if not sel:
        raise ValueError("Marque ao menos uma opção.")
    if set(sel) == set(todos):
        return ""
    return f"{o['argumento']} {','.join(sel)}"


def _iniciar(r, args, origem):
    if not args and r.get("opcoes") and not origem.startswith("manual"):
        try:
            args = args_das_opcoes(r)          # agendamento / em sequência: vale o padrão salvo
        except ValueError as e:
            return False, str(e)
    try:
        cmd, pasta = _comando(r, args)
    except ValueError as e:
        return False, str(e)
    if not os.path.isdir(pasta):
        return False, f"Pasta do robô não encontrada: {pasta}"
    os.makedirs(os.path.join(PASTA_LOGS, r["id"]), exist_ok=True)
    caminho_log = os.path.join(PASTA_LOGS, r["id"], f"{agora():%Y%m%d_%H%M%S}.log")
    con = db()
    cur = con.execute("INSERT INTO execucoes (robo, inicio, status, origem, argumentos, log) VALUES (?,?,?,?,?,?)",
                      (r["id"], agora().isoformat(), "rodando", origem, args, caminho_log))
    exec_id = cur.lastrowid
    con.commit(); con.close()
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    flags = 0
    if WINDOWS:
        flags = subprocess.CREATE_NEW_PROCESS_GROUP | 0x08000000   # CREATE_NO_WINDOW
    arq = open(caminho_log, "w", encoding="utf-8")
    arq.write(f"# {r['nome']} - iniciado em {agora():%d/%m/%Y %H:%M:%S} ({origem})\n# comando: {' '.join(cmd)}\n\n")
    arq.flush()
    try:
        proc = subprocess.Popen(cmd, cwd=pasta, stdout=arq, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                env=env, creationflags=flags)
    except OSError as e:
        arq.close()
        _finalizar(exec_id, "falhou", -1)
        return False, f"Não foi possível iniciar: {e}"
    _rodando[r["id"]] = {"proc": proc, "exec_id": exec_id, "inicio": agora(), "log": caminho_log,
                         "origem": origem, "arq": arq, "parando": False}
    log_central(f"{r['nome']}: iniciado ({origem})")
    threading.Thread(target=_acompanhar, args=(r["id"],), daemon=True).start()
    return True, "Iniciado."


def _acompanhar(rid):
    info = _rodando.get(rid)
    if not info:
        return
    r = robo_por_id(rid) or {"nome": rid}
    limite_h = float(r.get("limite_horas") or 6)
    proc = info["proc"]
    while proc.poll() is None:
        if agora() - info["inicio"] > timedelta(hours=limite_h):
            log_central(f"{r['nome']}: passou do limite de {limite_h:g} h - interrompendo")
            parar(rid, motivo="limite de tempo")
            break
        time.sleep(2)
    codigo = proc.wait()
    info["arq"].close()
    if info.get("parando"):
        status = "interrompida"
    else:
        status = {0: "ok", 2: "interrompida"}.get(codigo, "falhou")
    _finalizar(info["exec_id"], status, codigo)
    with _trava:
        _rodando.pop(rid, None)
    log_central(f"{r['nome']}: terminou - {status} (código {codigo})")
    # encadeamento: robôs configurados para rodar depois deste
    if status == "ok":
        for outro in carregar_robos():
            if rid in (outro.get("depois_de") or []) and outro.get("ativo", True):
                solicitar(outro["id"], "", f"depois de {r['nome']}")
    _processar_fila()


def _processar_fila():
    with _trava:
        for item in list(_fila):
            rid, args, origem = item
            r = robo_por_id(rid)
            if not r:
                _fila.remove(item); continue
            if rid not in _rodando and not grupo_ocupado(r):
                _fila.remove(item)
                _iniciar(r, args, origem)


def _finalizar(exec_id, status, codigo):
    con = db()
    con.execute("UPDATE execucoes SET fim=?, status=?, codigo=? WHERE id=?", (agora().isoformat(), status, codigo, exec_id))
    con.commit(); con.close()


def parar(rid, motivo="pelo painel"):
    with _trava:
        info = _rodando.get(rid)
        if not info:
            if any(f[0] == rid for f in _fila):
                _fila[:] = [f for f in _fila if f[0] != rid]
                return True, "Removido da fila."
            return False, "O robô não está rodando."
        info["parando"] = True
    proc = info["proc"]
    log_central(f"{rid}: parada solicitada ({motivo})")
    try:     # parada organizada: o robô salva o que já fez (equivale ao Ctrl+C)
        proc.send_signal(signal.CTRL_BREAK_EVENT if WINDOWS else signal.SIGINT)
    except Exception:
        pass

    def forcar():
        try:
            proc.wait(timeout=90)
        except subprocess.TimeoutExpired:
            log_central(f"{rid}: não parou em 90 s - encerrando à força")
            proc.kill()
    threading.Thread(target=forcar, daemon=True).start()
    return True, "Parando: o robô salva o que já fez e encerra em instantes."


# ============================================================ config.ini (preservando comentários)
SECRETO = re.compile(r"senha|password|token", re.I)


def ler_config(caminho):
    """Lê o .ini mantendo a ordem e os comentários (usados como ajuda no painel)."""
    secoes, atual, ajuda = [], None, []
    with open(caminho, encoding="utf-8") as f:
        for linha in f:
            t = linha.strip()
            if t.startswith("[") and t.endswith("]"):
                atual = {"secao": t[1:-1], "itens": []}
                secoes.append(atual); ajuda = []
            elif t.startswith((";", "#")):
                ajuda.append(t.lstrip(";#").strip())
            elif "=" in t and atual is not None:
                k, v = t.split("=", 1)
                k, v = k.strip(), v.strip()
                segredo = bool(SECRETO.search(k))
                atual["itens"].append({"chave": k, "valor": "" if segredo else v, "segredo": segredo,
                                       "definido": bool(v), "ajuda": " ".join(ajuda)})
                ajuda = []
            elif not t:
                ajuda = []
    return secoes


def gravar_config(caminho, valores):
    """valores: {"secao": {"chave": "novo valor"}}. Só altera as linhas dessas chaves.
    Campos secretos em branco mantêm o valor atual."""
    with open(caminho, encoding="utf-8") as f:
        linhas = f.readlines()
    atual, feitos = None, set()
    for i, linha in enumerate(linhas):
        t = linha.strip()
        if t.startswith("[") and t.endswith("]"):
            atual = t[1:-1]; continue
        if atual in valores and "=" in t and not t.startswith((";", "#")):
            k = t.split("=", 1)[0].strip()
            if k in valores[atual]:
                novo = str(valores[atual][k]).replace("\n", " ").strip()
                if SECRETO.search(k) and not novo:
                    feitos.add((atual, k)); continue
                linhas[i] = f"{k} = {novo}\n"
                feitos.add((atual, k))
    # chaves que não existiam: acrescenta no fim da seção (ou cria a seção)
    for sec, itens in valores.items():
        faltam = [(k, v) for k, v in itens.items() if (sec, k) not in feitos and str(v).strip()]
        if not faltam:
            continue
        pos = None
        for i, linha in enumerate(linhas):
            if linha.strip() == f"[{sec}]":
                pos = i + 1
                while pos < len(linhas) and not linhas[pos].strip().startswith("["):
                    pos += 1
        novas = [f"{k} = {v}\n" for k, v in faltam]
        if pos is None:
            linhas += ["\n", f"[{sec}]\n"] + novas
        else:
            linhas[pos:pos] = novas
    tmp = caminho + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.writelines(linhas)
    if os.path.exists(caminho):
        bkp = caminho + ".bak"
        try:
            with open(caminho, encoding="utf-8") as a, open(bkp, "w", encoding="utf-8") as b:
                b.write(a.read())
        except OSError:
            pass
    os.replace(tmp, caminho)


# ============================================================ estado para o painel
def ultima_exec(con, rid):
    r = con.execute("SELECT * FROM execucoes WHERE robo=? ORDER BY id DESC LIMIT 1", (rid,)).fetchone()
    return dict(r) if r else None


def ultima_linha_log(caminho, n=1):
    try:
        with open(caminho, "rb") as f:
            f.seek(0, 2); tam = f.tell(); f.seek(max(0, tam - 4000))
            linhas = f.read().decode("utf-8", "replace").splitlines()
        linhas = [l for l in linhas if l.strip() and not l.startswith("#")]
        return linhas[-n:] if linhas else []
    except OSError:
        return []


def estado():
    con = db()
    try:
        robos = []
        for r in carregar_robos():
            info = _rodando.get(r["id"])
            ult = ultima_exec(con, r["id"])
            prox = proxima_execucao(r)
            item = dict(r)
            item.update({
                "rodando": bool(info),
                "na_fila": any(f[0] == r["id"] for f in _fila),
                "rodando_desde": info["inicio"].isoformat() if info else None,
                "ultima_linha": ultima_linha_log(info["log"])[-1:] if info else [],
                "ultima": ult, "proxima": prox.isoformat() if prox else None,
                "pasta_absoluta": pasta_do_robo(r),
                "pasta_existe": os.path.isdir(pasta_do_robo(r)),
                "tem_config": bool(r.get("config")) and os.path.exists(os.path.join(pasta_do_robo(r), r["config"])),
            })
            robos.append(item)
        return {"agora": agora().isoformat(), "robos": robos, "dias": DIAS}
    finally:
        con.close()


# ============================================================ servidor HTTP
class Painel(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _json(self, obj, status=200):
        corpo = json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(corpo)))
        self.end_headers()
        self.wfile.write(corpo)

    def _arquivo(self, caminho, tipo=None):
        if not os.path.isfile(caminho):
            return self._json({"erro": "Arquivo não encontrado."}, 404)
        ext = os.path.splitext(caminho)[1].lower()
        tipo = tipo or {".html": "text/html; charset=utf-8", ".png": "image/png", ".csv": "text/csv; charset=utf-8",
                        ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        ".log": "text/plain; charset=utf-8"}.get(ext, "application/octet-stream")
        with open(caminho, "rb") as f:
            dados = f.read()
        self.send_response(200)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(dados)))
        if ext in (".xlsx", ".csv"):
            self.send_header("Content-Disposition", f'attachment; filename="{os.path.basename(caminho)}"')
        self.end_headers()
        self.wfile.write(dados)

    def _corpo(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n).decode("utf-8") or "{}") if n else {}

    def do_GET(self):
        url = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(url.query)
        partes = [urllib.parse.unquote(p) for p in url.path.strip("/").split("/") if p]
        try:
            if not partes:
                return self._arquivo(os.path.join(PASTA, "painel.html"))
            if partes == ["api", "estado"]:
                return self._json(estado())
            if partes[:2] == ["api", "historico"]:
                con = db()
                rid = q.get("robo", [None])[0]
                sql = "SELECT * FROM execucoes" + (" WHERE robo=?" if rid else "") + " ORDER BY id DESC LIMIT 100"
                linhas = [dict(x) for x in con.execute(sql, (rid,) if rid else ())]
                con.close()
                return self._json(linhas)
            if partes[:2] == ["api", "log"]:
                con = db()
                ex = q.get("exec", [None])[0]
                row = con.execute("SELECT log FROM execucoes WHERE id=?", (ex,)).fetchone() if ex else \
                    con.execute("SELECT log FROM execucoes WHERE robo=? ORDER BY id DESC LIMIT 1", (partes[2],)).fetchone()
                con.close()
                linhas = ultima_linha_log(row["log"], 400) if row else []
                return self._json({"linhas": linhas})
            if partes[:2] == ["api", "config"]:
                r = robo_por_id(partes[2])
                cam = os.path.join(pasta_do_robo(r), r.get("config") or "") if r else ""
                if not r or not r.get("config") or not os.path.isfile(cam):
                    return self._json({"erro": "Este robô não tem arquivo de configuração."}, 404)
                return self._json({"arquivo": cam, "secoes": ler_config(cam)})
            if partes[0] == "arquivo" and len(partes) >= 3:
                r = robo_por_id(partes[1])
                if not r:
                    return self._json({"erro": "Robô não encontrado."}, 404)
                base = pasta_do_robo(r)
                alvo = os.path.normpath(os.path.join(base, *partes[2:]))
                if os.path.commonpath([base, alvo]) != base:      # nada fora da pasta do robô
                    return self._json({"erro": "Caminho não permitido."}, 403)
                return self._arquivo(alvo)
            return self._json({"erro": "Não encontrado."}, 404)
        except Exception as e:
            log_central("Erro no painel: " + traceback.format_exc())
            return self._json({"erro": str(e)}, 500)

    def do_POST(self):
        # proteção simples: só aceita pedidos feitos pelo próprio painel
        if self.headers.get("X-Central") != "1":
            return self._json({"erro": "Pedido não autorizado."}, 403)
        partes = [urllib.parse.unquote(p) for p in urllib.parse.urlparse(self.path).path.strip("/").split("/") if p]
        try:
            corpo = self._corpo()
            if partes[:2] == ["api", "executar"]:
                args = corpo.get("argumentos", "")
                r = robo_por_id(partes[2])
                if r and r.get("opcoes") and "selecionados" in corpo:
                    try:
                        extra = args_das_opcoes(r, corpo.get("selecionados") or [])
                    except ValueError as e:
                        return self._json({"ok": False, "mensagem": str(e)})
                    args = (args + " " + extra).strip()
                    if corpo.get("salvar_padrao"):
                        robos = carregar_robos()
                        for x in robos:
                            if x["id"] == r["id"]:
                                x["opcoes"]["padrao"] = list(corpo.get("selecionados") or [])
                        salvar_robos(robos)
                        log_central(f"{r['nome']}: padrão das opções alterado para {', '.join(corpo.get('selecionados') or [])}")
                ok, msg = solicitar(partes[2], args, "manual (painel)")
                return self._json({"ok": ok, "mensagem": msg})
            if partes[:2] == ["api", "parar"]:
                ok, msg = parar(partes[2])
                return self._json({"ok": ok, "mensagem": msg})
            if partes == ["api", "robo"]:
                return self._json(salvar_robo(corpo))
            if partes[:2] == ["api", "excluir"]:
                robos = [r for r in carregar_robos() if r["id"] != partes[2]]
                salvar_robos(robos)
                return self._json({"ok": True, "mensagem": "Robô removido."})
            if partes[:2] == ["api", "config"]:
                r = robo_por_id(partes[2])
                cam = os.path.join(pasta_do_robo(r), r.get("config") or "")
                if partes[2] in _rodando:
                    return self._json({"ok": False, "mensagem": "Espere o robô terminar para alterar a configuração."})
                gravar_config(cam, corpo.get("valores") or {})
                log_central(f"{r['nome']}: configuração alterada pelo painel")
                return self._json({"ok": True, "mensagem": "Configuração salva (cópia anterior em config.ini.bak)."})
            if partes == ["api", "desligar"]:
                threading.Thread(target=lambda: (time.sleep(1), os._exit(0)), daemon=True).start()
                return self._json({"ok": True, "mensagem": "Central desligada."})
            return self._json({"erro": "Não encontrado."}, 404)
        except Exception as e:
            log_central("Erro no painel: " + traceback.format_exc())
            return self._json({"ok": False, "mensagem": str(e)}, 500)


def salvar_robo(dados):
    nome = (dados.get("nome") or "").strip()
    if not nome:
        return {"ok": False, "mensagem": "Informe o nome do robô."}
    if not (dados.get("comando") or "").strip():
        return {"ok": False, "mensagem": "Informe o comando (ex.: sincronizar.py diario)."}
    for a in dados.get("agenda") or []:
        if not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", str(a.get("hora", ""))):
            return {"ok": False, "mensagem": f"Horário inválido: {a.get('hora')} (use HH:MM)."}
        if not a.get("dias"):
            return {"ok": False, "mensagem": "Marque ao menos um dia em cada horário."}
    robos = carregar_robos()
    rid = dados.get("id") or re.sub(r"[^a-z0-9]+", "_", nome.lower()).strip("_") or f"robo_{int(time.time())}"
    campos = ("nome", "descricao", "pasta", "comando", "config", "grupo", "ativo", "recuperar_perdida",
              "agenda", "depois_de", "saidas", "limite_horas", "pedir_argumentos", "opcoes")
    existente = next((r for r in robos if r["id"] == rid), None)
    if existente:
        if "agenda" in dados and dados["agenda"] != existente.get("agenda"):
            existente["agenda_desde"] = agora().isoformat()     # horário alterado: não recupera o que já passou hoje
        for c in campos:
            if c in dados:
                existente[c] = dados[c]
    else:
        novo = {"id": rid, "ativo": True, "recuperar_perdida": True, "agenda": [], "depois_de": [], "saidas": [],
                "agenda_desde": agora().isoformat()}
        novo.update({c: dados[c] for c in campos if c in dados})
        robos.append(novo)
    salvar_robos(robos)
    log_central(f"Robô salvo pelo painel: {nome}")
    return {"ok": True, "mensagem": "Robô salvo.", "id": rid}


def laco_agenda():
    while True:
        try:
            verificar_agenda()
            _processar_fila()
        except Exception:
            log_central("Erro no agendador: " + traceback.format_exc())
        time.sleep(20)


def main():
    os.makedirs(PASTA_LOGS, exist_ok=True)
    carregar_robos()
    con = db()     # execuções que ficaram "rodando" porque a Central foi fechada no meio
    con.execute("UPDATE execucoes SET status='interrompida', fim=? WHERE status='rodando'", (agora().isoformat(),))
    con.commit(); con.close()
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", PORTA), Painel)
    except OSError:
        print(f"A porta {PORTA} já está em uso: a Central provavelmente já está aberta. "
              f"Acesse http://localhost:{PORTA}")
        if "--abrir" in sys.argv:
            import webbrowser
            webbrowser.open(f"http://localhost:{PORTA}")
        return
    log_central(f"Central de Robôs iniciada - painel em http://localhost:{PORTA}")
    threading.Thread(target=laco_agenda, daemon=True).start()
    if "--abrir" in sys.argv:
        import webbrowser
        threading.Timer(1.0, lambda: webbrowser.open(f"http://localhost:{PORTA}")).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
