#!/usr/bin/env python3
"""Robô da Central de Robôs: consolidação diária dos extratos (Banco Arbi, BB e C6).

Roda a partir da pasta base dos extratos (a Central usa essa pasta como pasta do robô):
    python robo_extratos.py            (comando cadastrado na Central: _Rotina/robo_extratos.py)

Passos (iguais aos da rotina diária):
  1. (opcional) Busca no Outlook do computador os e-mails "EXTRATO AUTOMATICO CSV" de @bancoarbi.com.br
     e salva os anexos EXTRATOCSV_*.csv em "Entrada Arbi". Nenhum outro e-mail é aberto.
  2. (opcional) Copia de Downloads os EXTRATOCSV_*_FECHAMENTO_DIARIO*.csv que ainda não estão na Entrada.
  3. Se as três Entradas (Arbi, BB, C6) estiverem vazias, encerra sem consolidar.
  4. consolidar_arbi.py pendentes -> CNPJs novos; consulta cada um no CNPJá Open e grava no cadastro_cnpjs.json.
  5. consolidar_arbi.py executar  -> gera a planilha consolidada nova e move os arquivos para Processados.
  6. Grava o resumo em _Rotina/ultima_execucao.html (link no cartão do robô).

Configurações em _Rotina/config.ini (editável pelo painel da Central).
Este robô não altera o consolidar_arbi.py e nunca apaga arquivos.
"""
import configparser, datetime as dt, glob, html, json, os, re, shutil, subprocess, sys, time
import urllib.error, urllib.request

ROTINA = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(ROTINA)                      # pasta base dos extratos
SCRIPT = os.path.join(ROTINA, "consolidar_arbi.py")
ENTRADAS = {"Arbi": "Entrada Arbi", "BB": "Entrada BB", "C6": "Entrada C6"}
PADRAO_CSV = re.compile(r"^(EXTRATOCSV_\d+_\d{8}_FECHAMENTO_DIARIO)(?: \(\d+\))?\.csv$", re.I)

alertas = []


def log(msg):
    print(f"[{dt.datetime.now():%H:%M:%S}] {msg}", flush=True)


def alerta(msg):
    alertas.append(msg)
    log("ATENÇÃO: " + msg)


def cfg_bool(v):
    return str(v).strip().lower() in ("sim", "s", "1", "true", "yes", "verdadeiro")


def ler_config():
    c = configparser.ConfigParser(inline_comment_prefixes=None)
    p = os.path.join(ROTINA, "config.ini")
    if os.path.exists(p):
        c.read(p, encoding="utf-8")
    g = lambda s, k, d: (c.get(s, k, fallback=d) or d).strip()
    return {
        "outlook": cfg_bool(g("arbi", "buscar_no_outlook", "sim")),
        "assunto": g("arbi", "assunto", "EXTRATO AUTOMATICO CSV"),
        "dominio": g("arbi", "dominio_remetente", "bancoarbi.com.br").lstrip("@").lower(),
        "conta_outlook": g("arbi", "conta_outlook", ""),
        "dias": int(g("arbi", "dias_para_tras", "5") or 5),
        "downloads_on": cfg_bool(g("arbi", "copiar_de_downloads", "sim")),
        "downloads": os.path.expandvars(os.path.expanduser(g("arbi", "pasta_downloads", "~/Downloads"))),
        "cnpj_on": cfg_bool(g("cnpj", "consultar_cnpj", "sim")),
        "cnpj_pausa": float(g("cnpj", "pausa_segundos", "13") or 13),
    }


def ja_existe(nome):
    ent = os.path.join(RAIZ, ENTRADAS["Arbi"])
    return os.path.exists(os.path.join(ent, nome)) or os.path.exists(os.path.join(ent, "Processados", nome))


# ------------------------------------------------------------------ 1. Outlook do computador
def buscar_outlook(cfg):
    try:
        import win32com.client  # noqa
    except ImportError:
        alerta("Outlook não consultado: falta o pacote pywin32 (instale com: py -m pip install pywin32). "
               "Os CSVs do Arbi só entram se estiverem na Entrada ou em Downloads.")
        return 0
    try:
        ol = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    except Exception as e:
        alerta(f"Não consegui abrir o Outlook do computador ({e}).")
        return 0
    desde = (dt.datetime.now() - dt.timedelta(days=cfg["dias"])).strftime("%m/%d/%Y 00:00 AM")
    # filtro aplicado pelo próprio Outlook: só itens com o assunto exato chegam até o robô
    filtro = ("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + cfg["assunto"].replace("'", "''") + "%'"
              + " AND \"urn:schemas:httpmail:datereceived\" >= '" + desde + "'")
    salvos, vistos = 0, 0

    def remetente(m):
        try:
            return (m.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x5D01001F") or "").lower()
        except Exception:
            return (getattr(m, "SenderEmailAddress", "") or "").lower()

    def varrer(pasta, nivel=0):
        nonlocal salvos, vistos
        if nivel > 6:
            return
        try:
            if pasta.DefaultItemType == 0:           # pastas de e-mail
                itens = pasta.Items.Restrict(filtro)
                for m in itens:
                    if getattr(m, "Class", 0) != 43:  # só mensagens
                        continue
                    if not remetente(m).endswith("@" + cfg["dominio"]):
                        continue
                    vistos += 1
                    for a in m.Attachments:
                        nome = a.FileName or ""
                        mt = PADRAO_CSV.match(nome)
                        if not mt:
                            continue
                        limpo = mt.group(1) + ".csv"
                        if ja_existe(limpo):
                            continue
                        a.SaveAsFile(os.path.join(RAIZ, ENTRADAS["Arbi"], limpo))
                        salvos += 1
                        log(f"Outlook: salvo {limpo}")
        except Exception as e:
            log(f"Outlook: pasta '{getattr(pasta, 'Name', '?')}' ignorada ({e})")
        try:
            for sub in pasta.Folders:
                varrer(sub, nivel + 1)
        except Exception:
            pass

    contas = []
    for i in range(1, ol.Folders.Count + 1):
        raiz = ol.Folders.Item(i)
        if cfg["conta_outlook"] and cfg["conta_outlook"].lower() not in (raiz.Name or "").lower():
            continue
        contas.append(raiz.Name)
        varrer(raiz)
    if not contas:
        alerta(f"Outlook: conta '{cfg['conta_outlook']}' não encontrada no Outlook do computador.")
    log(f"Outlook: {vistos} e-mail(s) do Arbi nos últimos {cfg['dias']} dias; {salvos} anexo(s) novo(s) salvo(s).")
    return salvos


# ------------------------------------------------------------------ 2. Downloads
def copiar_downloads(cfg):
    pasta = cfg["downloads"]
    if not os.path.isdir(pasta):
        log(f"Downloads: pasta não encontrada ({pasta}); etapa pulada.")
        return 0
    n = 0
    for p in sorted(glob.glob(os.path.join(pasta, "EXTRATOCSV_*.csv"))):
        mt = PADRAO_CSV.match(os.path.basename(p))
        if not mt:
            continue
        limpo = mt.group(1) + ".csv"
        if ja_existe(limpo):
            continue
        shutil.copy2(p, os.path.join(RAIZ, ENTRADAS["Arbi"], limpo))
        n += 1
        log(f"Downloads: copiado {limpo}")
    log(f"Downloads: {n} arquivo(s) novo(s) copiado(s) para Entrada Arbi.")
    return n


# ------------------------------------------------------------------ 4/5. consolidação
def rodar_script(cmd):
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    r = subprocess.run([sys.executable, SCRIPT, RAIZ, cmd], capture_output=True, env=env, cwd=RAIZ)
    out = r.stdout.decode("utf-8", "replace").strip()
    err = r.stderr.decode("utf-8", "replace").strip()
    if r.returncode != 0:
        raise RuntimeError(f"consolidar_arbi.py {cmd} terminou com erro (código {r.returncode}):\n{err or out}")
    return json.loads(out)


def consultar_cnpjs(pend, cfg):
    cad_path = os.path.join(ROTINA, "cadastro_cnpjs.json")
    cad = {}
    if os.path.exists(cad_path):
        with open(cad_path, encoding="utf-8") as f:
            cad = json.load(f)
    hoje = dt.date.today().isoformat()
    ok, falhas = [], []
    for i, cnpj in enumerate(pend):
        if i:
            time.sleep(cfg["cnpj_pausa"])
        url = f"https://open.cnpja.com/office/{cnpj}"
        for tentativa in range(4):
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "CentralRobos-Extratos/1.0"})
                with urllib.request.urlopen(req, timeout=30) as resp:
                    d = json.loads(resp.read().decode("utf-8"))
                comp, end = d.get("company") or {}, d.get("address") or {}
                cid, uf = end.get("city") or "", end.get("state") or ""
                cad[cnpj] = {"razao_social": comp.get("name") or "", "nome_fantasia": d.get("alias") or "",
                             "situacao": (d.get("status") or {}).get("text") or "",
                             "municipio": f"{cid}/{uf}" if cid else uf,
                             "fonte": "CNPJá Open (base Receita Federal)", "atualizado_em": hoje}
                ok.append(f"{cnpj} – {cad[cnpj]['razao_social']}")
                break
            except urllib.error.HTTPError as e:
                if e.code == 404:
                    cad[cnpj] = {"razao_social": "NÃO ENCONTRADO NA RECEITA", "nome_fantasia": "", "situacao": "",
                                 "municipio": "", "fonte": "CNPJá Open (base Receita Federal)", "atualizado_em": hoje}
                    ok.append(f"{cnpj} – não encontrado na Receita")
                    break
                if e.code == 429 and tentativa < 3:
                    log("CNPJá: limite de consultas atingido; aguardando 60 s...")
                    time.sleep(60)
                    continue
                falhas.append(f"{cnpj} (HTTP {e.code})")
                break
            except Exception as e:
                if tentativa < 2:
                    time.sleep(10)
                    continue
                falhas.append(f"{cnpj} ({e})")
                break
    if ok:
        tmp = cad_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cad, f, ensure_ascii=False, indent=1)
        os.replace(tmp, cad_path)
    for c in ok:
        log(f"CNPJ cadastrado: {c}")
    if falhas:
        alerta("CNPJs não consultados (ficam sem razão social até a próxima execução): " + ", ".join(falhas))
    return ok


def nomes_entrada():
    res = {}
    for b, pasta in ENTRADAS.items():
        p = os.path.join(RAIZ, pasta)
        res[b] = sorted(n for n in os.listdir(p) if os.path.isfile(os.path.join(p, n))
                        and n.lower().endswith((".csv", ".xlsx"))) if os.path.isdir(p) else []
    return res


# ------------------------------------------------------------------ 6. resumo
def gravar_resumo(linhas, situacao):
    corpo = "".join(f"<li>{html.escape(l)}</li>" for l in linhas)
    al = "".join(f"<li>{html.escape(a)}</li>" for a in alertas) or "<li>Nenhum.</li>"
    pagina = f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>Extratos – última execução</title>
<style>body{{font-family:Segoe UI,Arial,sans-serif;max-width:860px;margin:32px auto;padding:0 16px;color:#1f2937}}
h1{{font-size:20px}}h2{{font-size:15px;margin-top:22px}}li{{margin:4px 0}}.s{{color:#6b7280}}</style></head><body>
<h1>Consolidação de extratos (Arbi, BB e C6)</h1>
<p class="s">Execução de {dt.datetime.now():%d/%m/%Y %H:%M} · {html.escape(situacao)}</p>
<h2>Resumo</h2><ul>{corpo}</ul><h2>Alertas</h2><ul>{al}</ul>
<p class="s">Planilhas na pasta base · histórico completo em _Rotina/log.txt</p></body></html>"""
    with open(os.path.join(ROTINA, "ultima_execucao.html"), "w", encoding="utf-8") as f:
        f.write(pagina)


def main():
    cfg = ler_config()
    log(f"Pasta: {RAIZ}")
    if not os.path.isfile(SCRIPT):
        raise RuntimeError(f"Script da consolidação não encontrado: {SCRIPT}")
    for pasta in ENTRADAS.values():
        os.makedirs(os.path.join(RAIZ, pasta), exist_ok=True)

    if cfg["outlook"]:
        if os.name == "nt":
            buscar_outlook(cfg)
        else:
            log("Outlook: só disponível no Windows; etapa pulada.")
    if cfg["downloads_on"]:
        copiar_downloads(cfg)

    ent = nomes_entrada()
    for b, ns in ent.items():
        log(f"Entrada {b}: {len(ns)} arquivo(s)" + (": " + ", ".join(ns) if ns else ""))
    if not any(ent.values()):
        msg = "Nenhum extrato novo nas Entradas (Arbi, BB e C6); nada a consolidar. BB e C6 dependem de você colocar os arquivos."
        log(msg)
        gravar_resumo([msg], "sem arquivos novos")
        return 0

    pend = rodar_script("pendentes")
    cadastrados = []
    if pend:
        log(f"{len(pend)} CNPJ(s) novo(s) sem cadastro.")
        if cfg["cnpj_on"]:
            cadastrados = consultar_cnpjs(list(pend), cfg)
        else:
            alerta(f"{len(pend)} CNPJ(s) novo(s) ficaram sem cadastro (consulta desligada no config.ini).")

    log("Consolidando...")
    res = rodar_script("executar")
    linhas = []
    for a in res.get("arquivos", []):
        banco = a.get("banco") or "?"
        contas = ", ".join(a.get("contas") or []) or "-"
        obs = "; ".join(a.get("obs") or [])
        linhas.append(f"{banco} · {a['nome']} · conta {contas} · {a.get('lancamentos', 0)} lançamentos, "
                      f"{a.get('novos', 0)} novos" + (f" · {obs}" if obs else ""))
        if any("não consegui ler" in o for o in a.get("obs") or []):
            alerta(f"Arquivo ilegível ficou na Entrada: {a['nome']}")
    if res.get("saida"):
        linhas.append(f"Planilha nova: {res['saida']} ({res.get('novos', 0)} lançamentos novos)")
    else:
        linhas.append("Nenhum lançamento novo; a planilha consolidada não mudou.")
    if cadastrados:
        linhas.append(f"CNPJs cadastrados: {len(cadastrados)}")
    leg = res.get("base_movida_para_legado")
    if isinstance(leg, str):
        alerta("Base anterior não foi para Legado: " + leg)
    for l in linhas:
        log(l)
    gravar_resumo(linhas, "concluída")
    log("Concluído.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        log("Interrompido pela Central.")
        sys.exit(1)
    except Exception as e:
        log(f"ERRO: {e}")
        try:
            gravar_resumo([f"Falhou: {e}"], "falhou")
        except Exception:
            pass
        sys.exit(1)
