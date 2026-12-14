#!/usr/bin/env python3
"""Rotina diária de consolidação dos extratos do Banco Arbi (EXTRATOCSV_*.csv), do BB e do C6.

Pasta base (ex.: "Extratos"):
  Entrada Arbi/              -> CSVs novos do Arbi (FECHAMENTO_DIARIO)
  Entrada BB/, Entrada C6/   -> extratos .xlsx do BB e do C6 colocados manualmente
  Entrada Arbi/ também aceita o .xlsx exportado do internet banking do Arbi (extrato_<conta>_de_..._ate_....xlsx)
  Entrada */Processados/     -> arquivos já consolidados
  _Rotina/                   -> este script, cadastro_cnpjs.json e log.txt
  Extratos_Consolidados_*.xlsx (o mais recente é a base; o anterior vai para Legado)

Uso:
  python3 consolidar_arbi.py <pasta> pendentes      -> lista (JSON) CNPJs novos sem cadastro
  python3 consolidar_arbi.py <pasta> executar       -> consolida, grava a planilha nova e move os CSVs

Regras iguais às do painel Consolidador_Extratos_BB_C6_Arbi.html (versão de 02/12/2026):
  - CSV lido como texto: vírgula decimal, data dd/mm/aaaa (nada de x100 nem dia/mês trocado);
  - linhas sem natureza C/D (dia sem movimento, só saldo) são ignoradas;
  - um lançamento só entra se não existir na base (conta, data, D/C, valor, nº documento, complemento),
    respeitando repetições legítimas no mesmo arquivo;
  - arquivo cujo nome já consta em "Arquivos de origem" da base é considerado já processado.
"""
import sys, os, re, json, glob, shutil, collections, datetime as dt, unicodedata
import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as L

HEAD = ["Banco","Agência","Conta","Data","Data Balancete/Contábil","Agência Origem","Lote","Nº Documento","Cód. Histórico",
        "Histórico/Título","Detalhamento/Descrição","Valor (R$)","D/C","Entrada (R$)","Saída (R$)","Valor c/ sinal (R$)","Convênio",
        "Tipo Doc.","CPF/CNPJ contraparte","Origem do CNPJ","Razão Social","Nome Fantasia","Município/UF","Arquivos de origem",
        "Nome contraparte (extrato)","Conta contraparte","Saldo após lançamento (R$)","Empresa separada","Transferência interna",
        "Mês","Origem na atualização"]
I = {h: i for i, h in enumerate(HEAD)}
# Empresas cujos lançamentos vão para abas separadas (CNPJs fictícios - ajuste para o seu caso)
GRUPOS_PADRAO = [("EMPRESA_A", ["11111111000191", "22222222000191"]), ("EMPRESA_B", ["33333333000191"]), ("BUREAU", ["44444444000191"])]
ARBI_INTERNAL = ["transferencia entre contas", "transf c/c mesmo titular", "pix- remessa interna", "pix- recebimento interno"]
NUM = "#,##0.00"; FMT0 = "#,##0.00;-#,##0.00;-"
MN = ["jan","fev","mar","abr","mai","jun","jul","ago","set","out","nov","dez"]

def norm(s): return unicodedata.normalize("NFD", str(s or "")).encode("ascii", "ignore").decode().strip().lower()
def strip0(v):
    x = str(v if v is not None else "").strip()
    return (x.lstrip("0") or "0") if x.isdigit() else x
def brl(v): return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
def fmt_cnpj(c): return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
def fmt_cpf(c): return f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}"
def dv_cnpj(b):
    def d(x, w):
        s = sum(int(x[i]) * w[i] for i in range(len(w))); r = s % 11
        return "0" if r < 2 else str(11 - r)
    d1 = d(b, [5,4,3,2,9,8,7,6,5,4,3,2]); return d1 + d(b + d1, [6,5,4,3,2,9,8,7,6,5,4,3,2])
def valid_cnpj(c): return len(c) == 14 and len(set(c)) > 1 and dv_cnpj(c[:12]) == c[12:]
def valid_cpf(c):
    if len(c) != 11 or len(set(c)) == 1: return False
    for n in (9, 10):
        s = sum(int(c[i]) * (n + 1 - i) for i in range(n))
        if (s * 10) % 11 % 10 != int(c[n]): return False
    return True
def doc_from_field(raw):
    s = re.sub(r"\D", "", str(raw or ""))
    if not s or set(s) == {"0"}: return None
    if len(s) > 11:
        c = s.zfill(14); return ("CNPJ", c) if valid_cnpj(c) else None
    p = s.zfill(11)
    if valid_cpf(p): return ("CPF", p)
    c = s.zfill(14); return ("CNPJ", c) if valid_cnpj(c) else None
def extract_doc(t):
    t = str(t or "")
    m = re.search(r"(?:^|[^\d])(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})(?!\d)", t)
    if m:
        c = re.sub(r"\D", "", m.group(1))
        if valid_cnpj(c): return ("CNPJ", c, "Informado")
    for mm in re.finditer(r"(?<!\d)(\d{11,15})(?!\d)", t):
        s = mm.group(1)
        if len(s) == 15 and s[0] == "0": s = s[1:]
        if len(s) == 13: s = "0" + s
        if len(s) == 14 and valid_cnpj(s): return ("CNPJ", s, "Informado")
        if len(s) == 11 and valid_cpf(s): return ("CPF", s, "Informado")
    m = re.search(r"(?<![\d.])(\d{2}\.\d{3}\.\d{3}) [A-Za-z]", t)
    if m:
        b = re.sub(r"\D", "", m.group(1)) + "0001"; return ("CNPJ", b + dv_cnpj(b), "Inferido (raiz MEI + 0001)")
    return None
def parse_num(s):
    s = str(s or "").strip()
    if not s: return 0.0
    if "," in s: s = s.replace(".", "").replace(",", ".")
    try: return float(s)
    except ValueError: return 0.0
def parse_date(s):
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", str(s or "").strip())
    if not m: return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 1990 or not (1 <= mo <= 12) or not (1 <= d <= 31): return None
    try: return dt.date(y, mo, d)
    except ValueError: return None
def todate(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    if isinstance(v, (int, float)): return (dt.datetime(1899, 12, 30) + dt.timedelta(days=v)).date()
    if isinstance(v, str):
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", v)
        if m: return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return parse_date(v)
    return None

def read_text(p):
    b = open(p, "rb").read()
    try: return b.decode("utf-8-sig")
    except UnicodeDecodeError: return b.decode("cp1252")
def csv_rows(text):
    import csv, io
    first = text.split("\n", 1)[0]
    sep = max([";", "\t", ","], key=lambda d: first.count(d))
    return [r for r in csv.reader(io.StringIO(text), delimiter=sep) if any(x.strip() for x in r)]

# ---------------- base ----------------
def latest_base(root):
    fs = [f for f in glob.glob(os.path.join(root, "Extratos_Consolidados_*.xlsx")) if not os.path.basename(f).startswith("~$")]
    return max(fs, key=os.path.getmtime) if fs else None

def load_base(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb["Extrato Consolidado"]
    it = ws.iter_rows(values_only=True); head = list(next(it))
    hi = {h: i for i, h in enumerate(head)}
    rows = []
    for r in it:
        if not r or not r[hi["Banco"]]: continue
        x = [None] * len(HEAD)
        for h in HEAD:
            if h in hi: x[I[h]] = r[hi[h]]
        x[I["Data"]] = todate(x[I["Data"]])
        if x[I["Data"]] is None or x[I["Data"]].year < 1990: continue
        if isinstance(x[I["Data Balancete/Contábil"]], (dt.datetime, int, float)): x[I["Data Balancete/Contábil"]] = todate(x[I["Data Balancete/Contábil"]])
        for h in ("Valor (R$)", "Entrada (R$)", "Saída (R$)"):
            v = x[I[h]]; x[I[h]] = round(float(v), 2) if isinstance(v, (int, float)) else round(parse_num(v), 2)
        x[I["Mês"]] = x[I["Data"]].strftime("%Y-%m")
        x[I["Origem na atualização"]] = "Base anterior"
        rows.append(x)
    reg = {}
    if "CNPJs" in wb.sheetnames:
        for r in list(wb["CNPJs"].iter_rows(values_only=True))[1:]:
            if r and r[0] and r[2] and r[2] != "PENDENTE DE CONSULTA":
                c = re.sub(r"\D", "", str(r[0])).zfill(14)
                reg[c] = dict(razao_social=r[2], nome_fantasia="" if r[3] == "(sem nome fantasia)" else (r[3] or ""),
                              situacao=r[4] or "", municipio=r[5] or "", fonte=r[9] or "")
    notes, grupos = [], None
    if "Arquivos e notas" in wb.sheetnames:
        vals = [r[0] for r in wb["Arquivos e notas"].iter_rows(values_only=True) if r and r[0]]
        if "Notas" in vals: notes = vals[vals.index("Notas") + 1:]
        for t in notes:
            if str(t).startswith("Abas por empresa"):
                g = []
                for nome, cn in re.findall(r"(\w[\w ]*?) = ([\d./\-, ]+?)(?=;|\. Os mesmos)", str(t).split(": ", 1)[1]):
                    g.append((nome.strip(), [re.sub(r"\D", "", c) for c in cn.split(",") if c.strip()]))
                if g: grupos = g
    return rows, reg, notes, grupos or GRUPOS_PADRAO

def load_reg_extra(rotina):
    p = os.path.join(rotina, "cadastro_cnpjs.json")
    return json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}

# ---------------- CSV do Arbi ----------------
def parse_arbi_csv(path, rows=None):
    if rows is None: rows = csv_rows(read_text(path))
    if not rows: return [], {}
    H = [norm(h).replace("_", " ") for h in rows[0]]
    def ix(*ns):
        for n in ns:
            if n in H: return H.index(n)
        return -1
    c = dict(cc=ix("contacorrente", "conta corrente"), saldo=ix("saldo"), ndoc=ix("numero documento"), data=ix("data movimentacao"),
             nat=ix("natureza"), cod=ix("codhist", "codigo historico"), val=ix("valor"), ag=ix("codigo agencia"),
             hist=ix("historico descricao"), comp=ix("complemento"), doc=ix("cgc cpf ctp", "cpf contraparte"), nome=ix("nome ctp", "nome contraparte"))
    if c["nat"] < 0 or c["data"] < 0 or c["val"] < 0:
        raise ValueError("cabeçalho EXTRATOCSV não reconhecido")
    m = re.search(r"extrato(?:csv)?_(\d{6,})_", os.path.basename(path), re.I)
    cc_arq = m.group(1) if m else ""
    get = lambda r, k: (r[c[k]] if 0 <= c[k] < len(r) else "")
    tx, saldos = [], set()
    for r in rows[1:]:
        d = parse_date(get(r, "data"))
        if not d: continue
        nat = str(get(r, "nat")).strip().upper()
        if nat not in ("C", "D"): continue
        own = re.sub(r"\D", "", str(get(r, "cc"))) or cc_arq
        o = own.zfill(10); conta = f"{o[:-1]}-{o[-1]}"
        val = round(parse_num(get(r, "val")), 2)
        if str(get(r, "saldo")).strip(): saldos.add(round(parse_num(get(r, "saldo")), 2))
        hist = str(get(r, "hist")).strip(); det = re.sub(r"\s+", " ", str(get(r, "comp"))).strip()
        x = [None] * len(HEAD)
        x[I["Banco"]] = "ARBI"; x[I["Agência"]] = None; x[I["Conta"]] = conta; x[I["Data"]] = d
        x[I["Agência Origem"]] = strip0(get(r, "ag")) or None; x[I["Nº Documento"]] = str(get(r, "ndoc")).strip() or None
        x[I["Cód. Histórico"]] = strip0(get(r, "cod")) or None; x[I["Histórico/Título"]] = hist; x[I["Detalhamento/Descrição"]] = det or None
        x[I["Valor (R$)"]] = val; x[I["D/C"]] = nat
        x[I["Entrada (R$)"]] = val if nat == "C" else 0; x[I["Saída (R$)"]] = val if nat == "D" else 0
        doc = doc_from_field(get(r, "doc"))
        if doc: tipo, num, orig = doc[0], doc[1], "Informado"
        else:
            e = extract_doc(det); tipo, num, orig = (e if e else (None, None, None))
        if tipo:
            x[I["Tipo Doc."]] = tipo; x[I["CPF/CNPJ contraparte"]] = fmt_cnpj(num) if tipo == "CNPJ" else fmt_cpf(num); x[I["Origem do CNPJ"]] = orig
        x[I["Nome contraparte (extrato)"]] = str(get(r, "nome")).strip() or None
        x[I["Transferência interna"]] = "Sim" if norm(hist) in ARBI_INTERNAL else None
        x[I["Mês"]] = d.strftime("%Y-%m"); x[I["Origem na atualização"]] = "Novo"
        x[I["Arquivos de origem"]] = os.path.basename(path)
        tx.append(x)
    return tx, dict(saldos=saldos)

def _s(v): return str(v if v is not None else "").strip()
def _iso(v):
    if isinstance(v, (dt.datetime, dt.date, int, float)) and not isinstance(v, bool):
        d = todate(v); return d if d and d.year >= 1990 else None
    return parse_date(v)

def blank_row(banco, ag, conta, d, fn):
    x = [None] * len(HEAD)
    x[I["Banco"]] = banco; x[I["Agência"]] = ag or None; x[I["Conta"]] = conta; x[I["Data"]] = d
    x[I["Mês"]] = d.strftime("%Y-%m"); x[I["Origem na atualização"]] = "Novo"; x[I["Arquivos de origem"]] = fn
    return x

def set_doc_from_text(x, det):
    e = extract_doc(det)
    if e:
        tipo, num, orig = e
        x[I["Tipo Doc."]] = tipo; x[I["CPF/CNPJ contraparte"]] = fmt_cnpj(num) if tipo == "CNPJ" else fmt_cpf(num); x[I["Origem do CNPJ"]] = orig

def parse_bb(rows, hr, fn):
    H = [norm(h) for h in rows[hr]]
    def ix(n): return next((i for i, h in enumerate(H) if h == n or h.startswith(n)), -1)
    c = dict(data=ix("data"), bal=ix("data balancete"), ago=ix("agencia origem"), lote=ix("lote"), ndoc=ix("numero documento"),
             cod=ix("cod. historico"), hist=next((i for i, h in enumerate(H) if h == "historico"), -1), val=ix("valor r$"), inf=ix("inf."), det=ix("detalhamento hist"))
    ag = cc = ""
    for r in rows[:hr]:
        for j, v in enumerate(r):
            if norm(v) == "agencia" and j + 1 < len(r): ag = _s(r[j + 1])
            if norm(v) == "conta corrente" and j + 1 < len(r): cc = _s(r[j + 1])
    ag = re.sub(r"^0+(?=\d)", "", ag); cc = re.sub(r"^0+(?=\d)", "", cc)
    g = lambda r, k: (r[c[k]] if 0 <= c[k] < len(r) else None)
    tx, saldos = [], []
    for r in rows[hr + 1:]:
        raw = g(r, "data")
        if not (isinstance(raw, (int, float, dt.date)) or re.match(r"^\d{2}/\d{2}/\d{4}$", _s(raw))): continue
        d = _iso(raw)
        if not d: continue
        hist = _s(g(r, "hist")); vs = _s(g(r, "val")) if not isinstance(g(r, "val"), (int, float)) else g(r, "val")
        star = isinstance(vs, str) and vs.endswith("*")
        val = round(parse_num(vs.rstrip("*")) if isinstance(vs, str) else float(vs), 2)
        dc = "*" if star else _s(g(r, "inf"))
        if norm(hist) in ("saldo anterior", "s a l d o"):
            saldos.append(("ini" if norm(hist) == "saldo anterior" else "fim", -val if dc == "D" else val)); continue
        det = _s(g(r, "det"))
        x = blank_row("BB", ag, cc, d, fn)
        x[I["Data Balancete/Contábil"]] = _iso(g(r, "bal")); x[I["Agência Origem"]] = _s(g(r, "ago")) or None
        x[I["Lote"]] = _s(g(r, "lote")) or None; x[I["Nº Documento"]] = _s(g(r, "ndoc")) or None; x[I["Cód. Histórico"]] = _s(g(r, "cod")) or None
        x[I["Histórico/Título"]] = hist; x[I["Detalhamento/Descrição"]] = det or None
        x[I["Valor (R$)"]] = val; x[I["D/C"]] = dc
        x[I["Entrada (R$)"]] = val if dc == "C" else 0; x[I["Saída (R$)"]] = val if dc == "D" else 0
        set_doc_from_text(x, det); tx.append(x)
    meta = {}
    ini = next((v for t, v in saldos if t == "ini"), None); fim = next((v for t, v in reversed(saldos) if t == "fim"), None)
    if ini is not None and fim is not None:
        mov = round(sum((x[I["Entrada (R$)"]] or 0) - (x[I["Saída (R$)"]] or 0) for x in tx), 2)
        ok = abs(ini + mov - fim) < 0.005
        meta["saldo"] = f"saldo {brl(ini)} -> {brl(fim)}: " + ("fecha com os lançamentos" if ok else "NÃO fecha com os lançamentos")
    return tx, meta

def parse_c6(rows, hr, fn):
    H = [norm(h) for h in rows[hr]]
    ix = lambda n: H.index(n) if n in H else -1
    c = dict(data=ix("data lancamento"), cont=ix("data contabil"), tit=ix("titulo"), desc=ix("descricao"), ent=ix("entrada(r$)"), sai=ix("saida(r$)"), conv=ix("convenio"))
    ag = cc = ""
    for r in rows[:hr]:
        for v in r:
            m = re.search(r"Ag[eê]ncia:\s*(\d+)\s*/\s*Conta:\s*(\d+)", _s(v), re.I)
            if m: ag, cc = m.group(1), m.group(2)
    g = lambda r, k: (r[c[k]] if 0 <= c[k] < len(r) else None)
    num = lambda v: round(float(v), 2) if isinstance(v, (int, float)) else round(parse_num(v), 2)
    tx = []
    for r in rows[hr + 1:]:
        d = _iso(g(r, "data"))
        if not d: continue
        tit = _s(g(r, "tit")); desc = re.sub(r"\s*\n\s*", " ", _s(g(r, "desc")))
        ent, sai = num(g(r, "ent")), num(g(r, "sai"))
        conv = _s(g(r, "conv")); conv = "" if conv in ("-", "0") else conv
        x = blank_row("C6", ag, cc, d, fn)
        x[I["Data Balancete/Contábil"]] = _iso(g(r, "cont")); x[I["Histórico/Título"]] = tit; x[I["Detalhamento/Descrição"]] = desc or None
        x[I["Valor (R$)"]] = ent or sai; x[I["D/C"]] = "C" if ent > 0 else ("D" if sai > 0 else "")
        x[I["Entrada (R$)"]] = ent; x[I["Saída (R$)"]] = sai; x[I["Convênio"]] = conv or None
        set_doc_from_text(x, desc); tx.append(x)
    meta = {}
    if tx and all((x[I["Saída (R$)"]] or 0) == 0 for x in tx): meta["obs"] = "só traz entradas (saídas zeradas)"
    if not cc: meta["sem_conta"] = True
    return tx, meta

def parse_arbi_xlsx(wb, path):
    """Extrato .xlsx exportado do internet banking do Arbi (mesmas colunas do EXTRATOCSV).
    Atenção: nesse formato a coluna 'Conta Corrente' é a conta da CONTRAPARTE; a conta própria
    vem do nome do arquivo (extrato_<conta>_de_...) e é conferida com a linha 'Usuário: ... - <conta>'."""
    for ws in wb.worksheets:
        rows = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
        conta_usr, hdr = None, None
        for i, r in enumerate(rows[:40]):
            n = [norm(v) for v in r]
            m = re.search(r"usuario:.*?-\s*(\d{6,})", " ".join(n))
            if m: conta_usr = m.group(1)
            if "natureza" in n and "data movimentacao" in n: hdr = i; break
        if hdr is None: continue
        m = re.search(r"extrato(?:csv)?_(\d{6,})_", os.path.basename(path), re.I)
        if not m: raise ValueError("extrato Arbi .xlsx: renomeie para extrato_<conta>_de_... (a conta própria vem do nome do arquivo)")
        if conta_usr and conta_usr.lstrip("0") != m.group(1).lstrip("0"):
            raise ValueError(f"extrato Arbi .xlsx: conta do nome do arquivo ({m.group(1)}) difere da conta do cabeçalho ({conta_usr})")
        H = ["_conta_contraparte" if norm(h) == "conta corrente" else h for h in rows[hdr]]
        data = [H] + [r for r in rows[hdr + 1:] if any(x.strip() for x in r)]
        tx, _ = parse_arbi_csv(path, rows=data)
        return tx, dict(banco="ARBI")
    return None

def parse_xlsx(path):
    fn = os.path.basename(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    r = parse_arbi_xlsx(wb, path)
    if r: return r
    out, meta = [], {}
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        for i, r in enumerate(rows[:40]):
            n = [norm(v) for v in r]
            if "data lancamento" in n:
                t, m = parse_c6(rows, i, fn); out += t; meta.update(m); meta["banco"] = "C6"; break
            if "data" in n and "historico" in n and any(h.startswith("valor r$") for h in n):
                t, m = parse_bb(rows, i, fn); out += t; meta.update(m); meta["banco"] = "BB"; break
    if "banco" not in meta: raise ValueError("não encontrei o cabeçalho de um extrato do Arbi, do BB ou do C6")
    return out, meta

def key(x):
    b = x[I["Banco"]]; v = lambda h: f"{float(x[I[h]] or 0):.2f}"; t = lambda h: str(x[I[h]] or "").strip()
    if b == "BB":
        return ("BB", t("Agência"), t("Conta"), x[I["Data"]], strip0(x[I["Lote"]]), strip0(x[I["Nº Documento"]]), strip0(x[I["Cód. Histórico"]]), v("Valor (R$)"), t("D/C"), t("Detalhamento/Descrição"))
    if b == "C6":
        return ("C6", t("Agência"), t("Conta"), x[I["Data"]], t("Histórico/Título"), t("Detalhamento/Descrição"), v("Entrada (R$)"), v("Saída (R$)"))
    return (x[I["Conta"]], x[I["Data"]], x[I["D/C"]], v("Valor (R$)"), strip0(x[I["Nº Documento"]]), t("Detalhamento/Descrição"))

def group_of(x, grupos):
    if x[I["Banco"]] != "ARBI" or x[I["Tipo Doc."]] != "CNPJ" or x[I["D/C"]] != "C": return None
    c = re.sub(r"\D", "", str(x[I["CPF/CNPJ contraparte"]]))
    for nome, cns in grupos:
        if c in cns: return nome
    return None

# ---------------- montagem ----------------
def consolidar(root, aplicar_cadastro=True):
    rotina = os.path.join(root, "_Rotina"); entrada = os.path.join(root, "Entrada Arbi")
    entradas = [os.path.join(root, n) for n in ("Entrada Arbi", "Entrada BB", "Entrada C6")]
    base = latest_base(root)
    if not base: raise SystemExit("Nenhuma planilha Extratos_Consolidados_*.xlsx na pasta.")
    rows, reg, notes, grupos = load_base(base)
    for c, v in load_reg_extra(rotina).items(): reg.setdefault(c, v)
    ja = set()
    for x in rows:
        for f in str(x[I["Arquivos de origem"]] or "").split("; "): ja.add(f.strip().lower())
    existing = collections.Counter(key(x) for x in rows)
    by_key = collections.defaultdict(list)
    for x in rows: by_key[key(x)].append(x)
    arquivos = []
    c6_contas = {(str(x[I["Agência"]] or ""), str(x[I["Conta"]])) for x in rows if x[I["Banco"]] == "C6"}
    arqs = []
    for ent in entradas:
        if os.path.isdir(ent):
            arqs += sorted(f for f in glob.glob(os.path.join(ent, "*")) if os.path.isfile(f) and re.search(r"\.(csv|xlsx|xls)$", f, re.I) and not os.path.basename(f).startswith("~$"))
    for p in arqs:
        nm = os.path.basename(p); info = dict(nome=nm, path=p, contas=set(), n=0, novos=0, datas=[], obs=[], banco="")
        try:
            if nm.lower().endswith(".csv"):
                if nm.lower() in ja and nm.upper().startswith("EXTRATOCSV"):
                    info["banco"] = "ARBI"; info["obs"].append("já constava na base (arquivo processado antes); nada adicionado"); arquivos.append(info); continue
                tx, meta = parse_arbi_csv(p); info["banco"] = "ARBI"
            else:
                tx, meta = parse_xlsx(p); info["banco"] = meta["banco"]
                if meta.get("sem_conta"):
                    if len(c6_contas) == 1:
                        a, cta = next(iter(c6_contas))
                        for x in tx: x[I["Agência"]] = a or None; x[I["Conta"]] = cta
                        info["obs"].append("conta não informada no arquivo; atribuída à única conta C6 da base")
                    else: raise ValueError("extrato C6 sem agência/conta no cabeçalho")
                for k in ("saldo", "obs"):
                    if meta.get(k): info["obs"].append(meta[k])
        except Exception as e:
            info["obs"].append(f"não consegui ler: {e}"); info["erro"] = True; arquivos.append(info); continue
        occ = collections.Counter()
        for x in tx:
            k = key(x); n = occ[k]; occ[k] += 1
            info["n"] += 1; info["contas"].add(x[I["Conta"]]); info["datas"].append(x[I["Data"]])
            if n < existing[k]:
                tgt = by_key[k][min(n, len(by_key[k]) - 1)]
                fs = str(tgt[I["Arquivos de origem"]] or "").split("; ")
                if nm not in fs: tgt[I["Arquivos de origem"]] = "; ".join([f for f in fs if f] + [nm])
                continue
            existing[k] += 1; by_key[k].append(x); rows.append(x); info["novos"] += 1
        if not tx: info["obs"].append("sem lançamentos (dia sem movimento ou só saldo)")
        if len(meta.get("saldos", ())) == 1:
            info["obs"].append(f"saldo informado no arquivo: {brl(next(iter(meta['saldos'])))} (o mesmo em todas as linhas; sequência não conferida)")
        arquivos.append(info)
    for x in rows: x[I["Empresa separada"]] = group_of(x, grupos)
    rows.sort(key=lambda x: (x[I["Banco"]], str(x[I["Conta"]]), x[I["Data"]]))
    return dict(base=base, rows=rows, reg=reg, notes=notes, grupos=grupos, arquivos=arquivos, rotina=rotina, entrada=entrada, entradas=entradas)

def pendentes(st):
    s = {}
    for x in st["rows"]:
        if x[I["Tipo Doc."]] == "CNPJ":
            c = re.sub(r"\D", "", str(x[I["CPF/CNPJ contraparte"]]))
            if c not in st["reg"] and c not in s: s[c] = x[I["Nome contraparte (extrato)"]] or x[I["Detalhamento/Descrição"]] or ""
    return s

def escrever(st, out_path):
    rows, reg, grupos = st["rows"], st["reg"], st["grupos"]
    out = Workbook(); out.remove(out.active)
    def tx_sheet(name, R):
        s = out.create_sheet(name); s.append(HEAD)
        for i, r in enumerate(R):
            n = i + 2; v = list(r)
            v[I["Valor c/ sinal (R$)"]] = f"=N{n}-O{n}"
            for col, ci in (("Razão Social", "C"), ("Nome Fantasia", "D"), ("Município/UF", "F")):
                v[I[col]] = f'=IF(R{n}="CNPJ",IFERROR(INDEX(CNPJs!${ci}:${ci},MATCH(S{n},CNPJs!$A:$A,0)),""),"")'
            s.append(v)
            s.cell(n, 4).number_format = "dd/mm/yyyy"
            if isinstance(v[4], dt.date): s.cell(n, 5).number_format = "dd/mm/yyyy"
            for c in (12, 14, 15, 16, 27): s.cell(n, c).number_format = NUM
        for i, w in enumerate([8,8,12,11,11,8,7,19,8,28,44,14,5,14,14,15,16,8,20,22,44,30,22,40,34,14,16,12,12,9,14]):
            s.column_dimensions[L(i + 1)].width = w
        s.auto_filter.ref = f"A1:AE{len(R) + 1}"
    tx_sheet("Extrato Consolidado", rows)
    for g, _ in grupos:
        R = [r for r in rows if r[I["Empresa separada"]] == g]
        if R: tx_sheet(re.sub(r"[\[\]:*?/\\]", " ", g)[:31], R)
    ent = lambda r: float(r[I["Entrada (R$)"]] or 0); sai = lambda r: float(r[I["Saída (R$)"]] or 0)
    cdig = lambda r: re.sub(r"\D", "", str(r[I["CPF/CNPJ contraparte"]]))
    # CNPJs
    st_c = {}
    for r in rows:
        if r[I["Tipo Doc."]] != "CNPJ": continue
        c = cdig(r); o = st_c.setdefault(c, dict(n=0, v=0.0, ex=r[I["Nome contraparte (extrato)"]] or r[I["Detalhamento/Descrição"]] or "", orig=r[I["Origem do CNPJ"]]))
        o["n"] += 1; o["v"] += ent(r) - sai(r)
        if r[I["Origem do CNPJ"]] == "Informado": o["orig"] = "Informado"
    s = out.create_sheet("CNPJs")
    s.append(["CNPJ","Origem","Razão Social","Nome Fantasia","Situação cadastral","Município/UF","Nome no extrato (exemplo)","Qtde lançamentos","Total c/ sinal (R$)","Fonte da consulta"])
    for i, c in enumerate(sorted(st_c)):
        n = i + 2; o = st_c[c]; x = reg.get(c)
        fonte = ""
        if x:
            fonte = x.get("fonte", "")
            if x.get("atualizado_em") and not re.search(r"\d{2}/\d{2}/\d{4}", fonte):
                a = x["atualizado_em"]; fonte += f", {a[8:10]}/{a[5:7]}/{a[:4]}"
        s.append([fmt_cnpj(c), o["orig"], x["razao_social"] if x else "PENDENTE DE CONSULTA", (x.get("nome_fantasia") or "(sem nome fantasia)") if x else "",
                  x.get("situacao", "") if x else "", x.get("municipio", "") if x else "", o["ex"],
                  f"=COUNTIF('Extrato Consolidado'!$S:$S,A{n})", f"=SUMIFS('Extrato Consolidado'!$P:$P,'Extrato Consolidado'!$S:$S,A{n})", fonte])
        s.cell(n, 9).number_format = NUM
    for i, w in enumerate([20,24,50,36,12,24,42,10,18,40]): s.column_dimensions[L(i + 1)].width = w
    # Recebimentos por Mês
    rec, meses = {}, set()
    for r in rows:
        if r[I["Tipo Doc."]] != "CNPJ" or not ent(r) > 0: continue
        m = r[I["Mês"]]; meses.add(m); c = cdig(r)
        o = rec.setdefault(c, dict(tot=0.0, b=[], nome=r[I["Nome contraparte (extrato)"]] or ""))
        o["tot"] += ent(r)
        if r[I["Banco"]] not in o["b"]: o["b"].append(r[I["Banco"]])
    M = sorted(meses); lista = sorted(rec.items(), key=lambda kv: -kv[1]["tot"])
    s = out.create_sheet("Recebimentos por Mês")
    s.append(["Recebimentos por CNPJ e mês (R$): soma das entradas de cada CNPJ, por mês do lançamento. Use o filtro das colunas para consultar um CNPJ, nome ou município."]); s.append([])
    fixos = ["CNPJ","Razão Social","Nome Fantasia","Município/UF","Bancos"]
    s.append(fixos + [MN[int(m[5:]) - 1] + "/" + m[:4] for m in M] + ["Total"])
    c0 = len(fixos); cT = c0 + len(M); first = 4; last = 3 + len(lista)
    for i, (c, o) in enumerate(lista):
        R = first + i; x = reg.get(c)
        s.append([fmt_cnpj(c), x["razao_social"] if x else (o["nome"] or "PENDENTE DE CONSULTA"), (x.get("nome_fantasia") or "(sem nome fantasia)") if x else "",
                  x.get("municipio", "") if x else "", ", ".join(o["b"])]
                 + [f"=SUMIFS('Extrato Consolidado'!$N:$N,'Extrato Consolidado'!$S:$S,$A{R},'Extrato Consolidado'!$AD:$AD,\"{m}\")" for m in M]
                 + [f"=SUM({L(c0 + 1)}{R}:{L(cT)}{R})"])
        for j in range(len(M) + 1): s.cell(R, c0 + 1 + j).number_format = FMT0
    s.append(["Total", "", "", "", ""] + [f"=SUM({L(c0 + 1 + j)}{first}:{L(c0 + 1 + j)}{max(last, first)})" for j in range(len(M) + 1)])
    for j in range(len(M) + 1): s.cell(last + 1, c0 + 1 + j).number_format = FMT0
    for i, w in enumerate([20,48,32,24,12] + [15] * len(M) + [16]): s.column_dimensions[L(i + 1)].width = w
    s.auto_filter.ref = f"A3:{L(cT + 1)}{max(last, 3)}"; s.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(cT + 1, 9))
    # Resumo Mensal
    gm = {}
    for r in rows:
        acc = (str(r[I["Agência"]]) + "/" if r[I["Agência"]] else "") + str(r[I["Conta"]])
        o = gm.setdefault((r[I["Banco"]], acc, r[I["Mês"]]), [0.0, 0.0, 0]); o[0] += ent(r); o[1] += sai(r); o[2] += 1
    s = out.create_sheet("Resumo Mensal"); s.append(["Banco","Conta","Mês","Entradas (R$)","Saídas (R$)","Líquido (R$)","Lançamentos"])
    for i, (k, o) in enumerate(sorted(gm.items())):
        n = i + 2; s.append([*k, round(o[0], 2), round(o[1], 2), f"=D{n}-E{n}", o[2]])
        for c in (4, 5, 6): s.cell(n, c).number_format = NUM
    for i, w in enumerate([8,16,10,18,18,18,12]): s.column_dimensions[L(i + 1)].width = w
    # Resumo Empresas
    s = out.create_sheet("Resumo Empresas"); s.append(["Aba","CNPJ","Razão Social / nome no extrato","Conta Arbi","Lançamentos","Total (R$)"]); n = 1
    for g, _ in grupos:
        by = {}
        for r in rows:
            if r[I["Empresa separada"]] != g: continue
            o = by.setdefault((cdig(r), r[I["Conta"]]), [0, 0.0, r[I["Nome contraparte (extrato)"]]]); o[0] += 1; o[1] += ent(r) - sai(r)
        for (c, ct), o in sorted(by.items()):
            n += 1; x = reg.get(c); s.append([g, fmt_cnpj(c), x["razao_social"] if x else o[2], ct, o[0], round(o[1], 2)]); s.cell(n, 6).number_format = NUM
    s.append(["Total", "", "", "", f"=SUM(E2:E{max(n, 2)})", f"=SUM(F2:F{max(n, 2)})"]); s.cell(n + 1, 6).number_format = NUM
    for i, w in enumerate([14,20,50,14,12,18]): s.column_dimensions[L(i + 1)].width = w
    # Arquivos e notas
    s = out.create_sheet("Arquivos e notas"); s.append(["Arquivo","Banco","Conta","Período","Lançamentos","Exclusivos","Conferência"])
    bn = os.path.basename(st["base"]); acc = collections.OrderedDict()
    for r in rows:
        if r[I["Origem na atualização"]] != "Base anterior": continue
        k = (r[I["Banco"]], (str(r[I["Agência"]]) + " / " if r[I["Agência"]] else "") + str(r[I["Conta"]]))
        a = acc.setdefault(k, [r[I["Data"]], r[I["Data"]], 0]); a[0] = min(a[0], r[I["Data"]]); a[1] = max(a[1], r[I["Data"]]); a[2] += 1
    br = lambda d: d.strftime("%d/%m/%Y")
    for (b, c), a in acc.items(): s.append([bn, b, c, f"{br(a[0])} a {br(a[1])}", a[2], None, "Base consolidada importada"])
    for f in st["arquivos"]:
        per = f"{br(min(f['datas']))} a {br(max(f['datas']))}" if f["datas"] else "sem movimento"
        s.append([f["nome"], f.get("banco") or "", ", ".join(sorted(f["contas"])), per, f["n"], f["novos"], "; ".join([f"{f['novos']} novo(s) em relação à base"] + f["obs"])])
    s.append([]); s.append(["Notas"])
    novos = sum(1 for r in rows if r[I["Origem na atualização"]] == "Novo")
    hoje = dt.date.today().strftime("%d/%m/%Y")
    s.append([f"Base consolidada: {len(rows) - novos} lançamentos vieram da planilha {bn}; {novos} entraram pelos extratos (Arbi, BB e C6) processados pela rotina diária em {hoje}."])
    for t in st["notes"]:
        t = str(t)
        if t.startswith("Base consolidada:"): continue
        if "transferências entre contas" in t: t = re.sub(r"^\d+", str(sum(1 for r in rows if r[I["Transferência interna"]])), t)
        if "de MEI" in t: t = re.sub(r"^\d+", str(sum(1 for r in rows if str(r[I["Origem do CNPJ"]] or "").startswith("Inferido"))), t)
        s.append([t])
    for i, w in enumerate([70,8,18,24,12,10,90]): s.column_dimensions[L(i + 1)].width = w
    out.calculation.fullCalcOnLoad = True
    out.save(out_path)

def main():
    root, cmd = sys.argv[1], sys.argv[2]
    st = consolidar(root)
    if cmd == "pendentes":
        print(json.dumps(pendentes(st), ensure_ascii=False)); return
    novos = sum(1 for r in st["rows"] if r[I["Origem na atualização"]] == "Novo")

    datas = [r[I["Data"]] for r in st["rows"]]
    resumo = dict(base=os.path.basename(st["base"]), arquivos=[dict(nome=f["nome"], banco=f.get("banco"), contas=sorted(f["contas"]), lancamentos=f["n"], novos=f["novos"], obs=f["obs"]) for f in st["arquivos"]],
                  novos=novos, pendentes=len(pendentes(st)), saida=None)
    if novos:
        nome = f"Extratos_Consolidados_ARBI_BB_C6_{min(datas)}_a_{max(datas)}.xlsx"
        out_path = os.path.join(root, nome)
        if os.path.abspath(out_path) == os.path.abspath(st["base"]) or os.path.exists(out_path):
            out_path = out_path[:-5] + dt.datetime.now().strftime("_atualizado_%Hh%M") + ".xlsx"
        tmp = os.path.join(st["rotina"], "_gerando.xlsx")
        escrever(st, tmp); shutil.move(tmp, out_path); resumo["saida"] = os.path.basename(out_path)
        leg = os.path.join(root, "Legado"); os.makedirs(leg, exist_ok=True)
        try: shutil.move(st["base"], os.path.join(leg, os.path.basename(st["base"]))); resumo["base_movida_para_legado"] = True
        except Exception as e: resumo["base_movida_para_legado"] = f"não foi possível ({e}); feche o arquivo no Excel e mova à mão"
    for f in st["arquivos"]:
        if f.get("erro"): continue
        proc = os.path.join(os.path.dirname(f["path"]), "Processados"); os.makedirs(proc, exist_ok=True)
        dst = os.path.join(proc, f["nome"])
        if os.path.exists(dst):
            b, e = os.path.splitext(dst); dst = b + dt.datetime.now().strftime("_%Y%m%d%H%M") + e
        shutil.move(f["path"], dst)
    with open(os.path.join(st["rotina"], "log.txt"), "a", encoding="utf-8") as lg:
        lg.write(dt.datetime.now().strftime("%Y-%m-%d %H:%M") + " " + json.dumps(resumo, ensure_ascii=False, default=str) + "\n")
    print(json.dumps(resumo, ensure_ascii=False, indent=1, default=str))

if __name__ == "__main__":
    main()
