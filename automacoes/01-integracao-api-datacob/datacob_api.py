# -*- coding: utf-8 -*-
"""Cliente da API DataCob (PH3A) - autenticação, retentativas e paginação."""

import json
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta
from datetime import time as dtime

APIKEY_PADRAO = ""   # ApiKey do login: informe no config.ini (campo apikey)
TAM_PAGINA = 500   # limite confirmado na API: 500 registros por chamada


class ErroAPI(RuntimeError):
    def __init__(self, msg, status=None):
        super().__init__(msg)
        self.status = status


class DataCob:
    def __init__(self, base_url, login, senha, empresa, pausa=0.15, log=print, apikey_login=None):
        self.base = base_url.rstrip("/")
        self.login, self.senha, self.apikey = login, senha, str(empresa)   # empresa: cabeçalho das consultas
        self.apikey_login = (apikey_login or "").strip() or APIKEY_PADRAO   # chave do corpo do login
        self.pausa, self.log = pausa, log
        self.token, self.prefixo = None, "Bearer "
        self.chamadas = 0
        self.continuar = None     # token de paginação devolvido no cabeçalho 'continue'
        self.expira_em = None     # validade do token (lida do próprio token)
        self._trava = threading.Lock()   # consultas em paralelo: só uma renovação de token por vez

    # ---------------------------------------------------------------- login
    def _renovar(self, token_usado=None, so_se_vencendo=False):
        """Renova o token uma única vez, mesmo com várias consultas em paralelo."""
        with self._trava:
            if so_se_vencendo:
                if self.expira_em and time.time() > self.expira_em - 120:
                    self.autenticar()
            elif token_usado is None or self.token == token_usado:
                self.autenticar()

    def autenticar(self):
        corpo = json.dumps({"Login": self.login, "Password": self.senha,
                            "ApiKey": self.apikey_login}).encode("utf-8")
        # Igual ao Swagger: só o corpo JSON, sem cabeçalho apiKey (o cabeçalho no login gera "Erro crítico")
        req = urllib.request.Request(self.base + "/api/account/v1/login", data=corpo, method="POST",
                                     headers={"Content-Type": "application/json", "Accept": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                bruto = r.read().decode("utf-8")
        except urllib.error.HTTPError as e:
            raise ErroAPI(f"Falha no login (HTTP {e.code}): {e.read().decode('utf-8', 'ignore')[:300]}", e.code)
        except urllib.error.URLError as e:
            raise ErroAPI(f"Sem conexão com o DataCob: {e.reason}")
        self.token = _extrair_token(bruto)
        if not self.token:
            raise ErroAPI("Login respondeu, mas sem token: " + bruto[:200])
        self.expira_em = _validade_token(self.token)
        self.renovacoes = getattr(self, "renovacoes", -1) + 1
        if self.renovacoes:
            self.log(f"  token renovado ({self.renovacoes}ª renovação)")

    # ---------------------------------------------------------------- GET
    def get(self, caminho, **params):
        params = {k: v for k, v in params.items() if v not in (None, "")}
        url = self.base + caminho + ("?" + urllib.parse.urlencode(params) if params else "")
        for tentativa in range(1, 5):
            if self.expira_em and time.time() > self.expira_em - 120:   # renova 2 min antes de vencer
                self._renovar(so_se_vencendo=True)
            tok = self.token
            req = urllib.request.Request(url, headers={"Authorization": self.prefixo + tok,
                                                       "apiKey": self.apikey, "Accept": "application/json"})
            try:
                with urllib.request.urlopen(req, timeout=180) as r:
                    self.chamadas += 1
                    time.sleep(self.pausa)
                    self.continuar = r.headers.get("continue")
                    if r.status == 204:          # 204 = sem registros
                        return None
                    txt = r.read().decode("utf-8")
                    return json.loads(txt) if txt.strip() else None
            except urllib.error.HTTPError as e:
                corpo = e.read().decode("utf-8", "ignore")[:300]
                if e.code == 401 and tentativa == 1 and self.prefixo:
                    self.prefixo = ""          # algumas instalações usam o token sem "Bearer"
                    continue
                if e.code == 401 and tentativa <= 2:
                    self.prefixo = "Bearer "
                    self._renovar(tok)         # token expirado
                    continue
                if e.code == 400 and "autentica" in corpo.lower() and tentativa <= 2:
                    self._renovar(tok)         # DataCob responde 400 (e não 401) quando o token venceu
                    continue
                if e.code == 404:
                    return None
                if e.code == 400 and "permissão" in corpo:
                    raise ErroAPI(f"Sem permissão em {caminho}: {corpo}", 403)
                if e.code in (429, 500, 502, 503, 504) and tentativa < 4:
                    time.sleep(3 * tentativa)
                    continue
                raise ErroAPI(f"HTTP {e.code} em {caminho}: {corpo}", e.code)
            except urllib.error.URLError as e:
                if tentativa < 4:
                    time.sleep(3 * tentativa)
                    continue
                raise ErroAPI(f"Sem conexão em {caminho}: {e.reason}")

    # ------------------------------------------------- consultas por período
    def por_periodo(self, caminho, campo_ini, campo_fim, ini, fim, **params):
        """Consulta um endpoint por período, paginando pelo token 'continue' que a API
        devolve no cabeçalho da resposta. Se a API recusar a chave 'continue'
        ("Chave continue inválida"), divide o período ao meio e tenta de novo,
        até chegar a um dia; num dia só, tenta mais uma vez antes de desistir."""
        try:
            return self._paginar(caminho, campo_ini, campo_fim, ini, fim, **params)
        except ErroAPI as e:
            if "continue" not in str(e).lower():
                raise
            if ini < fim:
                meio = ini + (fim - ini) / 2
                self.log(f"  paginação recusada em {ini:%d/%m}..{fim:%d/%m}; dividindo o período")
                return (self.por_periodo(caminho, campo_ini, campo_fim, ini, meio, **params) +
                        self.por_periodo(caminho, campo_ini, campo_fim, meio + timedelta(days=1), fim, **params))
            time.sleep(5)
            return self._paginar(caminho, campo_ini, campo_fim, ini, fim, **params)

    def por_dia(self, caminho, campo_ini, campo_fim, dia, **params):
        """Lê UM dia, paginando pelo 'continue'. Se a API recusar a chave no meio, divide o dia
        em blocos de horas (a API aceita data e hora no filtro) e lê cada bloco; um bloco que
        ainda falhe é dividido de novo, até 15 minutos. O que não der para ler fica marcado
        como incompleto, guardando o que foi lido. Retorna (registros, completo, erro)."""
        self._erro_dia = None
        regs = []
        ini = datetime.combine(dia, dtime(0, 0, 0))
        fim = datetime.combine(dia, dtime(23, 59, 59))
        completo = self._ler_bloco(caminho, campo_ini, campo_fim, ini, fim, regs, params, nivel=0)
        # remove repetidos (um bloco relido pode trazer registros já lidos)
        vistos, unicos = set(), []
        for r in regs:
            chave = r.get("IdRecibo") if isinstance(r, dict) else None
            if chave is None or chave not in vistos:
                vistos.add(chave)
                unicos.append(r)
        return unicos, completo, self._erro_dia

    def _ler_bloco(self, caminho, ci, cf, ini, fim, regs, params, nivel):
        parcial = []
        try:
            self._paginar_dt(caminho, ci, cf, ini, fim, parcial, params)
            regs += parcial
            return True
        except ErroAPI as e:
            if "continue" not in str(e).lower():
                raise
            self._erro_dia = str(e)
        if fim - ini > timedelta(minutes=15):
            partes = 4
            passo = (fim - ini + timedelta(seconds=1)) / partes
            if nivel == 0:
                self.log(f"  paginação recusada em {ini:%d/%m/%Y} após {len(parcial)} registro(s); "
                         f"lendo o dia em blocos de horas")
            ok = True
            for k in range(partes):
                a = ini + passo * k
                b = (ini + passo * (k + 1)) - timedelta(seconds=1) if k < partes - 1 else fim
                ok = self._ler_bloco(caminho, ci, cf, a.replace(microsecond=0), b.replace(microsecond=0),
                                     regs, params, nivel + 1) and ok
            return ok
        # bloco de até 15 min que ainda falha: uma nova tentativa, depois guarda o parcial
        time.sleep(3)
        segunda = []
        try:
            self._paginar_dt(caminho, ci, cf, ini, fim, segunda, params)
            regs += segunda
            return True
        except ErroAPI as e:
            self._erro_dia = str(e)
            regs += segunda if len(segunda) > len(parcial) else parcial
            self.log(f"  bloco {ini:%d/%m %H:%M}-{fim:%H:%M} não pôde ser lido por completo")
            return False

    def _paginar_dt(self, caminho, ci, cf, ini, fim, acumulador, params):
        base = {ci: ini.strftime("%Y-%m-%dT%H:%M:%S"), cf: fim.strftime("%Y-%m-%dT%H:%M:%S"),
                "quantidadeRegistros": TAM_PAGINA, **params}
        vistos = set()
        pag = lista(self.get(caminho, **base))
        while True:
            acumulador += pag
            cont = self.continuar
            if len(pag) < TAM_PAGINA or not cont or cont in vistos:
                return acumulador
            vistos.add(cont)
            pag = lista(self.get(caminho, **base, **{"continue": cont}))

    def _paginar(self, caminho, campo_ini, campo_fim, ini, fim, acumulador=None, **params):
        base = {campo_ini: ini.isoformat(), campo_fim: f"{fim.isoformat()}T23:59:59",
                "quantidadeRegistros": TAM_PAGINA, **params}
        todos = acumulador if acumulador is not None else []
        vistos = set()
        pag = lista(self.get(caminho, **base))
        while True:
            todos += pag
            cont = self.continuar
            if len(pag) < TAM_PAGINA or not cont or cont in vistos:
                return todos
            vistos.add(cont)
            pag = lista(self.get(caminho, **base, **{"continue": cont}))


# ------------------------------------------------------------------ helpers
def lista(resp):
    if resp is None:
        return []
    if isinstance(resp, list):
        return resp
    if isinstance(resp, dict):
        for v in resp.values():
            if isinstance(v, list):
                return v
        return [resp]
    return []


def _validade_token(token):
    """Lê o campo 'exp' do token (JWT). Se não conseguir, assume 15 minutos."""
    import base64
    try:
        carga = token.split(".")[1]
        dado = json.loads(base64.urlsafe_b64decode(carga + "=" * (-len(carga) % 4)))
        return float(dado["exp"])
    except Exception:
        return time.time() + 15 * 60


def _extrair_token(bruto):
    try:
        dado = json.loads(bruto)
    except ValueError:
        return bruto.strip().strip('"') or None
    if isinstance(dado, str):
        return dado
    if isinstance(dado, dict):
        for k in ("access_token", "token", "Token", "AccessToken", "accessToken"):
            if dado.get(k):
                return dado[k]
        for v in dado.values():
            if isinstance(v, dict):
                t = _extrair_token(json.dumps(v))
                if t:
                    return t
    return None


def dias_entre(ini, fim):
    atual = ini
    while atual <= fim:
        yield atual
        atual += timedelta(days=1)


def janelas_semanais(ini, fim):
    """Quebra [ini, fim] em janelas de 7 dias (menos páginas por consulta)."""
    atual = ini
    while atual <= fim:
        yield atual, min(atual + timedelta(days=6), fim)
        atual += timedelta(days=7)


def janelas_mensais(ini, fim):
    """Quebra [ini, fim] em janelas de até um mês."""
    atual = ini
    while atual <= fim:
        prox = (atual.replace(day=1) + timedelta(days=32)).replace(day=1)
        yield atual, min(prox - timedelta(days=1), fim)
        atual = prox
