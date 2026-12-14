# -*- coding: utf-8 -*-
"""Demonstração: roda o fluxo completo com uma API DataCob simulada (dados fictícios)."""

import configparser
import os
import random
from datetime import date, timedelta

import banco
import relatorios
import sincronizar as s
from datacob_api import ErroAPI

random.seed(42)
HOJE = date.today()
GRUPOS = {553: "FIDC Alfa", 554: "Consignado Público", 601: "Cartão Benefício"}
CLIENTES = {553: ["FUNDO ALFA I", "FUNDO ALFA II"], 554: ["FUNDO BETA"], 601: ["FUNDO GAMA", "FUNDO BETA"]}


class APISimulada:
    chamadas = 0

    def __init__(self):
        self.contratos = {}
        n = 0
        for g, clis in GRUPOS.items():
            for _ in range({553: 420, 554: 260, 601: 180}[g]):
                n += 1
                nr = f"{g}{n:06d}"
                cli = random.choice(CLIENTES[g])
                inicio = HOJE - timedelta(days=random.randint(60, 900))
                valor = round(random.uniform(80, 900), 2)
                qtd = random.choice([12, 24, 36, 48, 60, 72, 84])
                perfil = random.random()   # define o comportamento de pagamento
                parcelas = []
                for i in range(1, qtd + 1):
                    venc = inicio + timedelta(days=30 * i)
                    pago = venc < HOJE and (perfil > 0.30 or (perfil > 0.12 and venc < HOJE - timedelta(days=200 * perfil)))
                    if venc < HOJE - timedelta(days=int(900 * perfil)) and perfil < 0.12:
                        pago = False
                    parcelas.append({"Id_Parcela": int(nr) * 100 + i, "Nr_Parcela": i, "Plano": qtd,
                                     "Dt_Vencimento": venc.isoformat() + "T00:00:00", "Vl_Original": valor,
                                     "Vl_Saldo": 0.0 if pago else valor, "Status": "Paga" if pago else "Aberta",
                                     "Descricao_Tipo_Parcela": "Normal", "Pagamento": venc if pago else None})
                self.contratos[(g, nr)] = {"cli": cli, "inicio": inicio, "parcelas": parcelas,
                                           "cpf": f"{random.randint(10**10, 10**11 - 1)}",
                                           "nome": f"Financiado {n:04d}"}

    def get(self, caminho, **p):
        self.chamadas += 1
        if "obter-grupos" in caminho:
            return [{"Id_Grupo": g, "Descricao": d} for g, d in GRUPOS.items()]
        if "clientes-por-grupo" in caminho:
            return [{"IdCliente": i, "IdGrupo": p["idGrupo"], "Razao": c, "NomeResumido": c}
                    for i, c in enumerate(CLIENTES[p["idGrupo"]], 1)]
        if "obter-contrato" in caminho and p.get("cpfCnpj"):
            achados = [(nr, c) for (g, nr), c in self.contratos.items()
                       if c and g == p["idGrupo"] and c["cpf"] == p["cpfCnpj"]]
            if not achados:
                return None
            return {"Id_Financiado": 1, "Nome": achados[0][1]["nome"], "CpfCnpj": p["cpfCnpj"], "Id_Grupo": p["idGrupo"],
                    "Contratos": [{"Id_Contrato": int(nr), "Numero_Contrato": nr, "Nome_Resumido_Cliente": c["cli"],
                                   "Fase": "Cobrança", "Contrato_Aberto": True,
                                   "Dados_Auxiliares": [{"key": "Convenio", "value": ["Prefeitura A", "Governo B", "INSS"][int(nr) % 3]},
                                                        {"key": "ValorMinimo", "value": "475.00"}],
                                   "Parcelas": [{k: v for k, v in x.items() if k != "Pagamento"} for x in c["parcelas"]]}
                                  for nr, c in achados]}
        if "obter-contrato" in caminho:
            c = self.contratos.get((p["idGrupo"], p["numeroContrato"]))
            if c is None:
                return None
            return {"Id_Financiado": 1, "Nome": c["nome"], "CpfCnpj": c["cpf"], "Id_Grupo": p["idGrupo"],
                    "Contratos": [{"Id_Contrato": int(p["numeroContrato"]), "Numero_Contrato": p["numeroContrato"],
                                   "Nome_Resumido_Cliente": c["cli"], "Fase": "Cobrança", "Contrato_Aberto": True,
                                   "Dados_Auxiliares": [{"key": "Convenio", "value": ["Prefeitura A", "Governo B", "INSS"][int(p['numeroContrato']) % 3]}],
                                   "Parcelas": [{k: v for k, v in x.items() if k != "Pagamento"} for x in c["parcelas"]]}]}
        return []

    def por_dia(self, caminho, ci, cf, dia, idGrupo=None):
        return self.por_periodo(caminho, ci, cf, dia, dia, idGrupo=idGrupo), True, None

    def por_periodo(self, caminho, ci, cf, ini, fim, idGrupo=None):
        self.chamadas += 1
        if "recibos" in caminho:
            out = []
            for (g, nr), c in self.contratos.items():
                if g != idGrupo or c is None:
                    continue
                for x in c["parcelas"]:
                    if x["Pagamento"] and ini <= x["Pagamento"] <= fim and x["Pagamento"] >= HOJE - timedelta(days=120):
                        out.append({"IdRecibo": x["Id_Parcela"], "DataPagamento": x["Pagamento"].isoformat(),
                                    "ValorPago": x["Vl_Original"], "TipoPagamento": "Boleto",
                                    "Contratos": [{"NumeroContrato": nr}]})
            return out
        return []


def executar(pasta):
    banco_arq = os.path.join(pasta, "demo.db")
    if os.path.exists(banco_arq):
        os.remove(banco_arq)
    os.makedirs(os.path.join(pasta, "logs"), exist_ok=True)
    cfg = configparser.ConfigParser()
    cfg.read_dict({"geral": {"banco": "demo.db", "desde": (HOJE - timedelta(days=900)).isoformat()},
                   "datacob": {"grupos": ""}, "email": {"enviar": "nao"}})
    con = banco.conectar(banco_arq)
    ex = s.Execucao(con, "demo")
    api = APISimulada()
    s.atualizar_grupos_clientes(api, con, ex)
    grupos = s.grupos_ativos(cfg, con)
    # base de CPFs simulada (como o arquivo lista_contratos do uso real) + 1 CPF inexistente
    for (g, nr), c in api.contratos.items():
        banco.registrar_documento(con, g, c["cpf"], "lista")
    banco.registrar_documento(con, 553, "00000000000", "lista")
    con.commit()
    tocados = s.descobrir_por_periodo(api, con, ex, grupos, HOJE - timedelta(days=120), HOJE)
    ja = s.consultar_documentos(api, con, ex, s.documentos_alvo(con, todos=True))
    s.consultar_contratos(api, con, ex, (tocados | s.pendentes(con)) - ja)
    ex.log("Gerando 90 dias de fotos diárias simuladas para o gráfico de evolução...")
    for d in range(89, 0, -1):
        banco.gerar_foto(con, HOJE - timedelta(days=d), registrar_mudancas=(d == 89))
    banco.gerar_foto(con, HOJE)
    alertas = s.conferir_completude(con, ex)
    saidas = relatorios.gerar_tudo(con, cfg, alertas, ex.log, pasta, demo=True)
    ex.fechar(api, "ok", "demo", (HOJE, HOJE))
    ex.log(f"Demonstração pronta em: {saidas['pasta']}")
