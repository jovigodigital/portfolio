"""Gera uma pasta de demonstração com extratos FICTÍCIOS do Arbi (CSV), BB e C6 (xlsx).

Uso:  python gerar_exemplo.py            -> cria ./demo com a estrutura esperada pelo robô
Depois: python ../_Rotina/consolidar_arbi.py demo executar
"""
import os, sys, csv, random, datetime as dt, shutil
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "_Rotina"))
import consolidar_arbi as C

random.seed(7)
RAIZ = os.path.join(os.path.dirname(os.path.abspath(__file__)), "demo")
shutil.rmtree(RAIZ, ignore_errors=True)
for p in ("_Rotina", "Entrada Arbi", "Entrada BB", "Entrada C6"):
    os.makedirs(os.path.join(RAIZ, p))

def cnpj(base8):                      # CNPJ fictício com dígito verificador válido
    b = base8 + "0001"; return b + C.dv_cnpj(b)
EMPRESAS = [(cnpj(f"{n}" * 8), nome) for n, nome in
            [(1, "EMPRESA A LTDA"), (2, "EMPRESA A FILIAL"), (3, "EMPRESA B S/A"), (5, "PREFEITURA EXEMPLO"), (6, "COOPERATIVA MODELO")]]
INICIO = dt.date(2026, 11, 2)
dias = [INICIO + dt.timedelta(d) for d in range(26) if (INICIO + dt.timedelta(d)).weekday() < 5]

# base vazia (o robô sempre parte da última planilha consolidada)
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Extrato Consolidado"; ws.append(C.HEAD)
wb.save(os.path.join(RAIZ, "Extratos_Consolidados_ARBI_BB_C6_inicial.xlsx"))

# Arbi: CSV de fechamento diário
conta = "0012345678"
for d in dias[:8]:
    nome = f"EXTRATOCSV_{conta}_{d:%Y%m%d}_FECHAMENTO_DIARIO.csv"
    with open(os.path.join(RAIZ, "Entrada Arbi", nome), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["CONTACORRENTE", "DATA_MOVIMENTACAO", "NATUREZA", "CODHIST", "HISTORICO_DESCRICAO", "COMPLEMENTO",
                    "VALOR", "SALDO", "NUMERO_DOCUMENTO", "CODIGO_AGENCIA", "CGC_CPF_CTP", "NOME_CTP"])
        saldo = 50000.0
        for i in range(random.randint(3, 7)):
            c, nm = random.choice(EMPRESAS); nat = random.choice("CCCD")
            v = round(random.uniform(500, 25000), 2); saldo += v if nat == "C" else -v
            hist = "PIX RECEBIDO" if nat == "C" else "TED ENVIADA"
            w.writerow([conta, d.strftime("%d/%m/%Y"), nat, "1201" if nat == "C" else "2105", hist, f"{hist} {nm}",
                        f"{v:.2f}".replace(".", ","), f"{saldo:.2f}".replace(".", ","), f"{random.randint(10**5, 10**6)}", "1", c, nm])

# BB: extrato xlsx do internet banking
wb = openpyxl.Workbook(); ws = wb.active
ws.append(["Agência", "1234-5", "Conta corrente", "98765-4"]); ws.append([])
ws.append(["Data", "Data Balancete", "Agência Origem", "Lote", "Número Documento", "Cód. Histórico", "Histórico", "Valor R$", "Inf.", "Detalhamento Hist."])
ws.append([dias[0].strftime("%d/%m/%Y"), "", "", "", "", "", "Saldo Anterior", "10000,00", "C", ""])
saldo = 10000.0
for d in dias:
    c, nm = random.choice(EMPRESAS); v = round(random.uniform(300, 9000), 2); dc = random.choice("CCD")
    saldo += v if dc == "C" else -v
    ws.append([d.strftime("%d/%m/%Y"), d.strftime("%d/%m/%Y"), "0001", "14020", str(random.randint(1000, 9999)), "821" if dc == "C" else "144",
               "Pix - Recebido" if dc == "C" else "Pagamento de Boleto", f"{v:.2f}".replace(".", ","), dc, f"{nm} {C.fmt_cnpj(c)}"])
ws.append([dias[-1].strftime("%d/%m/%Y"), "", "", "", "", "", "S A L D O", f"{abs(saldo):.2f}".replace(".", ","), "C" if saldo >= 0 else "D", ""])
wb.save(os.path.join(RAIZ, "Entrada BB", "extrato_bb_novembro.xlsx"))

# C6: extrato xlsx
wb = openpyxl.Workbook(); ws = wb.active
ws.append(["Extrato de conta corrente"]); ws.append(["Agência: 1 / Conta: 55554444"]); ws.append([])
ws.append(["Data Lançamento", "Data Contábil", "Título", "Descrição", "Entrada(R$)", "Saída(R$)", "Convênio"])
for d in dias[::2]:
    c, nm = random.choice(EMPRESAS); v = round(random.uniform(1000, 15000), 2)
    ws.append([d.strftime("%d/%m/%Y"), d.strftime("%d/%m/%Y"), "Recebimento convênio", f"REPASSE {nm} {c}", v, 0, "CONV-01"])
wb.save(os.path.join(RAIZ, "Entrada C6", "extrato_c6_novembro.xlsx"))
print("Pasta de demonstração criada em", RAIZ)
