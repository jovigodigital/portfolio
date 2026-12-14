"""Classificação do tipo de pagamento dos recibos do DataCob em "tipo de baixa".

A partir de 15/10/2026 (data de EMISSÃO do recibo) o campo TipoPagamento do DataCob passou a ser usado
para indicar o motivo da baixa. Recibos emitidos antes disso ficam como "Sem classificação".

Usado pelo painel da carteira (mostra todos, separados), pelo fechamento e pelo report semanal
(que podem ser filtrados com --tipos-baixa CHAVE,CHAVE,...).
"""
import re

INICIO_CLASSIFICACAO = "2026-10-15"

# chave -> (nome exibido, códigos do DataCob)
TIPOS = {
    "quitacao":   ("Quitação/Antecipação/Cobrança", ("B", "P")),
    "repasse":    ("Repasse convênio", ("S",)),
    "refin":      ("Refinanciamento", ("D",)),
    "venda":      ("Venda de Carteira", ("N",)),
    "operacional": ("Baixa Operacional", ("E",)),
    "cancel7":    ("Cancelamento 7 dias", ("T",)),
    "serasa":     ("Serasa", ("C",)),
    "outros":     ("Outros códigos", ()),          # R, W ou vazio depois de 15/10
    "sem_class":  ("Sem classificação (antes de 15/10)", ()),
}
ORDEM = list(TIPOS)
_POR_CODIGO = {c: k for k, (_, cods) in TIPOS.items() for c in cods}


def classificar(tipo_pagamento, data_emissao):
    """Chave do tipo de baixa de um recibo."""
    em = str(data_emissao or "")[:10]
    if not em or em < INICIO_CLASSIFICACAO:
        return "sem_class"
    return _POR_CODIGO.get(str(tipo_pagamento or "").strip().upper(), "outros")


def nome(chave):
    return TIPOS.get(chave, (chave,))[0]


def ler_filtro(argv, padrao=None):
    """Lê --tipos-baixa a,b,c do argv (e remove os itens do argv). Sem o argumento: padrao (None = todos)."""
    sel = padrao
    if "--tipos-baixa" in argv:
        i = argv.index("--tipos-baixa")
        argv.pop(i)
        val = argv.pop(i) if i < len(argv) else ""
        sel = [x.strip() for x in re.split(r"[,;]", val) if x.strip()]
    if sel is None or "todos" in sel:
        return None
    desconhecidos = [x for x in sel if x not in TIPOS]
    if desconhecidos:
        raise SystemExit(f"Tipo de baixa desconhecido: {', '.join(desconhecidos)}. Use: {', '.join(ORDEM)}")
    return set(sel)


def descrever(sel):
    return "todos os tipos de baixa" if not sel else ", ".join(nome(k) for k in ORDEM if k in sel)


def sql_classe(col_tipo="r.tipo_pagamento", col_emissao="r.data_emissao"):
    """Expressão SQL (SQLite) que devolve a chave do tipo de baixa."""
    casos = " ".join(f"WHEN '{c}' THEN '{k}'" for c, k in _POR_CODIGO.items())
    return (f"(CASE WHEN COALESCE(substr({col_emissao},1,10),'') < '{INICIO_CLASSIFICACAO}' THEN 'sem_class' "
            f"ELSE (CASE upper(trim(COALESCE({col_tipo},''))) {casos} ELSE 'outros' END) END)")
