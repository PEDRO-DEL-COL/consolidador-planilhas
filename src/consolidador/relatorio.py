"""Relatórios: resumos (cálculo puro) e escrita do Excel/CSV de saída."""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from .log import RegistroLog, para_dataframe

MESES_PT = ["jan", "fev", "mar", "abr", "mai", "jun",
            "jul", "ago", "set", "out", "nov", "dez"]

FMT_DATA = "DD/MM/YYYY"
FMT_DINHEIRO = '"R$" #,##0.00'
FMT_QTD = "#,##0"

CABECALHOS_BASE = {
    "data": "Data", "loja": "Loja", "produto": "Produto", "categoria": "Categoria",
    "quantidade": "Quantidade", "preco_unitario": "Preço unitário",
    "valor_total": "Valor total", "vendedor": "Vendedor",
    "arquivo_origem": "Arquivo de origem", "aba_origem": "Aba de origem",
    "linha_origem": "Linha de origem",
}
CABECALHOS_LOG = {
    "arquivo": "Arquivo", "aba": "Aba", "status": "Status", "linhas_lidas": "Linhas lidas",
    "linhas_validas": "Linhas válidas", "linhas_descartadas": "Linhas descartadas",
    "mensagem": "Mensagem",
}
CABECALHOS_RESUMO = {"loja": "Loja", "faturamento": "Faturamento", "quantidade": "Quantidade",
                     "vendas": "Vendas", "ticket_medio": "Ticket médio"}

PREENCHIMENTO_STATUS = {
    "OK": PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"),
    "AVISO": PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C"),
    "ERRO": PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE"),
}
LARGURA_MAX = 60


# ---------------------------------------------------------------- cálculo

def resumo_por_loja(base: pd.DataFrame) -> pd.DataFrame:
    """Faturamento, quantidade, nº de vendas e ticket médio por loja."""
    colunas = ["loja", "faturamento", "quantidade", "vendas", "ticket_medio"]
    if base.empty:
        return pd.DataFrame(columns=colunas)
    g = base.groupby("loja", sort=True).agg(
        faturamento=("valor_total", "sum"), quantidade=("quantidade", "sum"),
        vendas=("valor_total", "size")).reset_index()
    g["faturamento"] = g["faturamento"].round(2)
    g["ticket_medio"] = (g["faturamento"] / g["vendas"]).round(2)
    return g[colunas]


def rotulo_mes(periodo: pd.Period) -> str:
    """Rótulo em português, ex.: 'ago/2026'."""
    return f"{MESES_PT[periodo.month - 1]}/{periodo.year}"


def resumo_por_mes(base: pd.DataFrame) -> pd.DataFrame:
    """Faturamento por loja (linhas) e mês (colunas), com coluna final `Total`."""
    if base.empty:
        return pd.DataFrame(columns=["loja", "Total"])
    meses = base["data"].dt.to_period("M")
    p = base.assign(_mes=meses).pivot_table(index="loja", columns="_mes", values="valor_total",
                                            aggfunc="sum", fill_value=0.0)
    p = p.reindex(sorted(p.columns), axis=1).round(2)
    p.columns = [rotulo_mes(c) for c in p.columns]
    p["Total"] = p.sum(axis=1).round(2)
    p.columns.name = None
    return p.sort_index().reset_index()


# ---------------------------------------------------------------- escrita

def _limpar(v):
    """Converte para valor seguro de célula: NaN/NaT -> None, sem caracteres de controle."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if hasattr(v, "item") and not isinstance(v, str):
        v = v.item()
    if isinstance(v, str):
        return ILLEGAL_CHARACTERS_RE.sub("", v)
    return v


def _texto_exibido(v, formato: str | None) -> str:
    """Aproximação do texto que o Excel mostra, para dimensionar a coluna."""
    if v is None:
        return ""
    if formato == FMT_DATA:
        return "00/00/0000"
    if formato == FMT_DINHEIRO:
        return f"R$ {v:,.2f}"
    if formato == FMT_QTD:
        return f"{v:,.0f}"
    return str(v)


def _escrever_aba(wb: Workbook, nome: str, tabela: str, df: pd.DataFrame, formatos: dict[str, str],
                  total: list | None = None, quebrar: set[str] = frozenset()) -> Worksheet:
    """Escreve `df` (cabeçalhos já finais) como Tabela do Excel; `total` vira linha abaixo."""
    ws = wb.create_sheet(nome)
    cabecalhos = [str(c) for c in df.columns]
    ws.append(cabecalhos)
    linhas = [[_limpar(v) for v in r] for r in df.itertuples(index=False, name=None)]
    for i, r in enumerate(linhas, start=2):
        ws.append(r)
        for j, v in enumerate(r, start=1):
            # Texto vindo das planilhas do cliente nunca vira fórmula (ex.: "=HYPERLINK(...)").
            if isinstance(v, str) and v.startswith("="):
                ws.cell(i, j).data_type = "s"
    fim = len(linhas) + 1

    fmts = [formatos.get(c) for c in cabecalhos]
    for j, (c, fmt) in enumerate(zip(cabecalhos, fmts), start=1):
        if fmt:
            for i in range(2, fim + 1):
                ws.cell(i, j).number_format = fmt
        if c in quebrar:
            for i in range(2, fim + 1):
                ws.cell(i, j).alignment = Alignment(wrap_text=True, vertical="top")

    larguras = [len(c) for c in cabecalhos]
    for j, fmt in enumerate(fmts):
        if linhas:
            # set() deduplica valores repetidos (categorias, lojas) para ser rápido
            m = max(len(_texto_exibido(v, fmt)) for v in {r[j] for r in linhas})
            larguras[j] = max(larguras[j], m)

    if total is not None and linhas:
        ws.append(total)
        for j, (v, fmt) in enumerate(zip(total, fmts), start=1):
            c = ws.cell(fim + 1, j)
            c.font = Font(bold=True)
            if fmt:
                c.number_format = fmt
            larguras[j - 1] = max(larguras[j - 1], len(_texto_exibido(v, fmt)))

    if linhas:  # tabela sem linhas de dados corrompe o arquivo
        t = Table(displayName=tabela, ref=f"A1:{get_column_letter(len(cabecalhos))}{fim}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)
    else:
        for c in ws[1]:
            c.font = Font(bold=True)

    for j, w in enumerate(larguras, start=1):
        ws.column_dimensions[get_column_letter(j)].width = min(w + 2, LARGURA_MAX)
    ws.freeze_panes = "A2"
    return ws


def _linha_total_resumo(df: pd.DataFrame) -> list:
    fat = round(float(df["faturamento"].sum()), 2)
    qtd = float(df["quantidade"].sum())
    vendas = int(df["vendas"].sum())
    ticket = round(fat / vendas, 2) if vendas else 0.0
    return ["Total", fat, qtd, vendas, ticket]


def escrever_excel(base: pd.DataFrame, registros_log: list[RegistroLog], caminho: Path) -> Path:
    """Gera o Excel com as abas Base_Consolidada, Resumo_Loja, Resumo_Mes e Log."""
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)

    b = base.rename(columns=CABECALHOS_BASE)
    _escrever_aba(wb, "Base_Consolidada", "tbBase", b, {
        "Data": FMT_DATA, "Preço unitário": FMT_DINHEIRO, "Valor total": FMT_DINHEIRO,
        "Quantidade": FMT_QTD})

    rl = resumo_por_loja(base)
    _escrever_aba(wb, "Resumo_Loja", "tbResumoLoja", rl.rename(columns=CABECALHOS_RESUMO), {
        "Faturamento": FMT_DINHEIRO, "Ticket médio": FMT_DINHEIRO, "Quantidade": FMT_QTD,
        "Vendas": FMT_QTD}, total=_linha_total_resumo(rl) if not rl.empty else None)

    rm = resumo_por_mes(base).rename(columns={"loja": "Loja"})
    fmt_mes = {c: FMT_DINHEIRO for c in rm.columns if c != "Loja"}
    total_mes = (["Total"] + [round(float(rm[c].sum()), 2) for c in rm.columns[1:]]
                 if not rm.empty else None)
    _escrever_aba(wb, "Resumo_Mes", "tbResumoMes", rm, fmt_mes, total=total_mes)

    lg = para_dataframe(registros_log).rename(columns=CABECALHOS_LOG)
    ws = _escrever_aba(wb, "Log", "tbLog", lg, {
        "Linhas lidas": FMT_QTD, "Linhas válidas": FMT_QTD, "Linhas descartadas": FMT_QTD},
        quebrar={"Mensagem"})
    col_status = list(lg.columns).index("Status") + 1
    for i in range(2, len(lg) + 2):
        c = ws.cell(i, col_status)
        if c.value in PREENCHIMENTO_STATUS:
            c.fill = PREENCHIMENTO_STATUS[c.value]

    wb.save(caminho)
    return caminho


def escrever_csv(base: pd.DataFrame, caminho: Path) -> Path:
    """CSV da base (`;` como separador, vírgula decimal, datas dd/mm/aaaa, UTF-8 com BOM)."""
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    saida = base.copy()
    saida["data"] = saida["data"].dt.strftime("%d/%m/%Y")
    saida.rename(columns=CABECALHOS_BASE).to_csv(
        caminho, sep=";", decimal=",", index=False, encoding="utf-8-sig")
    return caminho
