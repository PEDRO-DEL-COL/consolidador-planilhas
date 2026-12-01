"""Gera as planilhas fictícias da Rede Sabor da Serra (12 lojas x 3 meses).

As planilhas são propositalmente bagunçadas (nomes de coluna diferentes,
títulos antes do cabeçalho, formatos de número e data variados, linha de
total, linhas vazias, CSV, arquivo corrompido...). Junto delas é gerado o
`_gabarito.json`, com o resultado esperado por arquivo.

Uso:  python scripts/gerar_dados.py
"""
from __future__ import annotations

import calendar
import csv
import json
import random
import re
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import NamedTuple

from faker import Faker
from openpyxl import Workbook

SEED = 42
RAIZ = Path(__file__).resolve().parents[1]
DATA_FIXA = datetime(2026, 11, 1)

# ---------------------------------------------------------------------------
# Catálogo (produto, categoria, preço base)
# ---------------------------------------------------------------------------
CATALOGO = [
    ("Pão francês (kg)", "Pães", 16.90),
    ("Pão de forma", "Pães", 9.50),
    ("Baguete", "Pães", 7.00),
    ("Sonho", "Doces", 7.50),
    ("Brigadeiro", "Doces", 4.00),
    ("Torta de limão (fatia)", "Doces", 11.00),
    ("Coxinha", "Salgados", 8.00),
    ("Pastel de queijo", "Salgados", 9.00),
    ("Empada de frango", "Salgados", 7.50),
    ("Pão de queijo (unid.)", "Salgados", 3.50),
    ("Café expresso", "Bebidas", 6.50),
    ("Suco de laranja", "Bebidas", 8.50),
    ("Refrigerante lata", "Bebidas", 6.00),
    ("Bolo de fubá", "Bolos", 22.00),
    ("Bolo de cenoura (fatia)", "Bolos", 9.00),
]

# ---------------------------------------------------------------------------
# Perfis de nomes de coluna (chave lógica -> nome na planilha)
# ---------------------------------------------------------------------------
PERFIS = {
    "A": {"data": "Data", "loja": "Loja", "produto": "Produto", "categoria": "Categoria",
          "quantidade": "Qtd", "preco_unitario": "Preço", "valor_total": "Total",
          "vendedor": "Vendedor"},
    "B": {"data": "Dt. Venda", "loja": "Filial", "produto": "Descrição", "categoria": "Grupo",
          "quantidade": "Quantidade", "preco_unitario": "Vlr Unit", "valor_total": "Vlr Total",
          "vendedor": "Operador"},
    "C": {"data": "DATA_VENDA", "loja": "UNIDADE", "produto": "DESC_PRODUTO", "categoria": "SEÇÃO",
          "quantidade": "QTDE", "preco_unitario": "VALOR UNITÁRIO", "valor_total": "VALOR",
          "vendedor": "ATENDENTE"},
    "D": {"data": "dia", "loja": "loja ", "produto": "item", "categoria": "categoria",
          "quantidade": "quantidade", "preco_unitario": "preço", "valor_total": "total",
          "vendedor": "atendente"},
}

TITULOS = ["RELATÓRIO DE VENDAS – LOJA {loja:02d}", "Rede Sabor da Serra",
           "Período: {mm}/{aaaa}", ""]
# 0 -> nenhum; 2 -> relatório + rede; 3 -> + período; 4 -> + linha vazia
QTD_TITULOS = {0: 0, 2: 2, 3: 3, 4: 4}


class Arquivo(NamedTuple):
    loja: int
    mes: str            # "AAAA-MM"
    ext: str            # "xlsx" | "csv"
    perfil: str         # A | B | C | D
    titulo: int         # linhas de título antes do cabeçalho: 0, 2, 3, 4
    num: str            # float | br | rs | us
    data: str           # texto_br | texto_iso | serial | nativa
    rotulo_total: str | None   # None = sem linha de total
    vazias: int         # linhas vazias no meio
    col_loja: int       # 0 = sem coluna; 1 = "Loja 07"; 2 = " Loja 07 "
    col_vtot: bool      # tem coluna valor_total?
    col_vend: bool      # tem coluna vendedor?
    divergencia: bool   # valor_total de 1 linha com +R$ 1,00
    especial: str = ""  # "" | "corrompido" | "sem_data"


# Tabela FIXA: uma entrada por arquivo (36).
CONFIG: list[Arquivo] = [
    Arquivo(1, "2026-08", "xlsx", "A", 3, "br", "serial", "TOTAL GERAL", 0, 1, True, True, False),
    Arquivo(1, "2026-09", "xlsx", "B", 0, "float", "nativa", None, 2, 0, True, False, False),
    Arquivo(1, "2026-10", "csv", "C", 2, "br", "texto_br", "Total", 0, 1, True, True, False),
    Arquivo(2, "2026-08", "xlsx", "D", 4, "us", "texto_iso", None, 1, 2, False, True, False),
    Arquivo(2, "2026-09", "xlsx", "A", 0, "rs", "texto_br", "SUBTOTAL", 0, 0, True, True, False),
    Arquivo(2, "2026-10", "xlsx", "C", 3, "float", "serial", None, 3, 1, True, False, False),
    Arquivo(3, "2026-08", "xlsx", "B", 2, "br", "nativa", "TOTAL GERAL", 0, 1, True, False, False),
    Arquivo(3, "2026-09", "xlsx", "D", 0, "float", "texto_br", None, 0, 0, True, True, True),
    Arquivo(3, "2026-10", "xlsx", "A", 4, "us", "serial", "Total", 2, 1, True, True, False),
    Arquivo(4, "2026-08", "csv", "B", 3, "br", "texto_br", None, 1, 0, True, False, False),
    Arquivo(4, "2026-09", "xlsx", "C", 0, "rs", "texto_iso", "TOTAL GERAL", 0, 2, True, True, False),
    Arquivo(4, "2026-10", "xlsx", "D", 2, "float", "nativa", None, 0, 1, True, True, False),
    Arquivo(5, "2026-08", "xlsx", "A", 4, "br", "texto_iso", "SUBTOTAL", 1, 0, True, True, False),
    Arquivo(5, "2026-09", "xlsx", "B", 0, "float", "serial", None, 0, 1, True, False, False, "corrompido"),
    Arquivo(5, "2026-10", "xlsx", "C", 3, "us", "nativa", "Total", 0, 1, True, True, False),
    Arquivo(6, "2026-08", "xlsx", "D", 0, "br", "texto_br", None, 2, 0, True, False, False),
    Arquivo(6, "2026-09", "csv", "A", 4, "br", "texto_iso", "TOTAL GERAL", 0, 1, True, True, False),
    Arquivo(6, "2026-10", "xlsx", "B", 2, "rs", "serial", None, 0, 0, False, False, False),
    Arquivo(7, "2026-08", "xlsx", "C", 3, "float", "nativa", "Total", 1, 1, True, True, False),
    Arquivo(7, "2026-09", "xlsx", "A", 0, "us", "texto_br", None, 0, 2, True, False, False),
    Arquivo(7, "2026-10", "xlsx", "D", 4, "br", "serial", "SUBTOTAL", 3, 1, True, True, False),
    Arquivo(8, "2026-08", "xlsx", "B", 2, "float", "texto_iso", None, 0, 0, True, False, False),
    Arquivo(8, "2026-09", "xlsx", "C", 0, "rs", "nativa", "TOTAL GERAL", 1, 1, True, True, False),
    Arquivo(8, "2026-10", "csv", "D", 3, "br", "texto_br", None, 0, 1, True, True, False),
    Arquivo(9, "2026-08", "csv", "A", 0, "br", "texto_iso", "Total", 2, 0, True, True, False),
    Arquivo(9, "2026-09", "xlsx", "B", 4, "us", "serial", "TOTAL GERAL", 0, 1, False, True, False),
    Arquivo(9, "2026-10", "xlsx", "C", 2, "float", "nativa", "TOTAL GERAL", 0, 0, True, False, False),
    Arquivo(10, "2026-08", "xlsx", "D", 3, "rs", "texto_br", None, 1, 1, True, True, True),
    Arquivo(10, "2026-09", "xlsx", "A", 0, "float", "serial", "SUBTOTAL", 0, 2, True, True, False),
    Arquivo(10, "2026-10", "xlsx", "B", 4, "br", "nativa", None, 2, 0, True, False, False),
    Arquivo(11, "2026-08", "xlsx", "C", 2, "us", "texto_iso", "Total", 0, 1, True, True, False),
    Arquivo(11, "2026-09", "xlsx", "D", 0, "br", "serial", None, 1, 1, True, False, False),
    Arquivo(11, "2026-10", "xlsx", "A", 3, "float", "nativa", None, 0, 1, True, True, False, "sem_data"),
    Arquivo(12, "2026-08", "xlsx", "B", 0, "rs", "texto_br", "TOTAL GERAL", 0, 0, True, False, False),
    Arquivo(12, "2026-09", "csv", "C", 2, "br", "texto_iso", None, 2, 1, True, True, False),
    Arquivo(12, "2026-10", "xlsx", "D", 4, "float", "serial", "Total", 0, 1, False, True, False),
]


def nome_arquivo(a: Arquivo) -> str:
    return f"vendas_loja{a.loja:02d}_{a.mes}.{a.ext}"


# ---------------------------------------------------------------------------
# Formatação de valores
# ---------------------------------------------------------------------------
def _br(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_num(v: float, modo: str):
    if modo == "float":
        return round(v, 2)
    if modo == "br":
        return _br(v)
    if modo == "rs":
        return "R$ " + _br(v)
    if modo == "us":
        return f"{v:.2f}"
    raise ValueError(modo)


def _fmt_data(d: date, modo: str):
    if modo == "texto_br":
        return d.strftime("%d/%m/%Y")
    if modo == "texto_iso":
        return d.isoformat()
    if modo == "serial":
        return (d - date(1899, 12, 30)).days
    if modo == "nativa":
        return datetime(d.year, d.month, d.day)
    raise ValueError(modo)


# ---------------------------------------------------------------------------
# Geração dos dados "limpos" de um arquivo
# ---------------------------------------------------------------------------
def _precos_por_loja(seed: int, loja: int) -> dict[str, float]:
    rng = random.Random(f"{seed}|precos|{loja}")
    return {p: round(base * rng.uniform(0.9, 1.1), 2) for p, _, base in CATALOGO}


def _vendas(a: Arquivo, seed: int, vendedores: list[str]) -> list[dict]:
    rng = random.Random(f"{seed}|vendas|{a.loja}|{a.mes}")
    precos = _precos_por_loja(seed, a.loja)
    ano, mes = int(a.mes[:4]), int(a.mes[5:])
    dias = calendar.monthrange(ano, mes)[1]
    vendas = []
    for _ in range(rng.randint(40, 80)):
        produto, categoria, _ = rng.choice(CATALOGO)
        qtd = rng.randint(1, 12)
        preco = precos[produto]
        vendas.append({
            "data": date(ano, mes, rng.randint(1, dias)),
            "loja": f"Loja {a.loja:02d}",
            "produto": produto,
            "categoria": categoria,
            "quantidade": qtd,
            "preco_unitario": preco,
            "valor_total": round(qtd * preco, 2),
            "vendedor": rng.choice(vendedores),
        })
    vendas.sort(key=lambda v: v["data"])
    if a.divergencia:
        i = rng.randrange(len(vendas))
        vendas[i]["valor_total"] = round(vendas[i]["valor_total"] + 1.00, 2)
    return vendas


def _colunas(a: Arquivo, indice: int) -> list[str]:
    cols = []
    if a.especial != "sem_data":
        cols.append("data")
    if a.col_loja:
        cols.append("loja")
    cols += ["produto", "categoria", "quantidade", "preco_unitario"]
    if a.col_vtot:
        cols.append("valor_total")
    if a.col_vend:
        cols.append("vendedor")
    if _ordem_trocada(indice):
        random.Random(f"ordem|{indice}").shuffle(cols)
    return cols


def _ordem_trocada(indice: int) -> bool:
    return indice % 3 == 1


def _valor_linha(a: Arquivo, v: dict, col: str):
    if col == "data":
        return _fmt_data(v["data"], a.data)
    if col == "loja":
        return v["loja"] if a.col_loja == 1 else f" {v['loja']} "
    if col in ("preco_unitario", "valor_total"):
        return _fmt_num(v[col], a.num)
    return v[col]


def _montar_linhas(a: Arquivo, indice: int, vendas: list[dict], seed: int):
    """Devolve (linhas, total_do_arquivo)."""
    cols = _colunas(a, indice)
    nomes = PERFIS[a.perfil]
    linhas: list[list] = []

    # títulos antes do cabeçalho
    ano, mes = a.mes[:4], a.mes[5:]
    for t in TITULOS[:QTD_TITULOS[a.titulo]]:
        texto = t.format(loja=a.loja, mm=mes, aaaa=ano)
        linhas.append([texto] if texto else [])

    linhas.append([nomes[c] for c in cols])

    corpo = [[_valor_linha(a, v, c) for c in cols] for v in vendas]
    rng = random.Random(f"{seed}|vazias|{a.loja}|{a.mes}")
    for _ in range(a.vazias):
        corpo.insert(rng.randint(1, len(corpo) - 1), [None] * len(cols))
    linhas += corpo

    if a.col_vtot:
        total = round(sum(v["valor_total"] for v in vendas), 2)
    else:
        total = round(sum(round(v["quantidade"] * v["preco_unitario"], 2) for v in vendas), 2)

    if a.rotulo_total:
        linha = [None] * len(cols)
        linha[cols.index("produto")] = a.rotulo_total
        if a.col_vtot:
            linha[cols.index("valor_total")] = _fmt_num(total, a.num)
        else:
            linha[cols.index("quantidade")] = sum(v["quantidade"] for v in vendas)
        linhas.append(linha)
    return linhas, total


# ---------------------------------------------------------------------------
# Escrita
# ---------------------------------------------------------------------------
def _escrever_xlsx(caminho: Path, linhas: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Vendas"
    for r, linha in enumerate(linhas, start=1):
        for c, valor in enumerate(linha, start=1):
            cel = ws.cell(row=r, column=c, value=valor)
            if isinstance(valor, datetime):
                cel.number_format = "DD/MM/YYYY"
    wb.properties.creator = "Rede Sabor da Serra"
    wb.properties.lastModifiedBy = "Rede Sabor da Serra"
    wb.properties.created = DATA_FIXA
    wb.properties.modified = DATA_FIXA
    wb.save(caminho)
    _fixar_zip(caminho)


def _fixar_zip(caminho: Path) -> None:
    """Regrava o .xlsx com data fixa nas entradas do zip (arquivo idêntico a cada geração)."""
    with zipfile.ZipFile(caminho) as z:
        itens = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as z:
        for nome, dados in itens:
            if nome == "docProps/core.xml":  # o openpyxl regrava 'modified' com a hora atual
                dados = re.sub(rb"(<dcterms:modified[^>]*>)[^<]*", rb"\g<1>2026-11-01T00:00:00Z", dados)
            info = zipfile.ZipInfo(nome, date_time=(2026, 11, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, dados)


def _escrever_csv(caminho: Path, linhas: list[list]) -> None:
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f, delimiter=";").writerows(linhas)


def _variacoes(a: Arquivo, indice: int) -> list[str]:
    if a.especial == "corrompido":
        return ["corrompido"]
    v = [f"perfil_{a.perfil}"]
    if a.titulo:
        v.append(f"titulo_{a.titulo}")
    v.append(f"num_{a.num}")
    if a.especial != "sem_data":
        v.append({"texto_br": "data_texto_br", "texto_iso": "data_texto_iso",
                  "serial": "data_serial", "nativa": "data_nativa"}[a.data])
    if a.rotulo_total:
        v.append("linha_total")
    if a.vazias:
        v.append("linhas_vazias")
    if a.col_loja == 0:
        v.append("sem_loja")
    elif a.col_loja == 2:
        v.append("loja_espacos")
    if not a.col_vtot:
        v.append("sem_valor_total")
    if not a.col_vend:
        v.append("sem_vendedor")
    if a.divergencia:
        v.append("divergencia")
    if a.ext == "csv":
        v.append("csv")
    if _ordem_trocada(indice):
        v.append("ordem_trocada")
    if a.especial == "sem_data":
        v.append("sem_coluna_data")
    return v


def gerar(pasta: Path, seed: int = 42) -> dict:
    """Gera as 36 planilhas e o _gabarito.json em `pasta`; devolve o gabarito."""
    pasta = Path(pasta)
    pasta.mkdir(parents=True, exist_ok=True)
    for antigo in pasta.glob("vendas_*"):
        antigo.unlink()
    (pasta / "_gabarito.json").unlink(missing_ok=True)

    random.seed(seed)
    Faker.seed(seed)
    fake = Faker("pt_BR")
    fake.seed_instance(seed)
    pool = {loja: [fake.first_name() for _ in range(3)] for loja in range(1, 13)}

    arquivos: dict[str, dict] = {}
    for indice, a in enumerate(CONFIG):
        nome = nome_arquivo(a)
        caminho = pasta / nome
        entrada = {"status": "OK", "loja": f"Loja {a.loja:02d}", "mes": a.mes,
                   "linhas_validas": 0, "total": 0.0, "variacoes": _variacoes(a, indice)}

        if a.especial == "corrompido":
            caminho.write_text("isto não é uma planilha\n", encoding="utf-8")
            entrada["status"] = "ERRO"
        else:
            vendas = _vendas(a, seed, pool[a.loja])
            linhas, total = _montar_linhas(a, indice, vendas, seed)
            if a.ext == "xlsx":
                _escrever_xlsx(caminho, linhas)
            else:
                _escrever_csv(caminho, linhas)
            if a.especial == "sem_data":
                entrada["status"] = "ERRO"
            else:
                entrada["linhas_validas"] = len(vendas)
                entrada["total"] = total
                if a.divergencia:
                    entrada["status"] = "AVISO"
        arquivos[nome] = entrada

    validos = [e for e in arquivos.values() if e["status"] != "ERRO"]
    resumo = {
        "arquivos": len(arquivos),
        "ok": sum(e["status"] == "OK" for e in arquivos.values()),
        "aviso": sum(e["status"] == "AVISO" for e in arquivos.values()),
        "erro": sum(e["status"] == "ERRO" for e in arquivos.values()),
        "linhas_validas": sum(e["linhas_validas"] for e in validos),
        "total_geral_validos": round(sum(e["total"] for e in validos), 2),
    }
    gabarito = {"seed": seed, "arquivos": arquivos, "resumo": resumo}
    (pasta / "_gabarito.json").write_text(
        json.dumps(gabarito, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return gabarito


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    pasta = RAIZ / "dados" / "entrada"
    g = gerar(pasta, SEED)
    r = g["resumo"]
    print(f"Arquivos gerados em {pasta}: {r['arquivos']}")
    print(f"  OK: {r['ok']} | AVISO: {r['aviso']} | ERRO: {r['erro']}")
    print(f"  Linhas válidas: {r['linhas_validas']}")
    print(f"  Total geral (arquivos válidos): R$ {_br(r['total_geral_validos'])}")
    print(f"Gabarito: {pasta / '_gabarito.json'}")


if __name__ == "__main__":
    main()
