import csv
import json
from pathlib import Path

import openpyxl
import pytest

import gerar_dados as gd

ROTULOS_TOTAL = {"TOTAL GERAL", "Total", "SUBTOTAL"}


@pytest.fixture(scope="module")
def pasta_gerada(tmp_path_factory):
    pasta = tmp_path_factory.mktemp("entrada")
    gabarito = gd.gerar(pasta)
    return pasta, gabarito


def _br_para_float(texto: str) -> float:
    return float(texto.replace("R$", "").strip().replace(".", "").replace(",", "."))


def test_gera_36_arquivos_e_resumo(pasta_gerada):
    pasta, g = pasta_gerada
    assert len(list(pasta.glob("vendas_*.xlsx"))) == 30
    assert len(list(pasta.glob("vendas_*.csv"))) == 6
    assert (pasta / "_gabarito.json").exists()
    r = g["resumo"]
    assert r["arquivos"] == 36
    assert r["erro"] == 2
    assert r["aviso"] == 2
    assert r["ok"] == 32
    assert json.loads((pasta / "_gabarito.json").read_text(encoding="utf-8")) == g


def test_determinismo(tmp_path):
    a, b = tmp_path / "a", tmp_path / "b"
    ga, gb = gd.gerar(a), gd.gerar(b)
    assert ga == gb
    for arq in sorted(a.glob("vendas_*")):
        outro = b / arq.name
        if arq.suffix == ".csv":
            assert arq.read_bytes() == outro.read_bytes()
        elif arq.name != "vendas_loja05_2026-09.xlsx":
            va = [[c.value for c in row] for row in openpyxl.load_workbook(arq).active.iter_rows()]
            vb = [[c.value for c in row] for row in openpyxl.load_workbook(outro).active.iter_rows()]
            assert va == vb


def test_arquivo_corrompido(pasta_gerada):
    pasta, g = pasta_gerada
    nome = "vendas_loja05_2026-09.xlsx"
    assert g["arquivos"][nome]["status"] == "ERRO"
    with pytest.raises(Exception):
        openpyxl.load_workbook(pasta / nome)


def test_sem_coluna_de_data(pasta_gerada):
    pasta, g = pasta_gerada
    nome = "vendas_loja11_2026-10.xlsx"
    assert g["arquivos"][nome]["status"] == "ERRO"
    nomes = set(gd.PERFIS["A"].values())
    ws = openpyxl.load_workbook(pasta / nome).active
    cab = next(r for r in ws.iter_rows(values_only=True) if "Produto" in r)
    assert "Data" not in cab
    assert nomes  # sanidade


def test_xlsx_facil_soma_igual_ao_gabarito(pasta_gerada):
    pasta, g = pasta_gerada
    a = next(x for x in gd.CONFIG
             if x.ext == "xlsx" and x.num == "float" and x.col_vtot
             and not x.divergencia and not x.especial)
    nome = gd.nome_arquivo(a)
    perfil = gd.PERFIS[a.perfil]
    ws = openpyxl.load_workbook(pasta / nome).active
    linhas = list(ws.iter_rows(values_only=True))
    i_cab = next(i for i, r in enumerate(linhas) if perfil["valor_total"] in r)
    cab = linhas[i_cab]
    i_tot, i_prod = cab.index(perfil["valor_total"]), cab.index(perfil["produto"])
    soma = sum(r[i_tot] for r in linhas[i_cab + 1:]
               if r[i_prod] and r[i_prod] not in ROTULOS_TOTAL)
    assert round(soma, 2) == g["arquivos"][nome]["total"]


def test_csv_soma_igual_ao_gabarito(pasta_gerada):
    pasta, g = pasta_gerada
    a = next(x for x in gd.CONFIG if x.ext == "csv" and x.col_vtot and not x.divergencia)
    nome = gd.nome_arquivo(a)
    perfil = gd.PERFIS[a.perfil]
    with open(pasta / nome, encoding="utf-8-sig", newline="") as f:
        linhas = list(csv.reader(f, delimiter=";"))
    i_cab = next(i for i, r in enumerate(linhas) if perfil["valor_total"] in r)
    cab = linhas[i_cab]
    i_tot, i_prod = cab.index(perfil["valor_total"]), cab.index(perfil["produto"])
    soma = sum(_br_para_float(r[i_tot]) for r in linhas[i_cab + 1:]
               if r[i_prod] and r[i_prod] not in ROTULOS_TOTAL)
    assert round(soma, 2) == g["arquivos"][nome]["total"]


def test_total_geral_validos(pasta_gerada):
    _, g = pasta_gerada
    soma = sum(e["total"] for e in g["arquivos"].values() if e["status"] != "ERRO")
    assert g["resumo"]["total_geral_validos"] == round(soma, 2)
    assert all(e["total"] == 0 and e["linhas_validas"] == 0
               for e in g["arquivos"].values() if e["status"] == "ERRO")
