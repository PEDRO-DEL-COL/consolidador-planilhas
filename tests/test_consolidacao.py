"""Ponta a ponta: gera os dados fictícios, consolida e confere com o _gabarito.json."""
import re
import time

import pandas as pd
import pytest

import gerar_dados
from consolidador.consolidacao import COLUNAS_BASE, consolidar
from consolidador.validador import COLUNAS_PADRAO, COLUNAS_RASTREIO


@pytest.fixture(scope="module")
def resultado(tmp_path_factory):
    pasta = tmp_path_factory.mktemp("entrada")
    gabarito = gerar_dados.gerar(pasta)
    inicio = time.perf_counter()
    base, registros = consolidar(pasta)
    duracao = time.perf_counter() - inicio
    return gabarito, base, {r.arquivo: r for r in registros}, duracao


def test_todos_os_arquivos_processados(resultado):
    gabarito, _, logs, _ = resultado
    assert set(logs) == set(gabarito["arquivos"])


def test_status_e_linhas_por_arquivo(resultado):
    gabarito, base, logs, _ = resultado
    for nome, esperado in gabarito["arquivos"].items():
        log = logs[nome]
        assert log.status == esperado["status"], (nome, log.mensagem)
        assert log.linhas_validas == esperado["linhas_validas"], nome
        soma = round(base.loc[base["arquivo_origem"] == nome, "valor_total"].sum(), 2)
        assert soma == pytest.approx(esperado["total"], abs=0.005), nome


def test_totais_gerais(resultado):
    gabarito, base, _, _ = resultado
    resumo = gabarito["resumo"]
    assert round(base["valor_total"].sum(), 2) == pytest.approx(resumo["total_geral_validos"], abs=0.005)
    assert len(base) == resumo["linhas_validas"]


def test_colunas_exatas(resultado):
    assert list(resultado[1].columns) == COLUNAS_PADRAO + COLUNAS_RASTREIO == COLUNAS_BASE


def test_sem_linhas_de_total_nem_invalidas(resultado):
    base = resultado[1]
    assert not base["produto"].str.lower().str.contains("total").any()
    assert base["data"].notna().all() and base["quantidade"].notna().all()
    assert base["valor_total"].notna().all() and base["produto"].notna().all()


def test_loja_igual_ao_gabarito(resultado):
    gabarito, base, _, _ = resultado
    assert base["loja"].map(lambda s: bool(re.fullmatch(r"Loja \d{2}", s))).all()
    esperado = base["arquivo_origem"].map(lambda n: gabarito["arquivos"][n]["loja"])
    assert (base["loja"] == esperado).all()


def test_datas_dentro_do_mes_do_arquivo(resultado):
    gabarito, base, _, _ = resultado
    mes = base["arquivo_origem"].map(lambda n: gabarito["arquivos"][n]["mes"])
    assert (base["data"].dt.strftime("%Y-%m") == mes).all()


def test_dtypes(resultado):
    base = resultado[1]
    assert str(base["data"].dtype) == "datetime64[ns]"
    for c in ("quantidade", "preco_unitario", "valor_total"):
        assert base[c].dtype == "float64"
    assert str(base["linha_origem"].dtype) == "int64"


def test_ordenacao(resultado):
    base = resultado[1]
    chaves = base[["data", "loja", "arquivo_origem", "linha_origem"]]
    assert chaves.equals(chaves.sort_values(list(chaves.columns), kind="stable").reset_index(drop=True))


def test_tempo(resultado):
    assert resultado[3] < 10


def test_pasta_sem_planilhas(tmp_path):
    base, registros = consolidar(tmp_path)
    assert registros == [] and base.empty
    assert list(base.columns) == COLUNAS_BASE
    assert str(base["data"].dtype) == "datetime64[ns]" and base["valor_total"].dtype == "float64"


def test_um_unico_arquivo_mantem_dtypes(tmp_path):
    (tmp_path / "vendas_loja03_2026-10.csv").write_text(
        "Data;Produto;Qtd;Preço\n05/10/2026;Pão;2;3,50\n", encoding="utf-8")
    base, registros = consolidar(tmp_path)
    assert registros[0].status == "OK" and len(base) == 1
    assert base["loja"].iloc[0] == "Loja 03" and base["valor_total"].iloc[0] == 7.0
    assert list(base.columns) == COLUNAS_BASE
    assert str(base["data"].dtype) == "datetime64[ns]"
