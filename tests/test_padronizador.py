from datetime import date, datetime

import numpy as np
import pandas as pd
import pytest

from consolidador.mapeamento import CAMINHO_PADRAO, carregar_mapeamento, indice_sinonimos
from consolidador.padronizador import (
    converter_data, converter_numero, converter_tipos, extrair_loja_do_nome,
    limpar_texto, padronizar_loja, renomear_colunas)

MAPEAMENTO = carregar_mapeamento(CAMINHO_PADRAO)
SINONIMOS = indice_sinonimos(MAPEAMENTO)


@pytest.mark.parametrize("entrada, esperado", [
    ("1.234,56", 1234.56), ("1234.56", 1234.56), ("R$ 1.234,56", 1234.56),
    ("1.234", 1234.0), ("12,5", 12.5), ("-3,50", -3.5), (" R$ 7,00 ", 7.0),
    ("R$ 7,00", 7.0), ("1,234.56", 1234.56), ("1.234.567", 1234567.0),
    (5, 5.0), (3.25, 3.25), (np.int64(4), 4.0), (np.float64(2.5), 2.5),
])
def test_converter_numero_valido(entrada, esperado):
    assert converter_numero(entrada) == pytest.approx(esperado)


@pytest.mark.parametrize("entrada", [float("nan"), "abc", None, "", "  ", True, "1,2,3x", "R$"])
def test_converter_numero_invalido(entrada):
    assert converter_numero(entrada) is None


@pytest.mark.parametrize("entrada", [
    "05/10/2026", "2026-10-05", "2026-10-05 13:45:00", 46300, 46300.0, "46300",
    datetime(2026, 10, 5, 14, 30), date(2026, 10, 5), pd.Timestamp("2026-10-05 08:00"),
])
def test_converter_data_formatos(entrada):
    assert converter_data(entrada) == pd.Timestamp(2026, 10, 5)


def test_converter_data_dia_primeiro():
    assert converter_data("02/03/2026") == pd.Timestamp(2026, 3, 2)


@pytest.mark.parametrize("entrada", [None, "", "abc", "31/02/2026", "2026-13-01",
                                     float("nan"), 12, 999999, "123", True])
def test_converter_data_invalida(entrada):
    assert converter_data(entrada) is None


def test_limpar_texto():
    assert limpar_texto("  Pão   francês \n") == "Pão francês"
    assert limpar_texto("   ") is None
    assert limpar_texto(None) is None
    assert limpar_texto(float("nan")) is None


def test_extrair_loja_do_nome():
    assert extrair_loja_do_nome("vendas_loja07_2026-10.xlsx") == "Loja 07"
    assert extrair_loja_do_nome("Vendas LOJA-12.csv") == "Loja 12"
    assert extrair_loja_do_nome("vendas.xlsx") is None


@pytest.mark.parametrize("entrada", [" loja 7 ", "Loja 07", "LOJA 07", "loja_7"])
def test_padronizar_loja(entrada):
    assert padronizar_loja(entrada) == "Loja 07"


def test_padronizar_loja_nao_reconhecida():
    assert padronizar_loja("  Matriz   Centro ") == "Matriz Centro"
    assert padronizar_loja(None) is None


def test_renomear_colunas_sinonimos():
    df = pd.DataFrame([[1, 2, 3, 4, 5]],
                      columns=[" Dt. Venda ", "SEÇÃO", "preço", "VALOR UNITÁRIO", "linha_origem"])
    novo, ignoradas = renomear_colunas(df, SINONIMOS)
    # "preço" e "VALOR UNITÁRIO" disputam preco_unitario: mantém a primeira
    assert list(novo.columns) == ["data", "categoria", "preco_unitario", "linha_origem"]
    assert ignoradas == ["VALOR UNITÁRIO"]


def test_renomear_colunas_desconhecida():
    df = pd.DataFrame([[1, 2, 3]], columns=["Data", "Observações", "linha_origem"])
    novo, ignoradas = renomear_colunas(df, SINONIMOS)
    assert list(novo.columns) == ["data", "linha_origem"]
    assert ignoradas == ["Observações"]


def test_converter_tipos_garante_colunas_e_dtypes():
    df = pd.DataFrame({"data": ["05/10/2026", "x"], "produto": [" Pão  ", None],
                       "quantidade": ["2", "abc"], "linha_origem": [4, 5]})
    out = converter_tipos(df, MAPEAMENTO)
    assert list(out.columns) == ["data", "loja", "produto", "categoria", "quantidade",
                                 "preco_unitario", "valor_total", "vendedor", "linha_origem"]
    assert str(out["data"].dtype) == "datetime64[ns]"
    assert out["data"].iloc[0] == pd.Timestamp(2026, 10, 5) and pd.isna(out["data"].iloc[1])
    for c in ("quantidade", "preco_unitario", "valor_total"):
        assert out[c].dtype == "float64"
    assert out["produto"].iloc[0] == "Pão"
    assert out["loja"].isna().all()
    assert out["quantidade"].iloc[0] == 2.0 and pd.isna(out["quantidade"].iloc[1])
