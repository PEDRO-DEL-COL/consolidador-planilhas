import pandas as pd
import pytest

from consolidador.mapeamento import CAMINHO_PADRAO, carregar_mapeamento
from consolidador.validador import eh_linha_total, validar, verificar_colunas

MAPEAMENTO = carregar_mapeamento(CAMINHO_PADRAO)
TODAS = ["data", "loja", "produto", "categoria", "quantidade", "preco_unitario",
         "valor_total", "vendedor"]
D = pd.Timestamp(2026, 10, 5)


def _df(linhas):
    """linhas: (data, produto, qtd, preco, total); linha_origem = posição + 2."""
    df = pd.DataFrame(linhas, columns=["data", "produto", "quantidade", "preco_unitario", "valor_total"])
    for c in ("loja", "categoria", "vendedor"):
        df[c] = None
    df["data"] = pd.to_datetime(df["data"]).astype("datetime64[ns]")
    for c in ("quantidade", "preco_unitario", "valor_total"):
        df[c] = df[c].astype("float64")
    df["linha_origem"] = range(2, 2 + len(df))
    return df


def test_verificar_colunas_ok():
    assert verificar_colunas(["data", "produto", "quantidade", "valor_total"], MAPEAMENTO) == []
    assert verificar_colunas(["data", "produto", "quantidade", "preco_unitario"], MAPEAMENTO) == []


def test_verificar_colunas_obrigatoria_faltando():
    erros = verificar_colunas(["produto", "quantidade", "valor_total"], MAPEAMENTO)
    assert len(erros) == 1 and "data" in erros[0]


def test_verificar_colunas_sem_valor_nem_preco():
    erros = verificar_colunas(["data", "produto", "quantidade"], MAPEAMENTO)
    assert len(erros) == 1 and "valor_total" in erros[0]


@pytest.mark.parametrize("produto, esperado", [
    ("TOTAL GERAL", True), ("Total", True), ("SUBTOTAL", True), (" sub-total ", True),
    ("Pão francês (kg)", False), (None, False)])
def test_eh_linha_total(produto, esperado):
    assert eh_linha_total(produto) is esperado


def test_remove_total_e_vazias():
    df = _df([(D, "Pão", 2, 3.0, 6.0),
              (None, None, None, None, None),
              (None, "TOTAL GERAL", None, None, 6.0),
              (None, "Subtotal", 2, None, None)])
    res = validar(df, TODAS)
    assert (res.vazias, res.total, res.invalidas, res.validas) == (1, 2, 0, 1)
    assert res.avisos == [] and res.erros == []


def test_calcula_valor_total_quando_coluna_ausente():
    df = _df([(D, "Pão", 3, 2.5, None)])
    originais = [c for c in TODAS if c != "valor_total"]
    res = validar(df, originais)
    assert res.dados["valor_total"].iloc[0] == 7.5
    assert res.avisos == []


def test_divergencia_acima_da_tolerancia_gera_aviso_e_mantem_valor():
    df = _df([(D, "Pão", 2, 3.0, 7.0), (D, "Bolo", 1, 10.0, 10.0)])
    res = validar(df, TODAS)
    assert len(res.avisos) == 1
    assert "1 linha(s) com valor_total divergente de qtd × preço (linhas 2)" in res.avisos[0]
    assert res.dados["valor_total"].tolist() == [7.0, 10.0]


def test_divergencia_dentro_da_tolerancia_nao_gera_aviso():
    df = _df([(D, "Pão", 2, 3.0, 6.05), (D, "Bolo", 1, 10.0, 9.95)])
    assert validar(df, TODAS).avisos == []


def test_linha_invalida_descartada_com_aviso():
    df = _df([(D, "Pão", 2, 3.0, 6.0), (None, "Bolo", 1, 10.0, 10.0),
              (D, "Café", None, 5.0, 5.0), (D, "Sonho", 1, None, None)])
    res = validar(df, TODAS)
    assert res.invalidas == 3 and res.validas == 1
    assert "3 linha(s)" in res.avisos[0] and "linhas 3, 4, 5" in res.avisos[0]


def test_aviso_cita_no_maximo_5_linhas():
    df = _df([(None, "Pão", 1, 1.0, 1.0)] * 8 + [(D, "Pão", 1, 1.0, 1.0)])
    res = validar(df, TODAS)
    assert "8 linha(s)" in res.avisos[0] and "2, 3, 4, 5, 6..." in res.avisos[0]


def test_zero_linhas_validas_e_erro():
    res = validar(_df([(None, "TOTAL", None, None, 5.0)]), TODAS)
    assert res.validas == 0 and res.erros
