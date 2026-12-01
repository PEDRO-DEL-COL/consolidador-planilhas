import pytest

import gerar_dados as gd
from consolidador.mapeamento import (
    CAMINHO_PADRAO, carregar_mapeamento, indice_sinonimos, normalizar_nome)


@pytest.mark.parametrize("entrada, esperado", [
    (" Dt. Venda ", "dt venda"),
    ("DATA_VENDA", "data venda"),
    ("SEÇÃO", "secao"),
    ("Preço", "preco"),
    ("preço", "preco"),
    ("loja ", "loja"),
    ("VALOR   UNITÁRIO", "valor unitario"),
    (None, ""),
    (123, "123"),
])
def test_normalizar_nome(entrada, esperado):
    assert normalizar_nome(entrada) == esperado


def test_carregar_mapeamento_inexistente(tmp_path):
    with pytest.raises(FileNotFoundError):
        carregar_mapeamento(tmp_path / "nao_existe.yaml")


def test_indice_inclui_nome_padrao():
    indice = indice_sinonimos(carregar_mapeamento(CAMINHO_PADRAO))
    assert indice["preco unitario"] == "preco_unitario"
    assert indice["secao"] == "categoria"


def test_indice_cobre_todos_os_perfis_do_gerador():
    indice = indice_sinonimos(carregar_mapeamento(CAMINHO_PADRAO))
    for perfil, nomes in gd.PERFIS.items():
        for padrao, nome in nomes.items():
            assert indice.get(normalizar_nome(nome)) == padrao, (perfil, nome)


def test_conflito_de_sinonimo():
    mapa = {"colunas": {"a": {"sinonimos": ["Valor"]}, "b": {"sinonimos": ["VALOR "]}}}
    with pytest.raises(ValueError):
        indice_sinonimos(mapa)
