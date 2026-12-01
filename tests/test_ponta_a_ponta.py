"""Teste de ponta a ponta: gera os dados, roda a CLI de verdade e confere o Excel de saída
contra o gabarito (`_gabarito.json`).

Critérios da SPEC (seção 7) cobertos aqui:
- os 36 arquivos são processados e os corrompidos aparecem no Log como ERRO sem derrubar o programa;
- `Base_Consolidada` tem exatamente as colunas esperadas, sem linhas de total nem datas vazias;
- a soma de `valor_total` bate com o gabarito (por arquivo e geral);
- datas e números em todos os formatos viram tipos corretos;
- tempo total < 10 s.
"""
import json
import subprocess
import sys
import time
from pathlib import Path

import gerar_dados
import pandas as pd
import pytest

RAIZ = Path(__file__).resolve().parents[1]
TOLERANCIA = 0.005

COLUNAS_BASE = ["Data", "Loja", "Produto", "Categoria", "Quantidade", "Preço unitário",
                "Valor total", "Vendedor", "Arquivo de origem", "Aba de origem",
                "Linha de origem"]


@pytest.fixture(scope="module")
def resultado(tmp_path_factory):
    base_dir = tmp_path_factory.mktemp("e2e")
    entrada = base_dir / "entrada"
    gerar_dados.gerar(entrada)
    gabarito = json.loads((entrada / "_gabarito.json").read_text(encoding="utf-8"))
    saida = base_dir / "saida" / "consolidado.xlsx"

    inicio = time.perf_counter()
    proc = subprocess.run(
        [sys.executable, "-m", "consolidador", "--entrada", str(entrada), "--saida", str(saida)],
        cwd=RAIZ, capture_output=True, text=True, encoding="utf-8", timeout=60,
        env={**__import__("os").environ, "PYTHONPATH": str(RAIZ / "src"),
             "PYTHONIOENCODING": "utf-8"})
    duracao = time.perf_counter() - inicio
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert saida.exists()

    abas = pd.read_excel(saida, sheet_name=None)
    return {"gab": gabarito, "abas": abas, "duracao": duracao, "stdout": proc.stdout}


def test_tempo_menor_que_10s(resultado):
    """SPEC 7: tempo total para 36 arquivos < 10 s (processo inteiro, incluindo a inicialização)."""
    assert resultado["duracao"] < 10


def test_base_colunas_e_limpeza(resultado):
    """SPEC 7: colunas padrão + rastreio, sem linhas de total, sem vazias, tipos corretos."""
    base = resultado["abas"]["Base_Consolidada"]
    assert list(base.columns) == COLUNAS_BASE
    assert not base["Produto"].astype(str).str.contains("total", case=False).any()
    assert base["Data"].notna().all()
    assert pd.api.types.is_datetime64_any_dtype(base["Data"])
    assert pd.api.types.is_numeric_dtype(base["Valor total"])
    assert pd.api.types.is_numeric_dtype(base["Quantidade"])
    assert not base.isna().all(axis=1).any()


def test_base_confere_com_gabarito(resultado):
    """SPEC 7: soma e contagem de linhas por arquivo e geral == gabarito."""
    gab = resultado["gab"]
    base = resultado["abas"]["Base_Consolidada"]
    por_arquivo = base.groupby("Arquivo de origem")["Valor total"].agg(["sum", "size"])
    validos = {n: a for n, a in gab["arquivos"].items() if a["linhas_validas"] > 0}
    assert set(por_arquivo.index) == set(validos)
    for nome, esperado in validos.items():
        assert abs(por_arquivo.loc[nome, "sum"] - esperado["total"]) <= TOLERANCIA, nome
        assert por_arquivo.loc[nome, "size"] == esperado["linhas_validas"], nome
    assert len(base) == gab["resumo"]["linhas_validas"]
    assert abs(base["Valor total"].sum() - gab["resumo"]["total_geral_validos"]) <= TOLERANCIA


def test_log_36_arquivos_com_status_do_gabarito(resultado):
    """SPEC 7: os 36 arquivos aparecem no Log; os quebrados como ERRO, sem derrubar o processo."""
    log = resultado["abas"]["Log"]
    assert len(log) == 36
    status = dict(zip(log["Arquivo"], log["Status"]))
    esperado = {n: a["status"] for n, a in resultado["gab"]["arquivos"].items()}
    assert status == esperado
    assert sum(s == "ERRO" for s in status.values()) == 2


def test_resumo_loja(resultado):
    resumo = resultado["abas"]["Resumo_Loja"]
    lojas = resumo[~resumo["Loja"].astype(str).str.contains("total", case=False)]
    assert len(lojas) == 12
    assert abs(lojas["Faturamento"].sum() - resultado["gab"]["resumo"]["total_geral_validos"]) \
        <= TOLERANCIA


def test_resumo_mes(resultado):
    resumo = resultado["abas"]["Resumo_Mes"]
    assert list(resumo.columns) == ["Loja", "ago/2026", "set/2026", "out/2026", "Total"]
