"""Testes do relatório: resumos e escrita de Excel/CSV."""
import zipfile

import pandas as pd
import pytest
from openpyxl import load_workbook

from consolidador.consolidacao import COLUNAS_BASE, _base_vazia
from consolidador.log import RegistroLog
from consolidador.relatorio import (escrever_csv, escrever_excel, resumo_por_loja,
                                    resumo_por_mes)


@pytest.fixture
def base() -> pd.DataFrame:
    linhas = [
        ("2026-08-03", "Loja 01", "Pão", "Padaria", 10, 1.5, 15.0, "Ana", "a.xlsx", "Plan1", 2),
        ("2026-08-10", "Loja 01", "Bolo", "Doces", 2, 20.0, 40.0, None, "a.xlsx", "Plan1", 3),
        ("2026-10-01", "Loja 01", "Pão", "Padaria", 4, 1.5, 6.0, "Ana", "b.xlsx", "Plan1", 2),
        ("2026-09-15", "Loja 02", "Café", "Bebidas", 3, 5.0, 15.0, "Bia", "c.csv", "csv", 2),
    ]
    df = pd.DataFrame(linhas, columns=COLUNAS_BASE)
    df["data"] = pd.to_datetime(df["data"])
    return df


@pytest.fixture
def registros() -> list[RegistroLog]:
    return [RegistroLog("a.xlsx", "Plan1", "OK", 3, 3, 0, ""),
            RegistroLog("b.xlsx", "Plan1", "AVISO", 2, 1, 1, "Total diverge"),
            RegistroLog("c.csv", "csv", "ERRO", 1, 0, 1, "Falta a coluna data\x07")]


def test_resumo_por_loja(base):
    r = resumo_por_loja(base)
    assert list(r.columns) == ["loja", "faturamento", "quantidade", "vendas", "ticket_medio"]
    l1 = r[r["loja"] == "Loja 01"].iloc[0]
    assert (l1["faturamento"], l1["quantidade"], l1["vendas"]) == (61.0, 16, 3)
    assert l1["ticket_medio"] == pytest.approx(20.33)
    assert list(r["loja"]) == ["Loja 01", "Loja 02"]


def test_resumo_por_mes(base):
    r = resumo_por_mes(base)
    assert list(r.columns) == ["loja", "ago/2026", "set/2026", "out/2026", "Total"]
    l1, l2 = r.iloc[0], r.iloc[1]
    assert (l1["ago/2026"], l1["set/2026"], l1["out/2026"], l1["Total"]) == (55.0, 0, 6.0, 61.0)
    assert (l2["ago/2026"], l2["set/2026"], l2["Total"]) == (0, 15.0, 15.0)


def test_escrita_excel_estrutura(base, registros, tmp_path):
    caminho = escrever_excel(base, registros, tmp_path / "sub" / "out.xlsx")
    wb = load_workbook(caminho)
    assert wb.sheetnames == ["Base_Consolidada", "Resumo_Loja", "Resumo_Mes", "Log"]
    esperado = {"Base_Consolidada": ("tbBase", "A1:K5"), "Resumo_Loja": ("tbResumoLoja", "A1:E3"),
                "Resumo_Mes": ("tbResumoMes", "A1:E3"), "Log": ("tbLog", "A1:G4")}
    for aba, (nome, ref) in esperado.items():
        ws = wb[aba]
        assert ws.freeze_panes == "A2"
        assert list(ws.tables) == [nome] and ws.tables[nome].ref == ref
        assert all(isinstance(c.value, str) for c in ws[1])
        assert ws.column_dimensions["A"].width > 8.43

    b = wb["Base_Consolidada"]
    assert [c.value for c in b[1]][:3] == ["Data", "Loja", "Produto"]
    assert b["A2"].number_format == "DD/MM/YYYY"
    assert b["F2"].number_format == '"R$" #,##0.00' and b["G2"].number_format == '"R$" #,##0.00'
    assert b["E2"].number_format == "#,##0"
    assert b["H3"].value is None

    rl = wb["Resumo_Loja"]
    assert [c.value for c in rl[4]] == ["Total", 76.0, 19, 4, 19.0]
    assert rl["A4"].font.bold and rl["B4"].number_format == '"R$" #,##0.00'
    rm = wb["Resumo_Mes"]
    assert [c.value for c in rm[4]] == ["Total", 55.0, 15.0, 6.0, 76.0]
    assert rm["B2"].number_format == '"R$" #,##0.00'

    lg = wb["Log"]
    cores = [lg.cell(i, 3).fill.start_color.rgb[-6:] for i in (2, 3, 4)]
    assert cores == ["C6EFCE", "FFEB9C", "FFC7CE"]
    assert lg["G4"].value == "Falta a coluna data"
    assert lg["G3"].alignment.wrap_text


def test_sem_nan_e_valores_conferem(base, registros, tmp_path):
    caminho = escrever_excel(base, registros, tmp_path / "out.xlsx")
    with zipfile.ZipFile(caminho) as z:
        assert any(n.startswith("xl/tables/") for n in z.namelist())
        for n in z.namelist():
            if n.startswith("xl/worksheets/"):
                assert b">nan<" not in z.read(n).lower()
    lido = pd.read_excel(caminho, sheet_name="Base_Consolidada")
    assert lido["Valor total"].sum() == pytest.approx(base["valor_total"].sum())
    assert lido["Vendedor"].isna().sum() == 1


def test_base_vazia_nao_quebra(registros, tmp_path):
    caminho = escrever_excel(_base_vazia(), registros, tmp_path / "vazio.xlsx")
    wb = load_workbook(caminho)
    assert wb.sheetnames == ["Base_Consolidada", "Resumo_Loja", "Resumo_Mes", "Log"]
    assert not wb["Base_Consolidada"].tables and wb["Base_Consolidada"].freeze_panes == "A2"
    assert list(wb["Log"].tables) == ["tbLog"]
    assert wb["Base_Consolidada"]["A1"].value == "Data"


def test_csv(base, tmp_path):
    caminho = escrever_csv(base, tmp_path / "x" / "base.csv")
    assert caminho.read_bytes().startswith(b"\xef\xbb\xbf")
    lido = pd.read_csv(caminho, sep=";", decimal=",", encoding="utf-8-sig")
    assert lido["Valor total"].sum() == pytest.approx(76.0)
    assert lido["Data"][0] == "03/08/2026"
    assert "Preço unitário" in lido.columns


def test_texto_com_igual_nao_vira_formula(tmp_path):
    """Texto do cliente começando com '=' deve ser gravado como texto, não fórmula."""
    import openpyxl
    from consolidador.relatorio import _escrever_aba

    wb = openpyxl.Workbook()
    df = pd.DataFrame({"Produto": ["=1+1", "Sonho"], "Valor": [1.0, 2.0]})
    _escrever_aba(wb, "Teste", "tbTeste", df, {})
    caminho = tmp_path / "f.xlsx"
    wb.save(caminho)
    ws = openpyxl.load_workbook(caminho)["Teste"]
    assert ws["A2"].value == "=1+1"
    assert ws["A2"].data_type == "s"
