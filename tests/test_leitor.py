import csv
import json
import time

import openpyxl
import pytest

import gerar_dados as gd
from consolidador.leitor import ler_arquivo, listar_arquivos, detectar_cabecalho
from consolidador.mapeamento import CAMINHO_PADRAO, carregar_mapeamento, indice_sinonimos

CABECALHO = ["Data", "Loja", "Produto", "Qtd", "Preço", "Total"]


@pytest.fixture(scope="module")
def sinonimos():
    return indice_sinonimos(carregar_mapeamento(CAMINHO_PADRAO))


def _xlsx(caminho, titulos, nome_aba="Vendas"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nome_aba
    for t in titulos:
        ws.append(t)
    ws.append(CABECALHO)
    ws.append(["2026-08-01", "Loja 01", "Pão", 2, 3.5, 7.0])
    ws.append([None] * 6)
    ws.append(["2026-08-02", "Loja 01", "Bolo", 1, 22.0, 22.0])
    wb.save(caminho)


@pytest.mark.parametrize("n_titulos", [0, 2, 4])
def test_cabecalho_com_titulos(tmp_path, sinonimos, n_titulos):
    titulos = [["RELATÓRIO"], ["Rede"], ["Período"], []][:n_titulos]
    if n_titulos == 4:
        titulos[3] = []
    f = tmp_path / "a.xlsx"
    _xlsx(f, titulos)
    r = ler_arquivo(f, sinonimos)
    assert r.ok and r.aba == "Vendas"
    assert r.linha_cabecalho == n_titulos + 1
    assert list(r.dados.columns) == CABECALHO + ["linha_origem"]
    # inclui a linha vazia (3 linhas de dados) e linha_origem é a linha real
    assert list(r.dados["linha_origem"]) == [n_titulos + 2, n_titulos + 3, n_titulos + 4]
    ws = openpyxl.load_workbook(f).active
    for _, lin in r.dados.iterrows():
        if lin["Produto"] is not None:
            assert ws.cell(row=lin["linha_origem"], column=3).value == lin["Produto"]
    assert r.dados.iloc[1].drop("linha_origem").isna().all()


def test_titulo_com_dois_nomes_conhecidos_nao_e_cabecalho(tmp_path, sinonimos):
    f = tmp_path / "t.xlsx"
    _xlsx(f, [["Data", "Produto", None, None]])
    r = ler_arquivo(f, sinonimos)
    assert r.linha_cabecalho == 2


def test_detectar_cabecalho_conta_colunas_distintas(sinonimos):
    linhas = [(1, ["Qtd", "Quantidade", "QTDE"]), (2, ["Data", "Loja", "Produto"])]
    assert detectar_cabecalho(linhas, sinonimos) == 2


def test_csv_ponto_e_virgula_com_linhas_em_branco(tmp_path, sinonimos):
    f = tmp_path / "a.csv"
    with open(f, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerows([[], [], ["Título"], CABECALHO, ["2026-08-01", "Loja 01", "Pão", 2, "3,50", "7,00"],
                     [], ["2026-08-02", "Loja 01", "Bolo", 1, "22,00", "22,00"]])
    r = ler_arquivo(f, sinonimos)
    assert r.ok and r.aba == "csv"
    assert r.linha_cabecalho == 4
    assert list(r.dados["linha_origem"]) == [5, 6, 7]
    assert r.dados["Preço"][0] == "3,50"


def test_csv_latin1(tmp_path, sinonimos):
    f = tmp_path / "l.csv"
    texto = "Data;Loja;Produto;Qtd;Preço;Total\n2026-08-01;Loja 01;Pão;2;3,50;7,00\n"
    f.write_bytes(texto.encode("latin-1"))
    r = ler_arquivo(f, sinonimos)
    assert r.ok and "Preço" in r.dados.columns and r.dados["Produto"][0] == "Pão"


def test_csv_virgula(tmp_path, sinonimos):
    f = tmp_path / "v.csv"
    f.write_text("Data,Loja,Produto,Qtd\n2026-08-01,Loja 01,Pão,2\n", encoding="utf-8")
    r = ler_arquivo(f, sinonimos)
    assert r.ok and list(r.dados.columns)[:4] == ["Data", "Loja", "Produto", "Qtd"]


def test_coluna_sem_cabecalho(tmp_path, sinonimos):
    f = tmp_path / "c.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Data", "Produto", "Qtd", None, None])
    ws.append(["2026-08-01", "Pão", 2, "obs", None])
    wb.save(f)
    r = ler_arquivo(f, sinonimos)
    assert list(r.dados.columns) == ["Data", "Produto", "Qtd", "coluna_4", "linha_origem"]


def test_arquivo_corrompido_nao_lanca(tmp_path, sinonimos):
    f = tmp_path / "x.xlsx"
    f.write_text("isto não é uma planilha\n", encoding="utf-8")
    r = ler_arquivo(f, sinonimos)
    assert not r.ok and r.dados is None
    assert r.erro.startswith("Arquivo ilegível: ")


def test_sem_cabecalho_e_extensao_nao_suportada(tmp_path, sinonimos):
    f = tmp_path / "s.csv"
    f.write_text("a;b;c\n1;2;3\n", encoding="utf-8")
    assert ler_arquivo(f, sinonimos).erro.startswith("Cabeçalho não encontrado")
    g = tmp_path / "s.txt"
    g.write_text("x")
    assert "não suportada" in ler_arquivo(g, sinonimos).erro


def test_listar_arquivos(tmp_path):
    (tmp_path / "sub").mkdir()
    for nome in ["b.xlsx", "a.CSV", "c.xls", "~$x.xlsx", "_gabarito.json", "_x.xlsx", "n.txt",
                 "sub/d.xlsx"]:
        (tmp_path / nome).write_text("x")
    assert [p.name for p in listar_arquivos(tmp_path)] == ["a.CSV", "b.xlsx", "c.xls"]
    assert [p.name for p in listar_arquivos(tmp_path, recursivo=True)] == [
        "a.CSV", "b.xlsx", "c.xls", "d.xlsx"]
    with pytest.raises(FileNotFoundError):
        listar_arquivos(tmp_path / "nao_existe")


def test_integracao_dados_gerados(tmp_path, sinonimos):
    gabarito = gd.gerar(tmp_path)
    arquivos = listar_arquivos(tmp_path)
    assert len(arquivos) == 36
    inicio = time.perf_counter()
    resultados = {p.name: ler_arquivo(p, sinonimos) for p in arquivos}
    tempo = time.perf_counter() - inicio
    print(f"\nLeitura dos 36 arquivos: {tempo:.2f} s")
    assert tempo < 3

    com_erro = [n for n, r in resultados.items() if not r.ok]
    assert com_erro == ["vendas_loja05_2026-09.xlsx"]
    for nome, r in resultados.items():
        if not r.ok:
            continue
        info = gabarito["arquivos"][nome]
        n_titulos = next((int(v.split("_")[1]) for v in info["variacoes"]
                          if v.startswith("titulo_")), 0)
        assert r.linha_cabecalho == n_titulos + 1, nome
        nao_vazias = r.dados.drop(columns="linha_origem").notna().any(axis=1).sum()
        assert nao_vazias >= info["linhas_validas"], nome

    # loja11 2026-10 não tem coluna de data, mas é lida sem erro
    sem_data = resultados["vendas_loja11_2026-10.xlsx"]
    assert sem_data.ok and "Data" not in sem_data.dados.columns
    assert json.loads((tmp_path / "_gabarito.json").read_text(encoding="utf-8"))["resumo"]["arquivos"] == 36
