"""Testes da CLI com CliRunner."""
import gerar_dados
from typer.testing import CliRunner

from consolidador.main import app

runner = CliRunner()


def _dados(tmp_path):
    entrada = tmp_path / "entrada"
    gab = gerar_dados.gerar(entrada)
    return entrada, gab


def test_cli_xlsx(tmp_path):
    entrada, gab = _dados(tmp_path)
    saida = tmp_path / "saida" / "c.xlsx"
    r = runner.invoke(app, ["--entrada", str(entrada), "--saida", str(saida)])
    assert r.exit_code == 0, r.output
    assert saida.exists() and not saida.with_suffix(".csv").exists()
    assert "112.121,75" in r.output
    assert "ERRO" in r.output


def test_cli_csv_gera_os_dois(tmp_path):
    entrada, _ = _dados(tmp_path)
    saida = tmp_path / "c.xlsx"
    r = runner.invoke(app, ["--entrada", str(entrada), "--saida", str(saida), "--formato", "csv"])
    assert r.exit_code == 0, r.output
    assert saida.exists() and saida.with_suffix(".csv").exists()


def test_cli_entrada_inexistente(tmp_path):
    r = runner.invoke(app, ["--entrada", str(tmp_path / "nada")])
    assert r.exit_code == 2


def test_cli_mapeamento_inexistente(tmp_path):
    entrada, _ = _dados(tmp_path)
    r = runner.invoke(app, ["--entrada", str(entrada), "--mapeamento", str(tmp_path / "x.yaml")])
    assert r.exit_code == 2


def test_cli_recursivo(tmp_path):
    entrada = tmp_path / "entrada"
    gerar_dados.gerar(entrada / "sub")
    saida = tmp_path / "c.xlsx"
    sem = runner.invoke(app, ["--entrada", str(entrada), "--saida", str(saida)])
    assert sem.exit_code == 1 and saida.exists()  # nenhuma linha válida, mas gera o Log
    com = runner.invoke(app, ["--entrada", str(entrada), "--saida", str(saida), "--recursivo"])
    assert com.exit_code == 0, com.output
    assert "112.121,75" in com.output
