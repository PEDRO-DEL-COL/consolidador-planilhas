"""Leitura crua das planilhas (só I/O): acha o cabeçalho e devolve as linhas como vieram."""
from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from .mapeamento import normalizar_nome

EXTENSOES = {".xlsx", ".xls", ".csv"}
ERRO_SEM_CABECALHO = ("Cabeçalho não encontrado "
                      "(nenhuma linha com 3+ colunas conhecidas nas primeiras 30 linhas)")

Linhas = list[tuple[int, list]]


@dataclass
class ResultadoLeitura:
    """Resultado da leitura de um arquivo (nunca lança exceção)."""
    caminho: Path
    aba: str
    linha_cabecalho: int | None = None
    dados: pd.DataFrame | None = None
    erro: str | None = None

    @property
    def ok(self) -> bool:
        return self.erro is None and self.dados is not None


def listar_arquivos(pasta: Path, recursivo: bool = False) -> list[Path]:
    """Lista planilhas (.xlsx/.xls/.csv) da pasta, ignorando `~$*` e `_*`, ordenadas."""
    pasta = Path(pasta)
    if not pasta.is_dir():
        raise FileNotFoundError(f"Pasta não encontrada: {pasta}")
    candidatos = pasta.rglob("*") if recursivo else pasta.glob("*")
    return sorted(
        p for p in candidatos
        if p.is_file() and p.suffix.lower() in EXTENSOES
        and not p.name.startswith(("~$", "_")))


# ---------------------------------------------------------------------------
# Leitura crua por formato: devolve (aba, [(número_real_da_linha, [células])])
# ---------------------------------------------------------------------------
def _ler_xlsx(caminho: Path) -> tuple[str, Linhas]:
    from openpyxl import load_workbook
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        ws = wb.active
        linhas = [(n, list(row)) for n, row in enumerate(ws.iter_rows(values_only=True), start=1)]
        return ws.title, linhas
    finally:
        wb.close()


def _decodificar(caminho: Path) -> str:
    bruto = caminho.read_bytes()
    try:
        return bruto.decode("utf-8-sig")
    except UnicodeDecodeError:
        return bruto.decode("latin-1")


def _detectar_delimitador(amostra: str) -> str:
    try:
        d = csv.Sniffer().sniff(amostra, delimiters=";,").delimiter
        if d in ";,":
            return d
    except csv.Error:
        pass
    return ";"


def _ler_csv(caminho: Path) -> tuple[str, Linhas]:
    texto = _decodificar(caminho)
    delim = _detectar_delimitador(texto[:8192])
    leitor = csv.reader(io.StringIO(texto, newline=""), delimiter=delim)
    return "csv", [(n, list(row)) for n, row in enumerate(leitor, start=1)]


def _ler_xls(caminho: Path) -> tuple[str, Linhas]:
    """Lê .xls via pandas/xlrd (primeira aba); número da linha = índice + 1. Sem testes."""
    with pd.ExcelFile(caminho, engine="xlrd") as xls:
        nome = xls.sheet_names[0]
        df = xls.parse(nome, header=None, dtype=object)
    df = df.astype(object).where(df.notna(), None)
    return nome, [(i + 1, list(row)) for i, row in enumerate(df.itertuples(index=False))]


_LEITORES = {".xlsx": _ler_xlsx, ".csv": _ler_csv, ".xls": _ler_xls}


# ---------------------------------------------------------------------------
def detectar_cabecalho(linhas: Linhas, sinonimos: dict[str, str],
                       minimo: int = 3, max_linhas: int = 30) -> int | None:
    """Número real da primeira linha com >= `minimo` colunas padrão distintas conhecidas."""
    for numero, celulas in linhas[:max_linhas]:
        padroes = {sinonimos[n] for c in celulas
                   if (n := normalizar_nome(c)) in sinonimos}
        if len(padroes) >= minimo:
            return numero
    return None


def _vazio(valor: object) -> bool:
    if valor is None:
        return True
    if isinstance(valor, str):
        return valor.strip() == ""
    try:
        return bool(pd.isna(valor))
    except (TypeError, ValueError):
        return False


def _montar_dataframe(linhas: Linhas, num_cabecalho: int) -> pd.DataFrame:
    """Monta o DataFrame a partir do cabeçalho; mantém todas as linhas seguintes."""
    posicao = next(i for i, (n, _) in enumerate(linhas) if n == num_cabecalho)
    cabecalho = linhas[posicao][1]
    corpo = linhas[posicao + 1:]
    largura = max([len(cabecalho)] + [len(c) for _, c in corpo])
    nomes = [("" if _vazio(c) else str(c).strip()) for c in cabecalho]
    nomes += [""] * (largura - len(nomes))

    valores = [[None if _vazio(v) else v for v in (c + [None] * (largura - len(c)))[:largura]]
               for _, c in corpo]

    colunas: list[str] = []
    series: list[pd.Series] = []
    for j, nome in enumerate(nomes):
        serie = [linha[j] for linha in valores]
        if not nome:
            if all(v is None for v in serie):
                continue
            nome = f"coluna_{j + 1}"
        colunas.append(nome)
        series.append(pd.Series(serie, dtype=object))

    series.append(pd.Series([n for n, _ in corpo], dtype="int64"))
    colunas.append("linha_origem")
    df = pd.concat(series, axis=1)
    df.columns = colunas
    return df


def ler_arquivo(caminho: Path, sinonimos: dict[str, str]) -> ResultadoLeitura:
    """Lê uma planilha e devolve `ResultadoLeitura`; erros viram `erro`, nunca exceção."""
    caminho = Path(caminho)
    ext = caminho.suffix.lower()
    aba = "csv" if ext == ".csv" else ""
    try:
        if ext not in _LEITORES:
            return ResultadoLeitura(caminho, aba, erro=f"Extensão não suportada: {ext or '(nenhuma)'}")
        aba, linhas = _LEITORES[ext](caminho)
        numero = detectar_cabecalho(linhas, sinonimos)
        if numero is None:
            return ResultadoLeitura(caminho, aba, erro=ERRO_SEM_CABECALHO)
        return ResultadoLeitura(caminho, aba, numero, _montar_dataframe(linhas, numero))
    except Exception as e:  # noqa: BLE001 - contrato: nunca lançar
        msg = " ".join(str(e).split())[:120]
        return ResultadoLeitura(caminho, aba, erro=f"Arquivo ilegível: {type(e).__name__}: {msg}")
