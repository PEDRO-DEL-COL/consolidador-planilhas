"""Padronização de nomes de coluna e de tipos (datas, números, textos). Sem I/O."""
from __future__ import annotations

import math
import re
from datetime import date, datetime, timedelta

import numpy as np
import pandas as pd

from .mapeamento import normalizar_nome

ORIGEM_SERIAL_EXCEL = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000

_RE_MILHAR_BR = re.compile(r"^\d{1,3}(\.\d{3})+$")
_RE_NUMERO = re.compile(r"^\d+(\.\d+)?$")
_RE_LOJA = re.compile(r"loja[\s_-]*(\d+)", re.IGNORECASE)


# ---------------------------------------------------------------------------
# Números
# ---------------------------------------------------------------------------
def converter_numero(valor: object) -> float | None:
    """Converte número em formato BR/US (ou com `R$`) para float; inválido -> None."""
    if valor is None or isinstance(valor, (bool, np.bool_)):
        return None
    if isinstance(valor, (int, float, np.integer, np.floating)):
        numero = float(valor)
        return None if math.isnan(numero) or math.isinf(numero) else numero
    if not isinstance(valor, str):
        return None
    texto = re.sub(r"R\$|\s", "", valor.replace(" ", " "))
    sinal = ""
    if texto.startswith("-"):
        sinal, texto = "-", texto[1:]
    if not texto:
        return None
    if "." in texto and "," in texto:
        decimal = "," if texto.rfind(",") > texto.rfind(".") else "."
        milhar = "." if decimal == "," else ","
        texto = texto.replace(milhar, "").replace(decimal, ".")
    elif "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "." in texto and _RE_MILHAR_BR.match(texto):
        texto = texto.replace(".", "")
    if not _RE_NUMERO.match(texto):
        return None
    return float(sinal + texto)


# ---------------------------------------------------------------------------
# Datas
# ---------------------------------------------------------------------------
def _serial_para_data(serial: float) -> pd.Timestamp | None:
    if not SERIAL_MIN <= serial <= SERIAL_MAX:
        return None
    return pd.Timestamp(ORIGEM_SERIAL_EXCEL + timedelta(days=int(serial)))


def _tentar(texto: str, formato: str) -> pd.Timestamp | None:
    try:
        return pd.Timestamp(datetime.strptime(texto, formato)).normalize()
    except ValueError:
        return None


def _data_de_texto(texto: str) -> pd.Timestamp | None:
    texto = texto.strip()
    if texto.isdigit():
        return _serial_para_data(int(texto))
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S",
                    "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M"):
        data = _tentar(texto, formato)
        if data is not None:
            return data
    return None


def converter_data(valor: object) -> pd.Timestamp | None:
    """Converte para Timestamp (sem hora). `dd/mm/aaaa` é sempre dia primeiro."""
    if valor is None or isinstance(valor, (bool, np.bool_)):
        return None
    if isinstance(valor, pd.Timestamp):
        return None if pd.isna(valor) else valor.normalize()
    if isinstance(valor, datetime):
        return pd.Timestamp(valor).normalize()
    if isinstance(valor, date):
        return pd.Timestamp(valor)
    if isinstance(valor, (int, float, np.integer, np.floating)):
        if math.isnan(valor):
            return None
        return _serial_para_data(float(valor))
    if isinstance(valor, str):
        return _data_de_texto(valor)
    return None


# ---------------------------------------------------------------------------
# Textos e loja
# ---------------------------------------------------------------------------
def limpar_texto(valor: object) -> str | None:
    """Tira espaços das pontas e colapsa os internos; vazio -> None."""
    if valor is None:
        return None
    if isinstance(valor, float) and math.isnan(valor):
        return None
    texto = re.sub(r"\s+", " ", str(valor).replace(" ", " ")).strip()
    return texto or None


def _formatar_loja(numero: str) -> str:
    return f"Loja {int(numero):02d}"


def extrair_loja_do_nome(nome_arquivo: str) -> str | None:
    """`vendas_loja07_2026-10.xlsx` -> `Loja 07`; sem padrão -> None."""
    m = _RE_LOJA.search(nome_arquivo)
    return _formatar_loja(m.group(1)) if m else None


def padronizar_loja(valor: object) -> str | None:
    """`' loja 7 '`, `LOJA 07` -> `Loja 07`; se não reconhecer, só limpa o texto."""
    texto = limpar_texto(valor)
    if texto is None:
        return None
    m = re.fullmatch(r"loja[\s_-]*(\d+)", texto, re.IGNORECASE)
    return _formatar_loja(m.group(1)) if m else texto


# ---------------------------------------------------------------------------
# DataFrame
# ---------------------------------------------------------------------------
def renomear_colunas(df: pd.DataFrame,
                     sinonimos: dict[str, str]) -> tuple[pd.DataFrame, list[str]]:
    """Renomeia colunas para os nomes padrão; devolve (df, colunas não mapeadas).

    Colunas desconhecidas e duplicadas (a 2ª que mapeia para o mesmo padrão) são
    descartadas. `linha_origem` é mantida.
    """
    manter: list[int] = []
    nomes: list[str] = []
    ignoradas: list[str] = []
    for posicao, coluna in enumerate(df.columns):
        padrao = coluna if coluna == "linha_origem" else sinonimos.get(normalizar_nome(coluna))
        if padrao is None or padrao in nomes:
            ignoradas.append(str(coluna))
            continue
        manter.append(posicao)
        nomes.append(padrao)
    novo = df.iloc[:, manter].copy()
    novo.columns = nomes
    return novo, ignoradas


def _converter_serie(serie: pd.Series, tipo: str) -> pd.Series:
    if tipo == "date":
        convertidas = pd.to_datetime([converter_data(v) for v in serie])
        return pd.Series(convertidas, index=serie.index).astype("datetime64[ns]")
    if tipo == "float":
        return pd.Series([converter_numero(v) for v in serie], index=serie.index, dtype="float64")
    return pd.Series([limpar_texto(v) for v in serie], index=serie.index, dtype=object)


def converter_tipos(df: pd.DataFrame, mapeamento: dict) -> pd.DataFrame:
    """Converte cada coluna padrão conforme o `tipo` do YAML; garante todas as colunas.

    Ordem: colunas padrão (ordem do YAML) + as demais do df (ex.: `linha_origem`).
    """
    saida: dict[str, pd.Series] = {}
    for coluna, info in mapeamento["colunas"].items():
        serie = df[coluna] if coluna in df.columns else pd.Series([None] * len(df), index=df.index)
        saida[coluna] = _converter_serie(serie, info.get("tipo", "str"))
    for coluna in df.columns:
        if coluna not in saida:
            saida[coluna] = df[coluna]
    return pd.DataFrame(saida, index=df.index)
