"""Registro por arquivo processado (Log)."""
from __future__ import annotations

from dataclasses import asdict, dataclass

import pandas as pd

COLUNAS_LOG = ["arquivo", "aba", "status", "linhas_lidas", "linhas_validas",
               "linhas_descartadas", "mensagem"]


@dataclass
class RegistroLog:
    """Uma linha do Log: o que aconteceu com um arquivo."""
    arquivo: str
    aba: str
    status: str            # "OK" | "AVISO" | "ERRO"
    linhas_lidas: int = 0
    linhas_validas: int = 0
    linhas_descartadas: int = 0
    mensagem: str = ""


def definir_status(erros: list[str], avisos: list[str]) -> str:
    """ERRO se houver erros; AVISO se houver avisos; senão OK."""
    return "ERRO" if erros else "AVISO" if avisos else "OK"


def para_dataframe(registros: list[RegistroLog]) -> pd.DataFrame:
    """Converte os registros em DataFrame com as colunas do Log."""
    return pd.DataFrame([asdict(r) for r in registros], columns=COLUNAS_LOG)
