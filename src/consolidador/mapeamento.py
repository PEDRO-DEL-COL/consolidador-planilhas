"""Mapeamento de nomes de coluna (sinônimos) para as colunas padrão."""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path

import yaml

RAIZ = Path(__file__).resolve().parents[2]
CAMINHO_PADRAO = RAIZ / "config" / "mapeamento_colunas.yaml"


def normalizar_nome(texto: object) -> str:
    """Normaliza um nome de coluna: sem acentos, minúsculo, `_` e `.` viram espaço."""
    if texto is None:
        return ""
    s = unicodedata.normalize("NFKD", str(texto))
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    s = s.replace("_", " ").replace(".", " ")
    return re.sub(r"\s+", " ", s).strip()


def carregar_mapeamento(caminho: Path = CAMINHO_PADRAO) -> dict:
    """Lê o YAML de mapeamento; erro claro se o arquivo não existir."""
    caminho = Path(caminho)
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo de mapeamento não encontrado: {caminho}")
    with open(caminho, encoding="utf-8") as f:
        mapeamento = yaml.safe_load(f)
    if not isinstance(mapeamento, dict) or "colunas" not in mapeamento:
        raise ValueError(f"Mapeamento inválido (falta a chave 'colunas'): {caminho}")
    return mapeamento


def indice_sinonimos(mapeamento: dict) -> dict[str, str]:
    """Devolve {nome normalizado: coluna padrão}, incluindo o próprio nome padrão.

    Levanta ValueError se dois padrões disputarem o mesmo sinônimo.
    """
    indice: dict[str, str] = {}
    for padrao, info in mapeamento["colunas"].items():
        for nome in [padrao, *(info.get("sinonimos") or [])]:
            chave = normalizar_nome(nome)
            if not chave:
                continue
            if indice.get(chave, padrao) != padrao:
                raise ValueError(
                    f"Sinônimo '{chave}' duplicado entre '{indice[chave]}' e '{padrao}'")
            indice[chave] = padrao
    return indice
