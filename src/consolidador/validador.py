"""Regras de validação (colunas obrigatórias, linhas de total, valores). Sem I/O."""
from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass, field

import pandas as pd

from .mapeamento import normalizar_nome

COLUNAS_PADRAO = ["data", "loja", "produto", "categoria", "quantidade",
                  "preco_unitario", "valor_total", "vendedor"]
COLUNAS_RASTREIO = ["arquivo_origem", "aba_origem", "linha_origem"]
TOLERANCIA = 0.05
MAX_LINHAS_CITADAS = 5


@dataclass
class ResultadoValidacao:
    """Resultado da validação de um arquivo já convertido."""
    dados: pd.DataFrame
    vazias: int = 0
    total: int = 0
    invalidas: int = 0
    avisos: list[str] = field(default_factory=list)
    erros: list[str] = field(default_factory=list)

    @property
    def validas(self) -> int:
        return len(self.dados)


def verificar_colunas(colunas_presentes: Iterable[str], mapeamento: dict) -> list[str]:
    """Erros de estrutura: obrigatórias ausentes e falta de valor_total/preco_unitario."""
    presentes = set(colunas_presentes)
    erros: list[str] = []
    faltam = [c for c, info in mapeamento["colunas"].items()
              if info.get("obrigatoria") and c not in presentes]
    if faltam:
        erros.append("Coluna(s) obrigatória(s) ausente(s): " + ", ".join(faltam))
    if "valor_total" not in presentes and "preco_unitario" not in presentes:
        erros.append("Faltam valor_total e preco_unitario (ao menos uma das duas é necessária)")
    return erros


def eh_linha_total(produto: object) -> bool:
    """True se o produto indica linha de total/subtotal."""
    return "total" in normalizar_nome(produto)


def linha_vazia(linha: pd.Series) -> bool:
    """True se todas as colunas de dados padrão da linha estão vazias."""
    return all(pd.isna(linha[c]) for c in COLUNAS_PADRAO if c in linha.index)


def _numeros_linha(df: pd.DataFrame) -> list[int]:
    serie = df["linha_origem"] if "linha_origem" in df.columns else pd.Series(df.index + 1)
    return [int(n) for n in serie]


def _mensagem(df: pd.DataFrame, texto: str) -> str:
    nums = _numeros_linha(df)
    citadas = ", ".join(map(str, nums[:MAX_LINHAS_CITADAS]))
    if len(nums) > MAX_LINHAS_CITADAS:
        citadas += "..."
    return f"{len(nums)} linha(s) {texto} (linhas {citadas})"


def validar(df: pd.DataFrame, colunas_originais: Iterable[str]) -> ResultadoValidacao:
    """Valida o df convertido (que tem todas as colunas padrão).

    `colunas_originais`: colunas padrão que existiam de fato no arquivo.
    Ordem: vazias -> totais -> inválidas -> cálculo/divergência de valor_total.
    """
    originais = set(colunas_originais)
    res = ResultadoValidacao(dados=df.iloc[0:0])

    vazias = df.apply(linha_vazia, axis=1) if len(df) else pd.Series(dtype=bool)
    res.vazias = int(vazias.sum())
    df = df[~vazias]

    totais = df["produto"].map(eh_linha_total).astype(bool)
    res.total = int(totais.sum())
    df = df[~totais].copy()

    calculado = (df["quantidade"] * df["preco_unitario"]).round(2)
    divergente = pd.Series(False, index=df.index)
    if {"valor_total", "preco_unitario", "quantidade"} <= originais:
        divergente = (df["valor_total"] - calculado).abs() > TOLERANCIA + 1e-9
    if "valor_total" in originais:
        df["valor_total"] = df["valor_total"].fillna(calculado)
    else:
        df["valor_total"] = calculado

    invalida = df["data"].isna() | df["quantidade"].isna() | df["valor_total"].isna()
    res.invalidas = int(invalida.sum())
    if invalida.any():
        res.avisos.append(_mensagem(df[invalida], "descartada(s) por data, quantidade ou valor inválidos"))
    divergente = divergente & ~invalida
    if divergente.any():
        res.avisos.append(_mensagem(df[divergente], "com valor_total divergente de qtd × preço"))

    res.dados = df[~invalida].reset_index(drop=True)
    if res.dados.empty:
        res.erros.append("Nenhuma linha válida após a validação")
    return res
