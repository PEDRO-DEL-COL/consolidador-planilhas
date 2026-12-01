"""Orquestra a consolidação: lê, padroniza, valida e junta todas as planilhas."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from .leitor import listar_arquivos, ler_arquivo
from .log import RegistroLog, definir_status
from .mapeamento import CAMINHO_PADRAO, carregar_mapeamento, indice_sinonimos
from .padronizador import (converter_tipos, extrair_loja_do_nome, padronizar_loja,
                           renomear_colunas)
from .validador import COLUNAS_PADRAO, COLUNAS_RASTREIO, validar, verificar_colunas

COLUNAS_BASE = COLUNAS_PADRAO + COLUNAS_RASTREIO


def _nome_relativo(caminho: Path, pasta_base: Path) -> str:
    try:
        return caminho.relative_to(pasta_base).as_posix()
    except ValueError:
        return caminho.name


def _juntar(partes: list[str]) -> str:
    return " | ".join(p for p in partes if p)


def _preencher_loja(df: pd.DataFrame, nome_arquivo: str) -> pd.DataFrame:
    """Padroniza `loja` e completa as células vazias com a loja do nome do arquivo."""
    df = df.copy()
    df["loja"] = df["loja"].map(padronizar_loja).astype(object)
    df["loja"] = df["loja"].where(df["loja"].notna(), extrair_loja_do_nome(nome_arquivo))
    return df


def _base_vazia() -> pd.DataFrame:
    """DataFrame vazio com as colunas e os dtypes da base consolidada."""
    tipos = {"data": "datetime64[ns]", "quantidade": "float64", "preco_unitario": "float64",
             "valor_total": "float64", "linha_origem": "int64"}
    return pd.DataFrame({c: pd.Series(dtype=tipos.get(c, object)) for c in COLUNAS_BASE})


def processar_arquivo(caminho: Path, pasta_base: Path, sinonimos: dict[str, str],
                      mapeamento: dict) -> tuple[pd.DataFrame | None, RegistroLog]:
    """Processa um arquivo. Nunca lança exceção: falhas viram `RegistroLog` com ERRO."""
    caminho, pasta_base = Path(caminho), Path(pasta_base)
    nome = _nome_relativo(caminho, pasta_base)
    log = RegistroLog(arquivo=nome, aba="", status="ERRO")
    try:
        leitura = ler_arquivo(caminho, sinonimos)
        log.aba = leitura.aba
        if not leitura.ok:
            log.mensagem = leitura.erro or "Falha na leitura"
            return None, log

        bruto = leitura.dados
        log.linhas_lidas = len(bruto)
        df, ignoradas = renomear_colunas(bruto, sinonimos)
        nota = f"Colunas ignoradas: {', '.join(ignoradas)}" if ignoradas else ""
        presentes = [c for c in df.columns if c != "linha_origem"]

        erros = verificar_colunas(presentes, mapeamento)
        if erros:
            log.linhas_descartadas = log.linhas_lidas
            log.mensagem = _juntar([*erros, nota])
            return None, log

        res = validar(converter_tipos(df, mapeamento), presentes)
        dados = _preencher_loja(res.dados, caminho.name)
        dados["arquivo_origem"] = nome
        dados["aba_origem"] = leitura.aba
        dados = dados[COLUNAS_BASE]

        log.linhas_validas = len(dados)
        log.linhas_descartadas = log.linhas_lidas - log.linhas_validas
        log.status = definir_status(res.erros, res.avisos)
        log.mensagem = _juntar([*res.erros, *res.avisos, nota])
        return (dados if not res.erros else None), log
    except Exception as e:  # noqa: BLE001 - contrato: um arquivo nunca derruba o processo
        log.status = "ERRO"
        log.mensagem = f"Erro inesperado: {type(e).__name__}: {' '.join(str(e).split())[:120]}"
        return None, log


def consolidar(pasta: Path, recursivo: bool = False,
               caminho_mapeamento: Path = CAMINHO_PADRAO) -> tuple[pd.DataFrame, list[RegistroLog]]:
    """Consolida todas as planilhas da pasta; devolve (base, registros do log)."""
    pasta = Path(pasta)
    mapeamento = carregar_mapeamento(caminho_mapeamento)
    sinonimos = indice_sinonimos(mapeamento)

    partes: list[pd.DataFrame] = []
    registros: list[RegistroLog] = []
    for caminho in listar_arquivos(pasta, recursivo):
        df, log = processar_arquivo(caminho, pasta, sinonimos, mapeamento)
        registros.append(log)
        if df is not None and not df.empty:
            partes.append(df)

    if not partes:
        return _base_vazia(), registros
    base = pd.concat(partes, ignore_index=True)[COLUNAS_BASE]
    base = base.sort_values(["data", "loja", "arquivo_origem", "linha_origem"],
                            kind="stable").reset_index(drop=True)
    return base, registros
