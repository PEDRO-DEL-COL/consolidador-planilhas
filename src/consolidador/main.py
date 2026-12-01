"""Interface de linha de comando do Consolidador de Planilhas."""
from __future__ import annotations

import sys
from contextlib import nullcontext
import time
from datetime import date
from enum import Enum
from pathlib import Path
from typing import Optional

import typer
from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from .consolidacao import consolidar
from .mapeamento import CAMINHO_PADRAO
from .relatorio import escrever_csv, escrever_excel

app = typer.Typer(add_completion=False, help="Consolida planilhas de vendas em um único Excel.")

CORES_STATUS = {"OK": "green", "AVISO": "yellow", "ERRO": "red"}
TAMANHO_MSG = 70


class Formato(str, Enum):
    """Formatos de saída: `csv` gera o Excel e também o CSV da base."""
    xlsx = "xlsx"
    csv = "csv"


def formatar_brl(valor: float) -> str:
    """Formata em reais no padrão brasileiro: R$ 112.121,75."""
    texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def _resumir(mensagem: str) -> str:
    """Primeira parte da mensagem, truncada para caber na tabela."""
    primeira = mensagem.split(" | ")[0].strip()
    extra = " (+)" if " | " in mensagem else ""
    if len(primeira) > TAMANHO_MSG:
        primeira = primeira[:TAMANHO_MSG - 1] + "…"
    return primeira + extra


def _configurar_console() -> None:
    """Força UTF-8 na saída para os acentos aparecerem no console do Windows."""
    for fluxo in (sys.stdout, sys.stderr):
        try:
            fluxo.reconfigure(encoding="utf-8")  # type: ignore[union-attr]
        except (AttributeError, ValueError, OSError):
            pass


def _tabela_log(registros) -> Table:
    tabela = Table(title="Arquivos processados", box=box.SIMPLE_HEAD, expand=False)
    tabela.add_column("Arquivo", overflow="fold")
    tabela.add_column("Status")
    tabela.add_column("Válidas", justify="right")
    tabela.add_column("Mensagem", overflow="fold")
    for r in registros:
        cor = CORES_STATUS.get(r.status, "white")
        tabela.add_row(r.arquivo, f"[{cor}]{r.status}[/{cor}]", str(r.linhas_validas),
                       _resumir(r.mensagem))
    return tabela



def _aguarde(console: Console, mensagem: str):
    """Spinner no terminal; desligado quando a saída está sendo gravada (SVG)."""
    return nullcontext() if console.record else console.status(mensagem)

def rodar(
    entrada: Path,
    saida: Optional[Path] = None,
    mapeamento: Path = CAMINHO_PADRAO,
    recursivo: bool = False,
    formato: Formato = Formato.xlsx,
    console: Optional[Console] = None,
    erro: Optional[Console] = None,
) -> int:
    """Executa a consolidação e exibe o resultado em `console`. Devolve o código de saída.

    Os consoles são parâmetros para permitir gravar a saída (ex.: SVG para o README).
    """
    console = console or Console()
    erro = erro or Console(stderr=True)

    if not entrada.is_dir():
        erro.print(f"[red]Pasta de entrada não encontrada: {entrada}[/red]")
        return 2
    if not mapeamento.is_file():
        erro.print(f"[red]Arquivo de mapeamento não encontrado: {mapeamento}[/red]")
        return 2
    if saida is None:
        saida = Path("dados/saida") / f"consolidado_{date.today().isoformat()}.xlsx"

    console.print(Panel.fit("[bold]Consolidador de Planilhas[/bold]\nRede Sabor da Serra",
                            border_style="cyan"))
    inicio = time.perf_counter()
    with _aguarde(console, "Lendo e consolidando as planilhas..."):
        base, registros = consolidar(entrada, recursivo, mapeamento)

    console.print(_tabela_log(registros))

    gerados: list[Path] = []
    try:
        with _aguarde(console, "Gravando os arquivos de saída..."):
            gerados.append(escrever_excel(base, registros, saida))
            if formato == Formato.csv and not base.empty:
                gerados.append(escrever_csv(base, saida.with_suffix(".csv")))
    except PermissionError:
        erro.print(f"[red]Não foi possível gravar. Feche o arquivo {saida} no Excel "
                   "e rode de novo.[/red]")
        return 1
    duracao = time.perf_counter() - inicio

    contagem = {s: sum(r.status == s for r in registros) for s in CORES_STATUS}
    faturamento = float(base["valor_total"].sum()) if not base.empty else 0.0
    linhas = [
        f"Arquivos lidos: [bold]{len(registros)}[/bold]  "
        f"([green]{contagem['OK']} OK[/green] / [yellow]{contagem['AVISO']} AVISO[/yellow] / "
        f"[red]{contagem['ERRO']} ERRO[/red])",
        f"Linhas consolidadas: [bold]{len(base)}[/bold]",
        f"Faturamento total: [bold]{formatar_brl(faturamento)}[/bold]",
        f"Tempo total: {duracao:.1f}s",
        *[f"Gerado: [cyan]{p}[/cyan]" for p in gerados],
    ]
    console.print(Panel("\n".join(linhas), title="Resumo", border_style="green", expand=False))

    if base.empty:
        erro.print("[red]Nenhuma linha válida foi encontrada. Veja a aba Log do Excel.[/red]")
        return 1
    return 0


@app.command()
def executar(
    entrada: Path = typer.Option(..., "--entrada", "-e", help="Pasta com as planilhas de entrada."),
    saida: Optional[Path] = typer.Option(
        None, "--saida", "-s",
        help="Arquivo Excel de saída. Padrão: dados/saida/consolidado_AAAA-MM-DD.xlsx."),
    mapeamento: Path = typer.Option(
        CAMINHO_PADRAO, "--mapeamento", "-m", help="YAML com os sinônimos de colunas."),
    recursivo: bool = typer.Option(False, "--recursivo", "-r", help="Incluir subpastas."),
    formato: Formato = typer.Option(
        Formato.xlsx, "--formato", "-f",
        help="xlsx gera só o Excel; csv gera o Excel e também o CSV da base."),
) -> None:
    """Consolida as planilhas de vendas das lojas em um único Excel (base, resumos e log)."""
    _configurar_console()
    codigo = rodar(entrada, saida, mapeamento, recursivo, formato)
    if codigo:
        raise typer.Exit(codigo)


def main() -> None:
    """Ponto de entrada: `python -m consolidador`."""
    app()


if __name__ == "__main__":
    main()
