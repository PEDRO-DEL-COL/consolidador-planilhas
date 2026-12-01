"""Regenera o material de demonstração do projeto a partir de `dados/entrada`.

Gera:
  - exemplos/saida_exemplo.xlsx  (resultado real da consolidação)
  - docs/img/terminal.svg        (saída real da CLI, usada no README)

Uso:  python scripts/gerar_exemplo.py
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

from rich.console import Console

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src"))
sys.path.insert(0, str(RAIZ / "scripts"))

from consolidador.main import _configurar_console, rodar  # noqa: E402

LARGURA_TERMINAL = 110


def main() -> int:
    _configurar_console()
    os.chdir(RAIZ)  # caminhos relativos na saída (ex.: "Gerado: exemplos/saida_exemplo.xlsx")
    entrada = Path("dados/entrada")
    if not any(entrada.glob("vendas_*")):
        import gerar_dados
        gerar_dados.gerar(entrada)

    saida = Path("exemplos/saida_exemplo.xlsx")
    saida.parent.mkdir(exist_ok=True)
    svg = Path("docs/img/terminal.svg")
    svg.parent.mkdir(parents=True, exist_ok=True)

    console = Console(record=True, width=LARGURA_TERMINAL, force_terminal=True,
                      color_system="truecolor")
    codigo = rodar(entrada, saida, console=console)
    if codigo:
        return codigo
    console.save_svg(str(svg), title="Consolidador de Planilhas")
    print(f"Gerados: {saida} e {svg}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
