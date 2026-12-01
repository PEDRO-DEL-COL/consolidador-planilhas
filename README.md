# 📊 Consolidador de Planilhas

![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue)
![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-green)
![Testes pytest](https://img.shields.io/badge/testes-pytest-brightgreen)

> Junta 36 planilhas de lojas, cada uma de um jeito, em um único Excel pronto para usar, em segundos, em vez de 2 horas de copia e cola.

<!-- Quando o GIF existir, descomente a linha abaixo (roteiro em docs/portfolio.md): -->
<!-- ![Demonstração](docs/img/demo.gif) -->

![Saída no terminal](docs/img/terminal.svg)

## O problema
A Rede Sabor da Serra (fictícia) tem 12 padarias. Todo mês cada loja manda uma planilha de vendas, e elas nunca vêm iguais: colunas com nomes diferentes, títulos antes do cabeçalho, vírgula ou ponto nos decimais, datas em vários formatos. O financeiro perde horas copiando e colando, e erra.

## A solução
- Lê todos os `.xlsx`, `.xls` e `.csv` de uma pasta, mesmo com formatos diferentes.
- Detecta o cabeçalho e padroniza nomes de colunas, datas e números.
- Remove linhas vazias e linhas de total, e confere os totais.
- Gera um Excel com a base consolidada, resumo por loja, resumo por mês e um **log por arquivo** (OK, AVISO ou ERRO).
- Se um arquivo estiver quebrado, registra o erro no log e segue para o próximo: **um arquivo ruim não derruba o processo**.

## Antes x Depois
| Antes (manual) | Depois (automatizado) |
|---|---|
| 36 planilhas diferentes, ~2h de copia e cola | 1 comando, ~1 segundo |
| Erros de digitação passam despercebidos | O log aponta o arquivo e a linha com problema |

## Resultado
Baixe o [`exemplos/saida_exemplo.xlsx`](exemplos/saida_exemplo.xlsx) para ver o resultado sem instalar nada.

<!-- ![Aba Base_Consolidada](docs/img/excel_base.png) -->
<!-- ![Aba Resumo_Loja](docs/img/excel_resumo.png) -->

| Aba | Conteúdo |
|---|---|
| `Base_Consolidada` | Todas as vendas válidas, padronizadas, com arquivo, aba e linha de origem |
| `Resumo_Loja` | Faturamento, quantidade, nº de vendas e ticket médio por loja, com linha de total |
| `Resumo_Mes` | Faturamento por loja e mês (ago/2026, set/2026...), com totais |
| `Log` | Um registro por arquivo: status (OK/AVISO/ERRO), linhas lidas/válidas/descartadas e mensagem |

Cada aba é uma Tabela do Excel (filtros prontos), com cabeçalho congelado e valores em R$.

## Como usar
```powershell
git clone https://github.com/PEDRO-DEL-COL/consolidador-planilhas.git
cd consolidador-planilhas
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python scripts/gerar_dados.py
python -m consolidador --entrada dados/entrada
```

O gerador cria 36 planilhas bagunçadas em `dados/entrada/` e um `_gabarito.json` com os totais esperados. O consolidador gera `dados/saida/consolidado_AAAA-MM-DD.xlsx`.

Exemplos:
```powershell
python -m consolidador --entrada dados/entrada --saida dados/saida/consolidado.xlsx --formato csv
python -m consolidador --entrada minhas_planilhas --recursivo
```

| Parâmetro | Descrição | Padrão |
|---|---|---|
| `--entrada`, `-e` | Pasta com as planilhas (obrigatório) | |
| `--saida`, `-s` | Arquivo Excel de saída | `dados/saida/consolidado_AAAA-MM-DD.xlsx` |
| `--mapeamento`, `-m` | YAML com os sinônimos de colunas | `config/mapeamento_colunas.yaml` |
| `--recursivo`, `-r` | Inclui subpastas | desligado |
| `--formato`, `-f` | `xlsx` (só Excel) ou `csv` (Excel + CSV da base) | `xlsx` |

Códigos de saída: `0` sucesso (arquivos com ERRO ficam registrados no log); `1` nenhuma linha válida ou arquivo de saída aberto no Excel; `2` pasta de entrada ou mapeamento inexistente.

## Rodar os testes
```powershell
pytest
```
Os testes geram as planilhas fictícias, rodam o programa de verdade e conferem o Excel de saída contra o `_gabarito.json` (total e número de linhas de cada arquivo, status do log, resumos por loja e por mês, tempo de execução).

## Como adaptar para as suas planilhas
Cada coluna padrão tem uma lista de nomes aceitos em `config/mapeamento_colunas.yaml` (sem diferenciar maiúsculas, acentos ou espaços nas pontas). Se as suas planilhas chamam a data de "Emissão", basta adicionar o sinônimo:
```yaml
  data:
    obrigatoria: true
    sinonimos: [Data, Dt. Venda, DATA_VENDA, Dia, Emissão]
```
Para regenerar o exemplo e a imagem do terminal: `python scripts/gerar_exemplo.py`.

## Tecnologias
Python · pandas · openpyxl · PyYAML · rich · typer · Faker · pytest

## Estrutura do projeto
```
config/mapeamento_colunas.yaml   # sinônimos de colunas
dados/entrada/                   # planilhas fictícias geradas
dados/saida/                     # resultado (ignorado pelo git)
docs/SPEC.md                     # especificação
docs/portfolio.md                # roteiro do material de portfólio (GIF, prints, textos)
docs/img/                        # imagens do README
exemplos/saida_exemplo.xlsx      # resultado pronto, para baixar
scripts/gerar_dados.py           # gerador de dados fictícios
scripts/gerar_exemplo.py         # regenera o exemplo e a imagem do terminal
src/consolidador/                # pacote Python
  mapeamento.py                  # normalização de nomes e sinônimos de colunas
  leitor.py                      # leitura crua das planilhas (xlsx/xls/csv)
  padronizador.py                # conversão de números, datas, textos e nomes de coluna
  validador.py                   # regras: colunas obrigatórias, totais, valor_total
  log.py                         # registro por arquivo (OK/AVISO/ERRO)
  consolidacao.py                # orquestra leitura + padronização + validação
  relatorio.py                   # resumos e escrita do Excel/CSV
  main.py                        # CLI (typer + rich): python -m consolidador
tests/                           # testes (pytest), incluindo o de ponta a ponta
```

## Adaptável para o seu negócio
Precisa de algo parecido? Este projeto pode ser adaptado para as suas planilhas e regras.

---
Feito por **Pedro** · Automação de planilhas e processos com Python e Excel
