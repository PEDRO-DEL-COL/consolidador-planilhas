# 📊 Consolidador de Planilhas

> Junta dezenas de planilhas de lojas, cada uma de um jeito, em uma base única e limpa, com resumo e log de erros, em segundos.

> **Status:** em desenvolvimento. Hoje existe a estrutura do projeto e o gerador de dados fictícios; a consolidação e a CLI já funcionam; faltam exemplos e demonstração.

<!-- ![Demonstração](docs/img/demo.gif) -->

## O problema
A Rede Sabor da Serra (fictícia) tem 12 padarias. Todo mês cada loja manda uma planilha de vendas, e elas nunca vêm iguais: colunas com nomes diferentes, títulos antes do cabeçalho, vírgula ou ponto nos decimais, datas em vários formatos. O financeiro perde horas copiando e colando, e erra.

## A solução (planejada)
- Lê todos os `.xlsx`, `.xls` e `.csv` de uma pasta.
- Detecta o cabeçalho e padroniza nomes de colunas, datas e números.
- Remove linhas vazias e linhas de total; confere os totais.
- Gera um Excel com a base consolidada, resumo por loja, resumo por mês e um log por arquivo.
- Se um arquivo estiver quebrado, registra no log e segue para o próximo.

## Antes x Depois
| Antes (manual) | Depois (automatizado) |
|---|---|
| 36 arquivos, ~2h de copia e cola | 1 comando, poucos segundos |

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

### O que o Excel contém
| Aba | Conteúdo |
|---|---|
| `Base_Consolidada` | Todas as vendas válidas, padronizadas, com arquivo, aba e linha de origem |
| `Resumo_Loja` | Faturamento, quantidade, nº de vendas e ticket médio por loja, com linha de total |
| `Resumo_Mes` | Faturamento por loja e mês (ago/2026, set/2026...), com totais |
| `Log` | Um registro por arquivo: status (OK/AVISO/ERRO), linhas lidas/válidas/descartadas e mensagem |

Cada aba é uma Tabela do Excel (filtros prontos), com cabeçalho congelado e valores em R$.

## Tecnologias
Python · pandas · openpyxl · PyYAML · rich · typer · Faker · pytest

## Estrutura do projeto
```
config/mapeamento_colunas.yaml   # sinônimos de colunas
dados/entrada/                   # planilhas fictícias geradas
dados/saida/                     # resultado (ignorado pelo git)
docs/SPEC.md                     # especificação
scripts/gerar_dados.py           # gerador de dados fictícios
src/consolidador/                # pacote Python
  mapeamento.py                  # normalização de nomes e sinônimos de colunas
  leitor.py                      # leitura crua das planilhas (xlsx/xls/csv)
  padronizador.py                # conversão de números, datas, textos e nomes de coluna
  validador.py                   # regras: colunas obrigatórias, totais, valor_total
  log.py                         # registro por arquivo (OK/AVISO/ERRO)
  consolidacao.py                # orquestra leitura + padronização + validação
  relatorio.py                   # resumos e escrita do Excel/CSV
  main.py                        # CLI (typer + rich): python -m consolidador
tests/                           # testes (pytest)
```

## Adaptável para o seu negócio
Precisa de algo parecido? Este projeto pode ser adaptado para as suas planilhas e regras.

---
Feito por **Pedro** · Automação de planilhas e processos com Python e Excel
