# 📊 Consolidador de Planilhas

> Junta dezenas de planilhas de lojas, cada uma de um jeito, em uma base única e limpa, com resumo e log de erros, em segundos.

> **Status:** em desenvolvimento. Hoje existe a estrutura do projeto e o gerador de dados fictícios; a consolidação em si (leitura, padronização e relatório) vem nas próximas etapas.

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
```

O gerador cria 36 planilhas bagunçadas em `dados/entrada/` e um `_gabarito.json` com os totais esperados. O comando de consolidação (`python -m consolidador`) ainda está em construção.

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
tests/                           # testes (pytest)
```

## Adaptável para o seu negócio
Precisa de algo parecido? Este projeto pode ser adaptado para as suas planilhas e regras.

---
Feito por **Pedro** · Automação de planilhas e processos com Python e Excel
