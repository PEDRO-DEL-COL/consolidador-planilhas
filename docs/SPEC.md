# Projeto 01: Consolidador de Planilhas

| Item | Valor |
|---|---|
| Repositório | `consolidador-planilhas` |
| Pacote Python | `consolidador` |
| Negócio fictício | **Rede Sabor da Serra**: rede de 12 padarias/lojas que manda uma planilha de vendas por loja, todo mês |
| Dificuldade | ⭐⭐ (fácil-médio) |
| Categoria 99Freelas | Análise de Dados · Outra – Web, Mobile & Software |
| Topics GitHub | `python` `pandas` `excel` `automacao` `etl` `openpyxl` `portfolio` |

> Leia antes o `00-GUIA-GERAL.md` (criação do repo, README, CLAUDE.md, portfólio).

---

## 1. O problema do cliente

Todo mês, cada loja manda uma planilha de vendas. Elas **nunca vêm iguais**: uma loja escreve "Produto", outra "Descrição"; uma começa na linha 1, outra tem 3 linhas de cabeçalho com logo; uma usa vírgula como decimal e outra ponto. Alguém do financeiro passa **horas copiando e colando** para montar um relatório único, e erra.

**Pitch:** "Junta dezenas de planilhas diferentes em uma base única e limpa, com resumo e log de erros, em segundos."

---

## 2. Escopo (MVP)

O programa deve:

1. Ler **todas** as planilhas `.xlsx`, `.xls` e `.csv` de uma pasta de entrada (inclusive subpastas, opcional por parâmetro).
2. **Detectar a linha de cabeçalho** automaticamente: a primeira linha que contenha pelo menos 3 nomes de coluna conhecidos.
3. **Padronizar nomes de colunas** usando um arquivo de mapeamento (`config/mapeamento_colunas.yaml`) com sinônimos.
4. **Padronizar tipos:** datas (vários formatos → `datetime`), números (`1.234,56` e `1234.56` → float), textos (trim, espaços duplos).
5. Adicionar colunas de rastreio: `arquivo_origem`, `aba_origem`, `linha_origem`.
6. Extrair a **loja** do nome do arquivo (ex.: `vendas_loja07_2026-10.xlsx` → `Loja 07`) quando não houver coluna de loja.
7. Remover linhas vazias e linhas de **total/subtotal** (ex.: a coluna produto contém "TOTAL").
8. Gerar **um arquivo Excel de saída** com as abas:
   - `Base_Consolidada`: todas as linhas padronizadas, formatada como Tabela do Excel, com filtro e congelamento do cabeçalho.
   - `Resumo_Loja`: faturamento, quantidade e ticket médio por loja.
   - `Resumo_Mes`: faturamento por mês x loja (pivot).
   - `Log`: um registro por arquivo (status OK/ERRO/AVISO, linhas lidas, linhas descartadas, mensagem).
9. Não parar se um arquivo estiver quebrado: registrar no Log e seguir para o próximo.
10. Mostrar no terminal um resumo bonito (com `rich`): arquivos lidos, linhas, tempo total.

### Extras (depois do MVP)
- Opção `--formato csv` para saída também em CSV.
- Opção `--ler-todas-abas` para planilhas com várias abas.
- Interface gráfica simples (escolher pasta → botão "Consolidar") com `tkinter`. Rende um GIF muito bom.
- Empacotar em `.exe` com PyInstaller, para o cliente usar sem Python.

### Fora do escopo
- Banco de dados, web, envio de e-mail.

---

## 3. Dados de entrada (fictícios)

`scripts/gerar_dados.py` deve gerar em `dados/entrada/` **12 lojas x 3 meses = 36 arquivos**, com "bagunça" proposital e variada:

| Variação | Exemplo |
|---|---|
| Nomes de coluna diferentes | `Data` / `Dt. Venda` / `DATA_VENDA` |
| Cabeçalho deslocado | 2–4 linhas de título antes ("RELATÓRIO DE VENDAS – LOJA 03") |
| Formato numérico BR e US | `1.234,56` vs `1234.56` |
| Datas variadas | `05/10/2026`, `2026-10-05`, serial do Excel |
| Linha de TOTAL no fim | `TOTAL GERAL ... 45.320,00` |
| Linhas vazias no meio | — |
| Formatos de arquivo | maioria `.xlsx`, alguns `.csv` com `;` |
| 1 arquivo corrompido | um `.xlsx` que é texto puro, para testar o Log |
| 1 arquivo sem coluna obrigatória | para testar o AVISO/ERRO |

Colunas lógicas (padrão final):

| Coluna padrão | Tipo | Sinônimos aceitos (exemplos) |
|---|---|---|
| `data` | date | Data, Dt. Venda, DATA_VENDA, Dia |
| `loja` | str | Loja, Filial, Unidade |
| `produto` | str | Produto, Descrição, Item, DESC_PRODUTO |
| `categoria` | str | Categoria, Grupo, Seção |
| `quantidade` | float | Qtd, Quantidade, QTDE |
| `preco_unitario` | float | Preço, Vlr Unit, Valor Unitário |
| `valor_total` | float | Total, Valor, Vlr Total |
| `vendedor` | str (opcional) | Vendedor, Atendente, Operador |

Regra: se `valor_total` não existir mas existirem `quantidade` e `preco_unitario`, calcule. Se existirem os três e `valor_total` divergir de `qtd x preço` em mais de R$0,05, registre AVISO no Log, mas mantenha o valor do arquivo.

Use `Faker('pt_BR')` e `random.seed(42)` para os dados serem sempre os mesmos. Produtos de padaria: pão francês, bolo de fubá, café, sonho, coxinha etc.

---

## 4. Uso (CLI)

```powershell
python -m consolidador --entrada dados/entrada --saida dados/saida/consolidado.xlsx
python -m consolidador --entrada "C:\Users\cliente\Vendas" --recursivo --formato csv
```

Parâmetros: `--entrada` (obrigatório), `--saida` (padrão `dados/saida/consolidado_AAAA-MM-DD.xlsx`), `--mapeamento` (padrão `config/mapeamento_colunas.yaml`), `--recursivo`, `--formato {xlsx,csv}`.

Use `typer` ou `argparse`.

---

## 5. Stack

- `pandas`, `openpyxl` (leitura/escrita xlsx), `xlrd` (xls antigos, opcional)
- `pyyaml` (mapeamento), `rich` (saída no terminal), `typer` (CLI)
- `faker` (dados fictícios), `pytest`

---

## 6. Estrutura

```
src/consolidador/
├── __main__.py        # chama main()
├── main.py            # CLI
├── leitor.py          # lê arquivos e detecta cabeçalho
├── padronizador.py    # renomeia colunas e converte tipos
├── validador.py       # regras (colunas obrigatórias, totais)
├── relatorio.py       # monta resumos e escreve o Excel formatado
└── log.py             # registro por arquivo
config/mapeamento_colunas.yaml
```

Separe as **regras de negócio** (padronizar, validar) da **entrada e saída** (ler e escrever arquivos). Isso facilita testar e adaptar para outro cliente.

---

## 7. Critérios de aceite

- [ ] Os 36 arquivos gerados são processados; o corrompido aparece no Log como ERRO sem derrubar o programa.
- [ ] `Base_Consolidada` tem exatamente as colunas padrão + rastreio, sem linhas de TOTAL nem vazias.
- [ ] Soma de `valor_total` na base = soma dos totais de todos os arquivos válidos (o gerador deve salvar um `dados/entrada/_gabarito.json` com o total esperado por arquivo, para o teste conferir).
- [ ] Datas e números em todos os formatos viram tipos corretos.
- [ ] Excel de saída abre sem aviso de reparo, com tabela formatada, R$ nos valores e colunas com largura ajustada.
- [ ] Tempo total para 36 arquivos < 10 s.

## 8. Testes mínimos (`pytest`)
- Detecção de cabeçalho com 0, 2 e 4 linhas de título.
- Conversão de `"1.234,56"`, `"1234.56"`, `"R$ 1.234,56"` → `1234.56`.
- Conversão de datas nos 3 formatos.
- Mapeamento de sinônimos (com maiúsculas, acentos e espaços diferentes).
- Teste de ponta a ponta: gera dados, consolida e confere com o gabarito.

---

## 9. Plano de implementação (etapas para o Claude Code)

1. **Etapa 1:** estrutura do repo, `requirements.txt`, `.gitignore`, `CLAUDE.md`, `gerar_dados.py` completo + gabarito.
2. **Etapa 2:** `leitor.py` (detecção de cabeçalho, CSV/XLSX) + testes.
3. **Etapa 3:** `padronizador.py` + `validador.py` + testes.
4. **Etapa 4:** `relatorio.py` (Excel formatado com 4 abas) + CLI + saída `rich`.
5. **Etapa 5:** teste de ponta a ponta, `exemplos/saida_exemplo.xlsx`, README com GIF.
6. **Extra:** interface tkinter e/ou `.exe`.

---

## 10. Material de portfólio

- **GIF:** abrir a pasta com 36 planilhas diferentes (mostrar 2 bem diferentes) → rodar o comando → abrir o Excel consolidado com resumo.
- **Antes x Depois no README:** "36 arquivos, ~2h de copia e cola → 1 comando, 3 segundos".
- **Descrição para o 99Freelas:**
  > Automação que junta dezenas de planilhas de filiais (com formatos, colunas e cabeçalhos diferentes) em uma base única e padronizada, com resumo por loja e por mês e log de erros. Feito em Python (pandas). Adaptável para qualquer conjunto de planilhas recorrentes: vendas, estoque, despesas, folha.
