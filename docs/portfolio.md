# Material de portfólio

Roteiro para produzir o GIF, os prints e os textos do 99Freelas. Tudo fica em `docs/img/`, e o mesmo material serve para o README e para o portfólio.

## 1. GIF de demonstração (10 a 20 s) com o ScreenToGif

**Preparação**
1. Rode `python scripts/gerar_dados.py` para garantir `dados/entrada/` limpa e apague `dados/saida/`.
2. Feche o Excel e outros programas; use tema claro e zoom de fonte confortável (Excel a 110%).
3. Abra o terminal (PowerShell) na raiz do projeto, com a venv ativa (`.venv\Scripts\activate`), e deixe a tela limpa (`cls`).
4. Janela de gravação sugerida: **1280 x 720**, 15 fps. Terminal com fonte grande (14 a 16 pt) para o texto ficar legível no GIF.

**Roteiro (cenas)**
1. **Antes (3 a 5 s):** abra o Explorador de Arquivos em `dados/entrada` mostrando os 36 arquivos. Abra duas planilhas bem diferentes, lado a lado ou em sequência:
   - `vendas_loja02_2026-08.xlsx` (título de 4 linhas, colunas "Descrição/Vlr Unit...", números no formato americano, datas em texto ISO);
   - `vendas_loja04_2026-08.csv` (CSV, título de 3 linhas, decimais com vírgula, datas dd/mm/aaaa, sem coluna de loja).
2. **Comando (4 a 6 s):** no terminal, digite (ou cole) exatamente:
   ```powershell
   python -m consolidador --entrada dados/entrada --saida dados/saida/consolidado.xlsx
   ```
   Deixe a tabela e o painel "Resumo" aparecerem (mostra 32 OK, 2 AVISO, 2 ERRO e o tempo).
3. **Depois (5 a 8 s):** abra `dados/saida/consolidado.xlsx` e mostre, nesta ordem:
   - `Base_Consolidada` (colunas padronizadas, filtros, R$);
   - `Resumo_Loja` (12 lojas e total);
   - `Log` (as linhas coloridas de AVISO e ERRO, provando que o arquivo corrompido não parou nada).
   Não precisa mostrar `Resumo_Mes` no GIF, fica para um print.

**Salvar e ativar**
- No ScreenToGif, use o Editor para cortar pausas e exporte em **GIF, até 3 MB** (reduza a janela ou os fps se passar). Salve como `docs/img/demo.gif`.
- No `README.md`, descomente a linha `<!-- ![Demonstração](docs/img/demo.gif) -->` (remova `<!--` e `-->`). A imagem `docs/img/terminal.svg` pode continuar abaixo dela.

## 2. Prints (3) e capa

Salve em `docs/img/`:
- `excel_base.png`: aba `Base_Consolidada` aberta (tabela formatada com os filtros). Descomente a linha correspondente no README.
- `excel_resumo.png`: aba `Resumo_Loja` ou `Resumo_Mes` com o total. Descomente a linha correspondente no README.
- `excel_log.png` (detalhe): aba `Log` com OK, AVISO e ERRO coloridos.
- `capa.png` (**1200 x 800**): print do resultado (ex.: `Resumo_Loja`) com um título grande feito no Canva, como "36 planilhas em 1 clique".

Também vale um print "antes" mostrando duas das planilhas bagunçadas lado a lado (`vendas_loja02_2026-08.xlsx` e `vendas_loja04_2026-08.csv`).

## 3. Descrição para o 99Freelas

> Automação que junta dezenas de planilhas de filiais (com formatos, colunas e cabeçalhos diferentes) em uma base única e padronizada, com resumo por loja e por mês e log de erros. Feito em Python (pandas). Adaptável para qualquer conjunto de planilhas recorrentes: vendas, estoque, despesas, folha.
>
> Nesta demonstração, 36 planilhas de 12 lojas, cada uma de um jeito, viram um único Excel em cerca de 1 segundo. Um arquivo corrompido não interrompe o processo: ele aparece no log e o resto segue normalmente.

**Antes x Depois**
- Antes: 36 planilhas diferentes, ~2h de copia e cola, erros de digitação passando despercebidos.
- Depois: 1 comando, ~1 segundo, e um log que aponta o arquivo e a linha com problema.

## 4. Repositório (já configurado)

- Repositório: https://github.com/PEDRO-DEL-COL/consolidador-planilhas (público, licença MIT).
- Descrição e topics já foram configurados no GitHub; não é preciso refazer. Se mudar algo, mantenha a descrição alinhada com a frase do README.
