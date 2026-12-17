# Automação de Horas Extras

Lê os cartões de ponto em PDF (Secullum "Cartão Ponto"), calcula o valor das horas extras de cada
funcionário e lança o resultado na planilha de folha de pagamento (Excel).

- Aceita PDF de **um funcionário** ou **vários funcionários** no mesmo arquivo.
- A planilha original **nunca é alterada**: o resultado é salvo numa cópia na pasta `saida/`.
- Na planilha de folha, só a coluna **HORAS EXTRAS** é modificada (mais a aba `<MÊS> EXTRAS`, que guarda o cálculo).

## Requisitos

- Windows
- Python 3.12 ou superior (marque *Add Python to PATH* na instalação)
- Excel, para abrir o resultado

## Instalação

```powershell
git clone https://github.com/patrick-ddeus/automacao-folha.git
cd automacao-folha
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
```

Arquivos com dados reais **não ficam no git** (veja `.gitignore`). Depois de clonar, crie:

| Arquivo / pasta | Para quê |
|---|---|
| `salarios.xlsx` | Salário base de cada funcionário (formato abaixo) |
| `entrada/` | Opcional: onde deixar os PDFs e a planilha ao usar o modo linha de comando |

### `salarios.xlsx`

Uma planilha com cabeçalho na linha 1 e estas colunas (a 1ª aba é a usada):

| NOME (como no ponto) | SALÁRIO BASE | VALE A PARTIR DE | OBSERVAÇÃO (opcional) |
|---|---|---|---|
| ALAN SALES GOMES JUNIOR | 3698.20 | 10/2026 | |

- **Nome**: igual ao que aparece no cartão ponto.
- **Vale a partir de**: `MM/AAAA` ou uma data. Quando o salário mudar, **acrescente uma linha nova**
  em vez de editar a antiga: o programa usa a linha mais recente até o mês do ponto.
- O valor da hora é `salário base ÷ 220`.

## Como usar

### Pela janela (recomendado)

1. Dê dois cliques em **`Abrir Folha.bat`** (ou rode `.venv\Scripts\pythonw.exe app.py`).
2. Arraste para a caixa os PDFs de ponto **e** a planilha da folha. Pode arrastar uma pasta inteira.
3. Clique em **Processar**.
4. Clique em **Abrir pasta com o resultado** e confira o arquivo em `saida/`.

No log, cada funcionário aparece como:

- `[OK]`: horas extras lançadas (ou "sem horas extras no ponto").
- `[PULOU]`: **não foi lançado**; a mensagem diz o motivo (sem salário em `salarios.xlsx`, nome não
  encontrado na aba, etc.). Corrija e processe de novo, sempre com a planilha **original**.
- `[ERRO]`: o PDF não pôde ser lido.

Feche o arquivo de resultado no Excel antes de processar de novo (senão não é possível salvar).

### Pela linha de comando

Coloque os PDFs e **uma** planilha `.xlsx` em `entrada/` e rode:

```powershell
.venv\Scripts\python main.py
```

## Como o cálculo funciona

| Coluna no ponto | Quando | Pago como |
|---|---|---|
| `EX70%` | hora extra em dia de semana | valor da hora × **1,8** (a empresa paga 80%) |
| `EX100%` | sábado, domingo e feriado | valor da hora × **2,0** |

Os multiplicadores estão em `MULT`, no início de `main.py`.

## O que a planilha de folha precisa ter

- Uma aba por mês: `NOVEMBRO` (empresa C&L) e `NOVEMBRO UPSEA` (empresa UP SEA). Se a aba UPSEA estiver
  com o nome digitado errado, vale a aba UPSEA logo depois da aba do mês.
- Cabeçalho na linha 1 com as colunas **FUNCIONARIO** e **HORAS EXTRAS**.
- A aba `<MÊS> EXTRAS` é criada automaticamente, com a formatação das abas dos outros meses, se não existir.
  Cada funcionário ganha um bloco com o cálculo e a célula HORAS EXTRAS passa a apontar para o total dele.
  Se a célula já tinha um valor, ele é mantido e o novo é somado.
- O funcionário é achado pelo nome. São aceitos nomes truncados, sem "de/da/dos" e sem nomes do meio
  (com 3 nomes ou mais). **Erros de digitação não são aceitos**, para nunca lançar na pessoa errada.

## Testes

Os testes usam arquivos reais (cartões e planilha) na pasta `testes/`, que não vai para o git.
Sem ela, os testes são ignorados. Para rodar:

```powershell
.venv\Scripts\pip install pytest
.venv\Scripts\python -m pytest -q
```

Arquivos esperados em `testes/`: `ALAN SALES GOMES JUNIOR.pdf` (cartão de outubro de 2026),
`FOLHA DE PAGAMENTO - OUTUBRO CLEO.xlsx` e `varios.pdf` (cartão com 54 funcionários).

## Estrutura

| Arquivo | Conteúdo |
|---|---|
| `main.py` | Leitura do PDF, cálculo e escrita na planilha |
| `app.py` | Janela (arrastar e soltar) |
| `test_main.py` | Testes |
| `Abrir Folha.bat` | Atalho para abrir a janela |

## Limitações conhecidas

- Ao salvar, a biblioteca `openpyxl` descarta as caixas de texto "SUGESTÃO" de algumas abas
  (JANEIRO, JANEIRO UPSEA, FEVEREIRO UPSEA, MARÇO UPSEA e ABRIL UPSEA). Por isso, **use o resultado
  para conferir** antes de substituir a planilha oficial.
- O Excel avisa sobre "referências circulares" ao abrir: são somas de meses antigos que já existem na
  planilha original (`MARÇO EXTRAS!E400`, `ABRIL EXTRAS!E295`, `JUNHO EXTRAS!E373`).
- O ponto não separa adicional noturno, então ele não é calculado.
