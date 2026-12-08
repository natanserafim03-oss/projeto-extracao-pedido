# Extração Automatizada de Pedidos

Projeto em Python para automatizar a extração, o tratamento e a
organização de dados de pedidos a partir de relatórios em Excel.

## Problema

Processos manuais de extração e validação de pedidos demandavam muito
tempo operacional e estavam sujeitos a erros de digitação.

## Solução

O script lê o relatório, extrai o número do pedido de cada linha e
gera um Excel consolidado com as informações relevantes e o pedido
final.

Para cada linha, o pedido é buscado nesta ordem:

1. **Coluna CK** — onde o XML joga o pedido (tag `<xPed>`);
2. **Coluna BQ** — Dados Adicionais, onde o pedido às vezes é digitado.

É considerado válido o primeiro número de **10 dígitos** cujos 3
primeiros dígitos são um prefixo SAP válido (`500`, `400`, `410`,
`590` ou `450`). Se não houver número válido e o texto mencionar
`ZVIC`, o pedido final é `ZVIC`. Caso contrário, fica em branco.

## Tecnologias

- Python 3.10+
- Pandas
- OpenPyXL

## Como rodar

### 1. Instalar as dependências

```bash
pip install -r requirements.txt
```

### 2. Executar

Por linha de comando (recomendado):

```bash
python extracao.py --entrada relatorio.xlsx --saida resultado.xlsx
```

Sem `--entrada`, abre uma janela para escolher o arquivo:

```bash
python extracao.py
```

Outras opções:

```bash
python extracao.py --entrada relatorio.xlsx --aba 1
```

| Opção | Descrição | Padrão |
| --- | --- | --- |
| `--entrada` | Caminho do relatório em Excel | Abre a janela de seleção |
| `--saida` | Caminho do Excel gerado | `resultado_extração_de_pedidos.xlsx` na pasta do arquivo de entrada |
| `--aba` | Índice da aba lida (0 = primeira) | `1` (segunda aba) |

## Exemplo

Gere um arquivo de exemplo e rode a extração sobre ele:

```bash
python exemplo/gerar_exemplo.py
python extracao.py --entrada exemplo/pedidos_exemplo.xlsx --saida /tmp/resultado_exemplo.xlsx
```

Entrada (aba `Relatorio`, colunas relevantes):

| INFO_X | INFO_Z | INFO_V | CK | BQ |
| --- | --- | --- | --- | --- |
| Cliente A | NF 1001 | SP | Pedido SAP 5001234567 xml `<xPed>5001234567</xPed>` | |
| Cliente B | NF 1002 | RJ | sem pedido no xml | Dados adicionais pedido 4009876543 |
| Cliente C | NF 1003 | MG | ZVIC - pedido especial | |
| Cliente D | NF 1004 | BA | pedido 12345 curto | 9991234567 prefixo invalido |
| Cliente E | NF 1005 | PR | 5001112222 e 4103334444 | |

Saída (`resultado_exemplo.xlsx`):

| INFO_X | INFO_Z | INFO_V | PEDIDO_FINAL |
| --- | --- | --- | --- |
| Cliente A | NF 1001 | SP | 5001234567 |
| Cliente B | NF 1002 | RJ | 4009876543 |
| Cliente C | NF 1003 | MG | ZVIC |
| Cliente D | NF 1004 | BA | |
| Cliente E | NF 1005 | PR | 5001112222 |

## Testes

Os testes usam apenas a biblioteca padrão (`unittest`):

```bash
python -m unittest -v
```

Eles cobrem a extração do pedido (prefixos válidos e inválidos,
número curto ou longo, ZVIC, valores vazios e não-texto), a conversão
de letra de coluna em índice e o processamento completo de um
relatório mínimo.

## Configuração

As colunas lidas e os prefixos válidos ficam no topo de
`extracao.py` e podem ser ajustados sem mexer na lógica:

```python
COL_X = "X"       # Informação 1
COL_Z = "Z"       # Informação 2
COL_V = "V"       # Informação 3
COL_XPED = "CK"   # Onde o XML joga o pedido (Tag <xPed>)
COL_DADOS = "BQ"  # Dados Adicionais
PREFIXOS_VALIDOS = {"500", "400", "410", "590", "450"}
```

## Estrutura do Projeto

```text
.
├── extracao.py                  # Script principal (CLI + seleção por janela)
├── test_extracao.py             # Testes (unittest, biblioteca padrão)
├── requirements.txt             # Dependências (pandas, openpyxl)
├── environment.yml              # Ambiente Conda usado pelo workflow de CI
├── exemplo/
│   └── gerar_exemplo.py         # Gera exemplo/pedidos_exemplo.xlsx
├── .github/workflows/
│   └── python-package-conda.yml # CI: lint (flake8) e testes (pytest)
└── README.md
```

## Resultado

- Redução de tempo operacional
- Menor risco de erro manual
- Padronização dos dados
