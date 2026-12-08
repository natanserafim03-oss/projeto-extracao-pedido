"""Gera um arquivo de exemplo para testar a extração de pedidos.

Cria ``exemplo/pedidos_exemplo.xlsx`` (ou o caminho passado em
``--saida``) com duas abas:

- ``Capa`` (aba 0): apenas uma capa, para simular o relatório real,
  cujos dados ficam na segunda aba.
- ``Relatorio`` (aba 1): os dados lidos por ``extracao.py``, com as
  colunas identificadas por letra (A..CK). As colunas relevantes são
  X, Z, V, CK (pedido do XML) e BQ (Dados Adicionais).

Casos cobertos:

1. Pedido válido de 10 dígitos na coluna CK.
2. Pedido válido só na coluna BQ (CK vazia).
3. Caso ZVIC (sem número válido).
4. Sem pedido válido (número curto e prefixo inválido).
5. Dois números válidos na CK: vale o primeiro.

Uso::

    python exemplo/gerar_exemplo.py
    python extracao.py --entrada exemplo/pedidos_exemplo.xlsx
"""

import argparse
import os

import pandas as pd

# Letras das colunas de A até CK (89 colunas).
LETRAS = []
for primeira in [""] + [chr(c) for c in range(ord("A"), ord("Z") + 1)]:
    for segunda in [chr(c) for c in range(ord("A"), ord("Z") + 1)]:
        LETRAS.append(primeira + segunda)
        if len(LETRAS) == 89:  # até CK
            break
    if len(LETRAS) == 89:
        break


def linha(info_x="", info_z="", info_v="", ck="", bq=""):
    """Monta uma linha do relatório com as colunas relevantes preenchidas."""
    valores = {letra: "" for letra in LETRAS}
    valores["X"] = info_x
    valores["Z"] = info_z
    valores["V"] = info_v
    valores["CK"] = ck
    valores["BQ"] = bq
    return valores


def gerar(caminho_saida):
    """Gera o arquivo de exemplo e retorna seu caminho."""
    linhas = [
        linha(
            "Cliente A",
            "NF 1001",
            "SP",
            "Pedido SAP 5001234567 xml <xPed>5001234567</xPed>",
        ),
        linha(
            "Cliente B",
            "NF 1002",
            "RJ",
            "sem pedido no xml",
            "Dados adicionais pedido 4009876543",
        ),
        linha("Cliente C", "NF 1003", "MG", "ZVIC - pedido especial"),
        linha(
            "Cliente D",
            "NF 1004",
            "BA",
            "pedido 12345 curto",
            "9991234567 prefixo invalido",
        ),
        linha(
            "Cliente E",
            "NF 1005",
            "PR",
            "5001112222 e 4103334444",
        ),
    ]
    df = pd.DataFrame(linhas, columns=LETRAS)
    capa = pd.DataFrame({"Relatorio": ["Exemplo de relatorio de pedidos"]})

    os.makedirs(os.path.dirname(os.path.abspath(caminho_saida)), exist_ok=True)
    with pd.ExcelWriter(caminho_saida) as writer:
        capa.to_excel(writer, sheet_name="Capa", index=False)
        df.to_excel(writer, sheet_name="Relatorio", index=False)

    print(f"Arquivo de exemplo gerado em: {caminho_saida}")
    return caminho_saida


def main():
    parser = argparse.ArgumentParser(
        description="Gera um arquivo de exemplo para testar a extracao."
    )
    parser.add_argument(
        "--saida",
        default=os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "pedidos_exemplo.xlsx"
        ),
        help="Caminho do arquivo de exemplo gerado.",
    )
    args = parser.parse_args()
    gerar(args.saida)


if __name__ == "__main__":
    main()
