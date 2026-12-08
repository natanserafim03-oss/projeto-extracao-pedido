"""Extração automatizada de pedidos a partir de relatórios em Excel.

Lê um relatório (segunda aba, por padrão), extrai o número do pedido de
cada linha a partir das colunas CK (tag ``<xPed>`` do XML) e BQ
(Dados Adicionais) e gera um Excel consolidado com as informações
relevantes e o pedido final.

Uso por linha de comando::

    python extracao.py --entrada relatorio.xlsx --saida resultado.xlsx

Sem ``--entrada``, abre uma janela para escolher o arquivo (Tkinter),
como na versão original do projeto.

As colunas e os prefixos válidos são configuráveis nas constantes
abaixo, no topo deste arquivo.
"""

import argparse
import logging
import os
import re
import sys

import pandas as pd

# --- CONFIGURAÇÃO DAS COLUNAS ---
COL_X = "X"       # Informação 1
COL_Z = "Z"       # Informação 2
COL_V = "V"       # Informação 3
COL_XPED = "CK"   # Onde o XML joga o pedido (Tag <xPed>)
COL_DADOS = "BQ"  # Dados Adicionais (onde o pedido às vezes é digitado)

# Prefixos SAP válidos para o pedido (3 primeiros dígitos).
PREFIXOS_VALIDOS = {"500", "400", "410", "590", "450"}

# Nome padrão do arquivo de saída, salvo na mesma pasta do arquivo de entrada.
NOME_SAIDA_PADRAO = "resultado_extração_de_pedidos.xlsx"

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
logger = logging.getLogger(__name__)


def extrair_pedido(txt: str) -> str:
    """Extrai o número do pedido de um texto.

    Retorna o primeiro número de 10 dígitos cujo prefixo (3 primeiros
    dígitos) está em ``PREFIXOS_VALIDOS``. Se não houver nenhum, retorna
    ``"ZVIC"`` quando o texto menciona ZVIC e ``""`` nos demais casos.
    """
    if not isinstance(txt, str) or not txt.strip() or txt.lower() == "nan":
        return ""
    # Encontra apenas números.
    partes = re.findall(r"\d+", txt)
    # Filtra por 10 dígitos e prefixos SAP.
    validos = [p for p in partes if len(p) == 10 and p[:3] in PREFIXOS_VALIDOS]
    if validos:
        return validos[0]
    if "ZVIC" in txt.upper():
        return "ZVIC"
    return ""


def col_letra_para_idx(letra: str) -> int:
    """Converte a letra de uma coluna do Excel (ex.: ``"CK"``) em índice (0-based)."""
    letra = letra.upper()
    idx = 0
    for c in letra:
        idx = idx * 26 + (ord(c) - ord("A") + 1)
    return idx - 1


def escolher_arquivo() -> str:
    """Abre uma janela para o usuário escolher o relatório (Tkinter)."""
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    return filedialog.askopenfilename(
        title="Selecione o relatório",
        filetypes=[("Excel files", "*.csv *.xlsx *.xls *.meso")],
    )


def processar(caminho_entrada=None, caminho_saida=None, aba=1):
    """Processa o relatório e gera o Excel consolidado.

    Args:
        caminho_entrada: caminho do relatório. Sem ele, abre a janela
            de seleção de arquivo.
        caminho_saida: caminho do arquivo gerado. Sem ele, usa
            ``NOME_SAIDA_PADRAO`` na pasta do arquivo de entrada.
        aba: índice (0-based) da aba lida no relatório. Padrão: 1.

    Returns:
        O caminho do arquivo gerado, ou ``None`` se nada foi processado.
    """
    if not caminho_entrada:
        print("Selecione o arquivo Excel...")
        caminho_entrada = escolher_arquivo()

    if not caminho_entrada:
        logger.info("Nenhum arquivo selecionado. Nada foi feito.")
        return None

    try:
        # Lê a aba indicada (padrão: a segunda, índice 1).
        df = pd.read_excel(caminho_entrada, sheet_name=aba, dtype=str)

        idx_x = col_letra_para_idx(COL_X)
        idx_z = col_letra_para_idx(COL_Z)
        idx_v = col_letra_para_idx(COL_V)
        idx_xped = col_letra_para_idx(COL_XPED)
        idx_dados = col_letra_para_idx(COL_DADOS)

        dados_finais = []

        for _, linha in df.iterrows():
            # Tenta pegar da coluna CK (xPed do XML) primeiro.
            pedido = extrair_pedido(str(linha.iloc[idx_xped]))

            # Se não achou na CK, tenta na BQ (Dados Adicionais).
            if not pedido:
                pedido = extrair_pedido(str(linha.iloc[idx_dados]))

            dados_finais.append(
                {
                    "INFO_X": linha.iloc[idx_x],
                    "INFO_Z": linha.iloc[idx_z],
                    "INFO_V": linha.iloc[idx_v],
                    "PEDIDO_FINAL": pedido,
                }
            )

        df_final = pd.DataFrame(dados_finais)

        if not caminho_saida:
            caminho_saida = os.path.join(
                os.path.dirname(os.path.abspath(caminho_entrada)),
                NOME_SAIDA_PADRAO,
            )

        df_final.to_excel(caminho_saida, index=False)

        logger.info("SUCESSO!")
        logger.info("Colunas: %s, %s, %s + Pedido", COL_X, COL_Z, COL_V)
        logger.info("Salvo em: %s", caminho_saida)
        return caminho_saida

    except Exception as e:  # noqa: BLE001 - erro exibido ao usuário final
        logger.error("Erro: %s", e)
        return None


def main(argv=None):
    """Ponto de entrada da linha de comando."""
    parser = argparse.ArgumentParser(
        description="Extrai números de pedidos de um relatório em Excel."
    )
    parser.add_argument(
        "--entrada",
        help="Caminho do relatório em Excel. Sem ele, abre a janela "
        "de seleção de arquivo.",
    )
    parser.add_argument(
        "--saida",
        help="Caminho do Excel gerado. Padrão: "
        f"{NOME_SAIDA_PADRAO} na pasta do arquivo de entrada.",
    )
    parser.add_argument(
        "--aba",
        type=int,
        default=1,
        help="Índice da aba lida no relatório (0 = primeira). Padrão: 1.",
    )
    args = parser.parse_args(argv)

    resultado = processar(
        caminho_entrada=args.entrada, caminho_saida=args.saida, aba=args.aba
    )
    return 0 if resultado else 1


if __name__ == "__main__":
    sys.exit(main())
