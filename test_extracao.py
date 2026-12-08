"""Testes da extração de pedidos (biblioteca padrão, sem pytest).

Rode com::

    python -m unittest -v
    # ou
    pytest
"""

import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd  # noqa: E402

from extracao import col_letra_para_idx, extrair_pedido, processar  # noqa: E402


class TestExtrairPedido(unittest.TestCase):
    def test_pedido_valido_prefixo_500(self):
        self.assertEqual(
            extrair_pedido("Pedido SAP 5001234567 xml <xPed>5001234567</xPed>"),
            "5001234567",
        )

    def test_pedido_valido_outros_prefixos(self):
        self.assertEqual(extrair_pedido("pedido 4009876543"), "4009876543")
        self.assertEqual(extrair_pedido("pedido 4103334444"), "4103334444")
        self.assertEqual(extrair_pedido("pedido 5900000001"), "5900000001")
        self.assertEqual(extrair_pedido("pedido 4509999999"), "4509999999")

    def test_prefixo_invalido(self):
        self.assertEqual(extrair_pedido("9991234567 prefixo invalido"), "")

    def test_numero_curto_ou_longo(self):
        self.assertEqual(extrair_pedido("pedido 12345 curto"), "")
        self.assertEqual(extrair_pedido("pedido 50012345678 com 11 digitos"), "")

    def test_primeiro_valido_vence(self):
        self.assertEqual(extrair_pedido("5001112222 e 4103334444"), "5001112222")

    def test_zvic(self):
        self.assertEqual(extrair_pedido("ZVIC - pedido especial"), "ZVIC")
        self.assertEqual(extrair_pedido("zvic em minusculo"), "ZVIC")

    def test_numero_valido_tem_prioridade_sobre_zvic(self):
        self.assertEqual(extrair_pedido("5001234567 ZVIC"), "5001234567")

    def test_vazio_e_nan(self):
        self.assertEqual(extrair_pedido(""), "")
        self.assertEqual(extrair_pedido("   "), "")
        self.assertEqual(extrair_pedido("nan"), "")
        self.assertEqual(extrair_pedido("NaN"), "")

    def test_nao_string(self):
        self.assertEqual(extrair_pedido(None), "")
        self.assertEqual(extrair_pedido(5001234567), "")


class TestColLetraParaIdx(unittest.TestCase):
    def test_letras(self):
        self.assertEqual(col_letra_para_idx("A"), 0)
        self.assertEqual(col_letra_para_idx("X"), 23)
        self.assertEqual(col_letra_para_idx("Z"), 25)
        self.assertEqual(col_letra_para_idx("AA"), 26)
        self.assertEqual(col_letra_para_idx("BQ"), 68)
        self.assertEqual(col_letra_para_idx("CK"), 88)


class TestProcessar(unittest.TestCase):
    def test_processar_arquivo_de_exemplo(self):
        """Processa um relatório mínimo e confere o Excel gerado."""
        # O relatório real é largo: as colunas vão de A até CK.
        letras = []
        for primeira in [""] + [chr(c) for c in range(ord("A"), ord("Z") + 1)]:
            for segunda in [chr(c) for c in range(ord("A"), ord("Z") + 1)]:
                letras.append(primeira + segunda)
                if len(letras) == 89:  # até CK
                    break
            if len(letras) == 89:
                break

        def linha(info_x, info_z, info_v, ck, bq):
            valores = {letra: "" for letra in letras}
            valores.update({"X": info_x, "Z": info_z, "V": info_v, "CK": ck, "BQ": bq})
            return valores

        with tempfile.TemporaryDirectory() as tmp:
            entrada = os.path.join(tmp, "relatorio.xlsx")
            saida = os.path.join(tmp, "resultado.xlsx")
            capa = pd.DataFrame({"Relatorio": ["capa"]})
            dados = pd.DataFrame(
                [
                    linha("Cliente A", "NF 1", "SP", "5001234567", ""),
                    linha("Cliente B", "NF 2", "RJ", "sem pedido", "4009876543"),
                    linha("Cliente C", "NF 3", "MG", "ZVIC", ""),
                ],
                columns=letras,
            )
            with pd.ExcelWriter(entrada) as writer:
                capa.to_excel(writer, sheet_name="Capa", index=False)
                dados.to_excel(writer, sheet_name="Relatorio", index=False)

            resultado = processar(caminho_entrada=entrada, caminho_saida=saida)

            self.assertEqual(resultado, saida)
            df = pd.read_excel(saida, dtype=str)
            self.assertEqual(list(df.columns), ["INFO_X", "INFO_Z", "INFO_V", "PEDIDO_FINAL"])
            self.assertEqual(list(df["PEDIDO_FINAL"]), ["5001234567", "4009876543", "ZVIC"])
            self.assertEqual(list(df["INFO_X"]), ["Cliente A", "Cliente B", "Cliente C"])


if __name__ == "__main__":
    unittest.main()
