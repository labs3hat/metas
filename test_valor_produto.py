"""Testes da leitura do valor por produto (valor_produto.py). Rodar: python -m unittest test_valor_produto"""

import unittest

from valor_produto import RelatorioInvalido, ler_valor_por_produto, nome_do_operador

CAB = ["Rank", "Operador", "Produto", "Valor"]


class Folha:
    def __init__(self, linhas):
        self.linhas = linhas
        self.nrows = len(linhas)
        self.ncols = max(len(l) for l in linhas)

    def cell_value(self, r, c):
        linha = self.linhas[r]
        return linha[c] if c < len(linha) else ""


class TestValorPorProduto(unittest.TestCase):
    def test_le_por_operador_e_produto(self):
        f = Folha([
            ["Venda de Produto por Operador"],
            CAB,
            [1, "ANA  SILVA", "Casquinha Tradicional Misto", 42.03],
            [2, "ANA SILVA", "Sundae Morango", "0,01"],
            [3, "BIA", "Milk Shake 300 ml", "1.234,50"],
            ["", "Total", "", 1276.54],
        ])
        linhas = ler_valor_por_produto(f)
        self.assertEqual(
            [(l.operador, l.produto, l.valor, l.linhas) for l in linhas],
            [("ANA SILVA", "Casquinha Tradicional Misto", 42.03, 1),
             ("ANA SILVA", "Sundae Morango", 0.01, 1),
             ("BIA", "Milk Shake 300 ml", 1234.5, 1)],
        )

    def test_linha_repetida_soma_e_fica_anotada(self):
        f = Folha([CAB, [1, "ANA", "Casquinha", 0.01], [2, "ANA", "Casquinha", 0.01]])
        (linha,) = ler_valor_por_produto(f)
        self.assertEqual((linha.valor, linha.linhas), (0.02, 2))

    def test_valor_zero_entra(self):
        # Cortesia a R$ 0,00 é venda registrada: não some.
        f = Folha([CAB, [1, "ANA", "Casquinha", 0]])
        self.assertEqual(ler_valor_por_produto(f)[0].valor, 0.0)

    def test_sem_coluna_valor_recusa(self):
        # O arquivo do Índice "Quantidade" não pode passar por valor.
        f = Folha([["Rank", "Operador", "Produto", "Quantidade"], [1, "ANA", "Casquinha", 3]])
        with self.assertRaises(RelatorioInvalido):
            ler_valor_por_produto(f)

    def test_coluna_vazia_recusa(self):
        f = Folha([CAB, [1, "ANA", "Casquinha", ""], [2, "BIA", "Sundae", ""]])
        with self.assertRaises(RelatorioInvalido):
            ler_valor_por_produto(f)

    def test_linha_sem_valor_no_meio_recusa(self):
        f = Folha([CAB, [1, "ANA", "Casquinha", 6.0], [2, "BIA", "Sundae", ""]])
        with self.assertRaises(RelatorioInvalido):
            ler_valor_por_produto(f)

    def test_texto_com_ponto_decimal_recusa(self):
        # "12.50" seria lido como 1250: fora do formato brasileiro, aborta.
        f = Folha([CAB, [1, "ANA", "Casquinha", "12.50"]])
        with self.assertRaises(RelatorioInvalido):
            ler_valor_por_produto(f)

    def test_negativo_recusa(self):
        f = Folha([CAB, [1, "ANA", "Casquinha", -1.0]])
        with self.assertRaises(RelatorioInvalido):
            ler_valor_por_produto(f)

    def test_mensagem_de_erro_nao_carrega_valor(self):
        f = Folha([CAB, [1, "ANA", "Casquinha", "98.7"]])
        with self.assertRaises(RelatorioInvalido) as erro:
            ler_valor_por_produto(f)
        self.assertNotIn("98", str(erro.exception))

    def test_nome_do_operador(self):
        self.assertEqual(nome_do_operador("  ANA   SILVA "), "ANA SILVA")
        self.assertEqual(nome_do_operador(""), "Operador")


if __name__ == "__main__":
    unittest.main()
