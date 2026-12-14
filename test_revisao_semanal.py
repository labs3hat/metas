"""Testes da revisão semanal sem BIP360: o scraper é trocado por um falso."""

import sys
import types
import unittest
from datetime import datetime

# scraper.py lê credenciais e abre a planilha no import; aqui só interessa o
# que revisao_semanal.py usa dele.
falso = types.ModuleType("scraper")
falso.br_now = lambda: datetime(2026, 12, 14, 4, 40)
falso.LOJAS = []
falso.loja_aberta_em = lambda loja, dia: True
falso.print_page_snapshot = None
sys.modules["scraper"] = falso

import revisao_semanal as r  # noqa: E402

LOJA = {"key": "mga1", "bip_name": "MGA 1"}


class ClienteFalso:
    def __init__(self, resposta):
        self.resposta = resposta
        self.enviados = []

    def revisar_vendas(self, loja, dia, operadores, linhas):
        self.enviados.append((loja, dia, operadores, linhas))
        return self.resposta


def baixar(arquivo):
    def _baixar(page, loja, pasta, ini, fim, suffix=""):
        return arquivo
    return _baixar


class RevisaoSemanal(unittest.TestCase):
    def setUp(self):
        def ler(arquivo, linhas=None):
            if linhas is not None:
                linhas.append({"operador": "ANA", "produto": "Shake", "quantidade": 2})
            return {}, {"ANA": {"shake": 2}}
        falso.parse_xls_by_operator = ler

    def test_sete_dias_anteriores_do_mais_antigo(self):
        self.assertEqual(r.dias_a_revisar(),
                         ["07/12/2026", "08/12/2026", "09/12/2026", "10/12/2026",
                          "11/12/2026", "12/12/2026", "13/12/2026"])

    def test_periodo_escolhido(self):
        self.assertEqual(r.dias_a_revisar("04/12/2026", "06/12/2026"),
                         ["04/12/2026", "05/12/2026", "06/12/2026"])
        self.assertEqual(r.dias_a_revisar("04/12/2026"), ["04/12/2026"])

    def test_periodo_invalido_e_erro(self):
        for de, ate in (("06/12/2026", "04/12/2026"), ("14/12/2026", ""),
                        ("2026-12-04", ""), ("", "06/12/2026"),
                        ("01/09/2026", "13/12/2026")):
            with self.assertRaises(ValueError, msg=f"{de}..{ate}"):
                r.dias_a_revisar(de, ate)

    def test_sem_arquivo_nao_envia_nada(self):
        falso.download_xls_daterange = baixar(None)
        cliente, placar = ClienteFalso({"situacao": "revisado"}), r.Placar()
        r.revisar_dia(None, LOJA, "13/12/2026", "/tmp", cliente, placar)
        self.assertEqual(cliente.enviados, [])
        self.assertEqual(placar.sem_arquivo, ["mga1 13/12/2026"])
        self.assertEqual(placar.revisados, 0)

    def test_conta_diferencas(self):
        falso.download_xls_daterange = baixar(__file__)
        cliente = ClienteFalso({"situacao": "revisado", "diferencas": 2, "ja_tinha": True})
        placar = r.Placar()
        r.revisar_dia(None, LOJA, "13/12/2026", "/tmp", cliente, placar)
        self.assertEqual(len(cliente.enviados), 1)
        self.assertEqual(cliente.enviados[0][3],
                         [{"operador": "ANA", "produto": "Shake", "quantidade": 2}])
        self.assertEqual((placar.revisados, placar.com_diferenca, placar.itens_mudados), (1, 1, 2))

    def test_mes_fechado_nao_conta_como_revisado(self):
        falso.download_xls_daterange = baixar(__file__)
        placar = r.Placar()
        r.revisar_dia(None, LOJA, "30/11/2026", "/tmp",
                      ClienteFalso({"situacao": "mes_fechado"}), placar)
        self.assertEqual((placar.revisados, placar.mes_fechado), (0, 1))

    def test_banco_que_nao_grava_e_falha(self):
        falso.download_xls_daterange = baixar(__file__)
        with self.assertRaises(RuntimeError):
            r.revisar_dia(None, LOJA, "13/12/2026", "/tmp", ClienteFalso(None), r.Placar())


if __name__ == "__main__":
    unittest.main()
