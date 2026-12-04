"""
Valor por produto — leitura do relatório "Venda de Produto por Operador" do
BIP360 com o Índice "Valor" (só a lógica: sem navegador, sem rede, sem banco).

Para quê (André, 04/12/2026): achar o que foi registrado a preço simbólico
(R$ 0,01 e R$ 0,02 — voucher e campanha de marketing). O robô de vendas já
baixa este arquivo todo dia para a receita por operador (scraper.py,
coletar_operadores); aqui as mesmas linhas são lidas por operador + produto.
O banco junta com a quantidade (vendas_produto_diarias) e faz a conta.

Regras de leitura (falhar fechado — número plausível e errado é o pior caso):
  - o cabeçalho tem de ter Operador, Produto e Valor;
  - valor em branco em todas as linhas aborta (export sem Pesquisar);
  - valor que não é número nem texto no formato brasileiro (1.234,56) aborta;
  - valor negativo aborta;
  - o mesmo operador e produto em mais de uma linha SOMA e fica anotado em
    `linhas` (o banco marca "conferir"), em vez de uma linha apagar a outra.

O repositório é público: nenhuma mensagem daqui carrega valor de venda.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

_BR = re.compile(r"^\d{1,3}(\.\d{3})*(,\d+)?$|^\d+(,\d+)?$")


class RelatorioInvalido(Exception):
    """O arquivo não é o relatório esperado ou veio corrompido."""


@dataclass(frozen=True)
class ValorDoProduto:
    operador: str
    produto: str
    valor: float
    linhas: int

    def para_o_banco(self) -> dict:
        return {"operador": self.operador, "produto": self.produto,
                "valor": self.valor, "linhas": self.linhas}


def _sem_acento(texto: object) -> str:
    t = unicodedata.normalize("NFD", str(texto or "").lower())
    return "".join(c for c in t if unicodedata.category(c) != "Mn").strip()


def nome_do_operador(bruto: object) -> str:
    """Igual ao normalize_operator_name do scraper.py: o banco casa o operador
    desta leitura com o da quantidade pelo nome."""
    return re.sub(r"\s+", " ", str(bruto or "").strip()) or "Operador"


def _valor(celula: object, linha: int) -> float:
    if isinstance(celula, bool):
        raise RelatorioInvalido(f"linha {linha}: valor não numérico.")
    if isinstance(celula, (int, float)):
        numero = float(celula)
    else:
        texto = re.sub(r"[^0-9,.\-]", "", str(celula))
        if not _BR.match(texto):
            raise RelatorioInvalido(f"linha {linha}: valor fora do formato esperado.")
        numero = float(texto.replace(".", "").replace(",", "."))
    if numero != numero or numero < 0:
        raise RelatorioInvalido(f"linha {linha}: valor negativo ou inválido.")
    return numero


def ler_valor_por_produto(ws) -> list[ValorDoProduto]:
    """Linhas do relatório (Índice Valor) somadas por operador + produto.
    `ws`: folha com .nrows, .ncols e .cell_value(r, c)."""
    cab = c_op = c_prod = c_valor = None
    for r in range(min(20, ws.nrows)):
        vals = [_sem_acento(ws.cell_value(r, c)) for c in range(ws.ncols)]
        if "operador" in vals and "produto" in vals and "valor" in vals:
            cab, c_op, c_prod, c_valor = r, vals.index("operador"), vals.index("produto"), vals.index("valor")
            break
    if cab is None:
        raise RelatorioInvalido("cabeçalho Operador/Produto/Valor não encontrado "
                                "(o Índice exportado é mesmo o Valor?).")

    soma: dict[tuple[str, str], float] = {}
    vezes: dict[tuple[str, str], int] = {}
    vazias = 0
    for r in range(cab + 1, ws.nrows):
        bruto_op = str(ws.cell_value(r, c_op)).strip()
        produto = str(ws.cell_value(r, c_prod)).strip()
        if re.match(r"^tota(l|is)\b", _sem_acento(bruto_op)):
            continue
        if not produto or _sem_acento(produto) in ("produto", "total", "totais"):
            continue
        celula = ws.cell_value(r, c_valor)
        if celula in ("", None):
            vazias += 1
            continue
        chave = (nome_do_operador(bruto_op), produto)
        soma[chave] = soma.get(chave, 0.0) + _valor(celula, r + 1)
        vezes[chave] = vezes.get(chave, 0) + 1

    if vazias and not soma:
        raise RelatorioInvalido(f"coluna de valor vazia em {vazias} linha(s) — "
                                "export sem Pesquisar depois de trocar o Índice?")
    if vazias:
        raise RelatorioInvalido(f"{vazias} linha(s) de produto sem valor.")
    return [ValorDoProduto(op, prod, round(v, 2), vezes[(op, prod)])
            for (op, prod), v in sorted(soma.items())]
