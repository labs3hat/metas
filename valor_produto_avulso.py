"""
Valor por produto de dias ESCOLHIDOS (André, 04/12/2026) — recoleta avulsa.

O dia a dia vai pelo robô de vendas (scraper.py, que manda o valor por produto
junto com a receita por operador, dos últimos 7 dias). Este script serve para
o que fica fora disso: um dia antigo (medir campanha passada), ou regravar um
dia. Grava no banco do Metas pela mesma porta (banco_coleta.enviar_valor_produto);
regravar substitui o dia, nunca duplica.

Reaproveita do scraper.py o login, a troca de loja e a exportação do Índice
"Valor" — nenhuma função de lá muda.

  python valor_produto_avulso.py --de 04/12/2026 --ate 04/12/2026 --lojas mga10
  --lojas vazio = todas as que estavam abertas no dia.

Falha: cada loja + dia tem 2 tentativas, a segunda com sessão nova. O que
falhar nas duas aparece no resumo e o processo termina com código 1. O
repositório é público: o log não mostra valor de venda nem a tela do BIP.
"""

from __future__ import annotations

import argparse
import logging
import tempfile
import time
from datetime import datetime, timedelta

from playwright.sync_api import sync_playwright

import scraper as s
from banco_coleta import ClienteColeta

log = logging.getLogger("valor_produto")

# O painel inicial do BIP traz o faturamento das lojas: fora do log público.
s.print_page_snapshot = lambda *a, **k: None


def dias_entre(de: str, ate: str) -> list[str]:
    d0, d1 = datetime.strptime(de, "%d/%m/%Y"), datetime.strptime(ate, "%d/%m/%Y")
    if d1 < d0:
        raise SystemExit(f"--ate {ate} antes de --de {de}")
    return [(d0 + timedelta(days=i)).strftime("%d/%m/%Y") for i in range((d1 - d0).days + 1)]


def main() -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s [%(name)s] %(message)s")
    ap = argparse.ArgumentParser()
    ap.add_argument("--de", required=True, help="dd/mm/aaaa")
    ap.add_argument("--ate", help="dd/mm/aaaa (padrão: igual a --de)")
    ap.add_argument("--lojas", default="", help="chaves separadas por vírgula (padrão: todas)")
    args = ap.parse_args()

    dias = dias_entre(args.de, args.ate or args.de)
    hoje = s.br_now().strftime("%Y%m%d")
    if any(d[6:10] + d[3:5] + d[0:2] >= hoje for d in dias):
        raise SystemExit("Só dia encerrado (até ontem, horário de São Paulo).")
    filtro = {k.strip() for k in args.lojas.split(",") if k.strip()}
    lojas = [l for l in s.LOJAS if not filtro or l["key"] in filtro]
    if not lojas:
        raise SystemExit(f"Nenhuma loja reconhecida em --lojas {args.lojas!r}.")
    cliente = ClienteColeta.do_ambiente()
    if cliente is None:
        raise SystemExit("Sem COLETA_TOKEN: não há onde gravar.")

    inicio = time.time()
    log.info("início: %d loja(s), %d dia(s), %s a %s", len(lojas), len(dias), dias[0], dias[-1])
    gravados, falhas = 0, []
    with tempfile.TemporaryDirectory() as pasta, sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        for loja in lojas:
            do_dia = [d for d in dias if s.loja_aberta_em(loja, d)]
            if not do_dia:
                log.info("%s: fechada no período; fora", loja["key"])
                continue
            contexto = page = None

            def sessao_nova():
                nonlocal contexto, page
                if contexto:
                    contexto.close()
                contexto = browser.new_context(accept_downloads=True,
                                               viewport={"width": 1600, "height": 1000})
                page = contexto.new_page()
                page.set_default_timeout(30000)
                s.login(page)
                s.select_store(page, loja["bip_name"])

            try:
                for d in do_dia:
                    for tentativa in (1, 2):
                        try:
                            if page is None or tentativa == 2:
                                sessao_nova()
                            arquivo = s.download_indice_dia(
                                page, loja, pasta, f"{d} 00:00:00", f"{d} 23:59:59", "Valor",
                                "_vp" + d.replace("/", ""))
                            if not s.enviar_valor_por_produto(cliente, loja, d, arquivo):
                                raise Exception("o banco não gravou (ver o aviso acima)")
                            gravados += 1
                            break
                        except Exception as e:
                            log.warning("%s %s (tentativa %d): %s", loja["key"], d, tentativa, e)
                            if tentativa == 2:
                                falhas.append(f"{loja['key']} {d}")
            finally:
                if contexto:
                    contexto.close()

    log.info("fim: %d dia(s) de loja gravado(s), %d falha(s), %.0f s", gravados, len(falhas),
             time.time() - inicio)
    if falhas:
        log.error("não gravados: %s", ", ".join(falhas))
    return 1 if falhas else 0


if __name__ == "__main__":
    raise SystemExit(main())
