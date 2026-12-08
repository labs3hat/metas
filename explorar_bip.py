"""
Mapa dos relatórios do BIP360 (André, 08/12/2026).

Para tirar o voucher do ticket médio é preciso saber quantos CUPONS tiveram
só voucher — o relatório Venda de Produto por Operador soma por operador e
produto no dia e não diz isso. Este script procura no BIP360 um relatório
por cupom/venda: entra, lista os itens do menu (nome + endereço) e, nos que
parecem relatório de venda ou cupom, lista os rótulos da tela (filtros,
botões, títulos de coluna).

Só nomes de tela: o repositório é público. Nenhuma pesquisa é feita (não
clica em Pesquisar), então nenhuma venda aparece; e qualquer texto com cara
de valor (R$, número com centavos) é descartado antes de ir para o log.

  python explorar_bip.py
"""

from __future__ import annotations

import json
import logging
import re

from playwright.sync_api import sync_playwright

import scraper as s

log = logging.getLogger("explorar_bip")

# O painel inicial do BIP traz o faturamento das lojas: fora do log público.
s.print_page_snapshot = lambda *a, **k: None

PALAVRAS = re.compile(
    r"cupo|venda|vendas|nfc|nf-e|nota|document|ticket|comanda|pedido|movimen|caixa|fiscal|"
    r"transa|desconto|voucher|cortesia|promo|forma.*pag|pagamento",
    re.IGNORECASE,
)
PARECE_VALOR = re.compile(r"R\$|\d+[.,]\d{2}\b|\d{4,}")

LER_MENU = """() => {
  const vistos = new Map();
  for (const a of document.querySelectorAll('a, .ui-menuitem-link, [role=menuitem]')) {
    const texto = (a.innerText || a.textContent || '').trim().replace(/\\s+/g, ' ');
    if (!texto || texto.length > 80) continue;
    const href = a.getAttribute('href') || '';
    const onclick = (a.getAttribute('onclick') || '').slice(0, 160);
    const chave = texto + '|' + href;
    if (!vistos.has(chave)) vistos.set(chave, {texto, href, onclick});
  }
  return [...vistos.values()];
}"""

LER_TELA = """() => {
  const pegar = (sel) => [...document.querySelectorAll(sel)]
    .map(e => (e.innerText || e.textContent || e.value || '').trim().replace(/\\s+/g, ' '))
    .filter(t => t && t.length <= 60);
  const selects = [...document.querySelectorAll('select')].map(s => ({
    nome: s.name || s.id,
    opcoes: [...s.options].slice(0, 40).map(o => o.text.trim()),
  }));
  return {
    titulo: document.title,
    titulos: pegar('h1, h2, h3, legend, .ui-panel-title, .ui-fieldset-legend'),
    rotulos: pegar('label, .ui-outputlabel'),
    botoes: pegar('button, input[type=submit], input[type=button], .ui-button-text'),
    colunas: pegar('th, .ui-column-title'),
    selects,
  };
}"""


def sem_valores(textos: list[str]) -> list[str]:
    """Tira qualquer texto que possa ser número de venda (log público)."""
    return sorted({t for t in textos if not PARECE_VALOR.search(t)})


def endereco_de_relatorio(href: str) -> bool:
    return ".jsf" in href and "login" not in href


def main() -> int:
    logging.basicConfig(level=logging.INFO,
                        format="%(asctime)s %(levelname)s [%(name)s] %(message)s")
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        page = browser.new_context(viewport={"width": 1600, "height": 1000}).new_page()
        page.set_default_timeout(30000)
        s.login(page)

        itens = page.evaluate(LER_MENU)
        itens = [i for i in itens if not PARECE_VALOR.search(i["texto"])]
        log.info("menu: %d item(ns)", len(itens))
        for i in sorted(itens, key=lambda i: i["texto"].lower()):
            log.info("MENU %s", json.dumps(i, ensure_ascii=False))

        candidatos = sorted({
            i["href"] for i in itens
            if endereco_de_relatorio(i["href"])
            and (PALAVRAS.search(i["texto"]) or PALAVRAS.search(i["href"]))
        })
        log.info("telas a abrir: %d", len(candidatos))
        base = "https://itfgestor.com.br"
        for href in candidatos:
            url = href if href.startswith("http") else base + href
            try:
                page.goto(url, wait_until="load", timeout=45000)
                try:
                    page.wait_for_load_state("networkidle", timeout=10000)
                except Exception as e:  # tela que nunca fica ociosa: segue com o que carregou
                    log.info("%s: sem networkidle (%s)", href, type(e).__name__)
                tela = page.evaluate(LER_TELA)
            except Exception as e:
                log.warning("TELA %s: não abriu — %s", href, str(e)[:160])
                continue
            for chave in ("titulos", "rotulos", "botoes", "colunas"):
                tela[chave] = sem_valores(tela[chave])
            for sel in tela["selects"]:
                sel["opcoes"] = sem_valores(sel["opcoes"])
            log.info("TELA %s %s", href, json.dumps(tela, ensure_ascii=False))
        browser.close()
    log.info("fim")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
