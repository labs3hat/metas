"""
Revisão semanal das vendas (André, 07/12/2026).

A coleta diária (scraper.py) baixa cada dia uma vez, na madrugada seguinte.
Venda lançada ou corrigida no BIP360 depois disso (cancelamento, ajuste do
caixa, Totem que sincronizou tarde) não chegava ao realizado. Toda segunda o
Supabase do Metas dispara este script (revisao_semanal.yml), que baixa de
novo os 7 dias anteriores de todas as lojas e manda cada dia para
`revisar_vendas` do banco: ele regrava o dia exatamente como a coleta diária
grava e anota o que mudou (Gestão → Coleta → Revisão semanal).

Só banco: a planilha do sistema antigo não muda. Reaproveita do scraper.py o
login, a troca de loja, o download e a leitura do relatório — nenhuma função
de lá muda.

Cuidados:
  * Relatório sem arquivo (o BIP disse "nenhum registro" ou o XLS não veio) NÃO
    é mandado: o dia fica como está. Zerar um dia por um download que falhou
    mudaria pagamento em silêncio; a coleta diária já gravou o que havia.
  * Mês fechado: o banco devolve "mes_fechado" e não grava nada.
  * Cada loja + dia tem 2 tentativas, a segunda com sessão nova. O que falhar
    nas duas vai para as pendências da execução (tipo "revisao") e o processo
    termina com código 1.
  * O repositório é público: o log não mostra quantidade, valor nem a tela do BIP.

  python revisao_semanal.py                 # 7 dias anteriores, todas as lojas
  python revisao_semanal.py --lojas sjp1    # só algumas (teste)
  python revisao_semanal.py --de 04/12/2026 --ate 06/12/2026 --lojas mga10
                                            # dias escolhidos (loja que entrou
                                            # tarde no BIP, dia fora da janela)
"""

from __future__ import annotations

import argparse
import logging
import os
import tempfile
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta

from playwright.sync_api import sync_playwright

import scraper as s
from banco_coleta import ClienteColeta

log = logging.getLogger("revisao_semanal")

DIAS_REVISADOS = 7

# Começo da mensagem de s.select_store quando a loja não aparece para o usuário.
ERROS_DE_LOJA = ("Could not click store", "Could not select store")

# O painel inicial do BIP traz o faturamento das lojas: fora do log público.
s.print_page_snapshot = lambda *a, **k: None


@dataclass
class Placar:
    revisados: int = 0
    com_diferenca: int = 0
    itens_mudados: int = 0
    sem_arquivo: list[str] = field(default_factory=list)
    mes_fechado: int = 0
    falhas: list[tuple[str, str, str]] = field(default_factory=list)  # loja, dia, motivo
    lojas_ok: int = 0
    lojas_erro: int = 0


def dias_a_revisar(de: str = "", ate: str = "") -> list[str]:
    """Sem período: os 7 dias anteriores a hoje (São Paulo), do mais antigo
    para o mais novo. Com --de/--ate (dd/mm/aaaa): esses dias, que precisam ser
    anteriores a hoje e no máximo 62 — entrada errada é erro, não lista vazia."""
    hoje = s.br_now()
    if not de:
        if ate:
            raise ValueError("--ate sem --de")
        return [(hoje - timedelta(days=i)).strftime("%d/%m/%Y")
                for i in range(DIAS_REVISADOS, 0, -1)]
    try:
        inicio = datetime.strptime(de, "%d/%m/%Y").date()
        fim = datetime.strptime(ate or de, "%d/%m/%Y").date()
    except ValueError as e:
        raise ValueError(f"período inválido de={de!r} ate={ate!r}: use dd/mm/aaaa") from e
    if fim < inicio:
        raise ValueError(f"período invertido: {de} a {ate}")
    if fim >= hoje.date():
        raise ValueError(f"{fim:%d/%m/%Y} não é anterior a hoje ({hoje:%d/%m/%Y})")
    total = (fim - inicio).days + 1
    if total > 62:
        raise ValueError(f"período de {total} dias; o máximo é 62")
    return [(inicio + timedelta(days=i)).strftime("%d/%m/%Y") for i in range(total)]


def revisar_dia(page, loja: dict, dia: str, pasta: str, cliente: ClienteColeta,
                placar: Placar) -> None:
    """Baixa, lê e manda UM dia de UMA loja. Levanta exceção na falha (para a
    nova tentativa); dia sem arquivo não é falha, é anotado e mantido."""
    sufixo = "_rev" + dia.replace("/", "")
    arquivo = s.download_xls_daterange(page, loja, pasta, f"{dia} 00:00:00",
                                       f"{dia} 23:59:59", suffix=sufixo)
    if not arquivo or not os.path.exists(arquivo):
        log.info("%s %s: sem arquivo do BIP; dia mantido como está", loja["key"], dia)
        placar.sem_arquivo.append(f"{loja['key']} {dia}")
        return
    linhas: list[dict] = []
    _, operadores = s.parse_xls_by_operator(arquivo, linhas=linhas)
    resposta = cliente.revisar_vendas(loja["key"], dia, operadores, linhas)
    if resposta is None:
        raise RuntimeError("o banco não gravou (ver o aviso acima)")
    if resposta.get("situacao") == "mes_fechado":
        placar.mes_fechado += 1
        return
    if resposta.get("situacao") != "revisado":
        raise RuntimeError(f"resposta inesperada do banco: situacao={resposta.get('situacao')!r}")
    placar.revisados += 1
    diferencas = int(resposta.get("diferencas") or 0)
    if diferencas:
        placar.com_diferenca += 1
        placar.itens_mudados += diferencas


def revisar_loja(browser, loja: dict, dias: list[str], pasta: str, cliente: ClienteColeta,
                 placar: Placar) -> None:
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

    falhou = False
    motivo = ""
    try:
        for i, dia in enumerate(dias):
            dia_falhou = False
            for tentativa in (1, 2):
                try:
                    if page is None or tentativa == 2:
                        sessao_nova()
                    revisar_dia(page, loja, dia, pasta, cliente, placar)
                    break
                except Exception as e:
                    motivo = str(e)[:200]
                    log.warning("%s %s (tentativa %d): %s", loja["key"], dia, tentativa, motivo)
                    if tentativa == 2:
                        falhou = dia_falhou = True
                        placar.falhas.append((loja["key"], dia, motivo))
            if dia_falhou and motivo.startswith(ERROS_DE_LOJA):
                # Sem acesso à loja (ex.: loja nova ainda não liberada para o
                # usuário do robô): os outros dias falhariam igual.
                for resto in dias[i + 1:]:
                    placar.falhas.append((loja["key"], resto, "não tentado: " + motivo))
                break
    finally:
        if contexto:
            contexto.close()
    if falhou:
        placar.lojas_erro += 1
    else:
        placar.lojas_ok += 1


def main() -> int:
    logging.basicConfig(level=logging.INFO,
                        format="%(asctime)s %(levelname)s [%(name)s] %(message)s")
    ap = argparse.ArgumentParser()
    ap.add_argument("--lojas", default="", help="chaves separadas por vírgula (padrão: todas)")
    ap.add_argument("--de", default="", help="dd/mm/aaaa (padrão: os 7 dias anteriores)")
    ap.add_argument("--ate", default="", help="dd/mm/aaaa (padrão: igual a --de)")
    args = ap.parse_args()
    try:
        dias = dias_a_revisar(args.de.strip(), args.ate.strip())
    except ValueError as e:
        raise SystemExit(f"Período: {e}")

    cliente = ClienteColeta.do_ambiente()
    if cliente is None:
        raise SystemExit("Sem COLETA_TOKEN: a revisão só grava no banco.")
    filtro = {k.strip() for k in args.lojas.split(",") if k.strip()}
    lojas = [l for l in s.LOJAS if not filtro or l["key"] in filtro]
    if not lojas:
        raise SystemExit(f"Nenhuma loja reconhecida em --lojas {args.lojas!r}.")

    iniciado_em = s.br_now().isoformat()
    inicio = time.time()
    log.info("início: %d loja(s), dias %s a %s", len(lojas), dias[0], dias[-1])
    placar = Placar()

    with tempfile.TemporaryDirectory() as pasta, sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        for loja in lojas:
            da_loja = [d for d in dias if s.loja_aberta_em(loja, d)]
            if not da_loja:
                log.info("%s: fechada no período; fora", loja["key"])
                continue
            log.info("%s: %d dia(s)", loja["key"], len(da_loja))
            revisar_loja(browser, loja, da_loja, pasta, cliente, placar)
        browser.close()

    resumo = (f"dias {dias[0]} a {dias[-1]}: {placar.revisados} dia(s) de loja revisado(s), "
              f"{placar.itens_mudados} item(ns) mudaram em {placar.com_diferenca} dia(s) de loja; "
              f"{len(placar.sem_arquivo)} sem arquivo (mantidos); "
              f"{placar.mes_fechado} de mês fechado (não mexidos)")
    log.info("fim: %s; %d falha(s); %.0f s", resumo, len(placar.falhas), time.time() - inicio)
    for loja_key, dia, motivo in placar.falhas:
        log.error("não revisado: %s %s — %s", loja_key, dia, motivo)

    status = ("sucesso" if not placar.falhas
              else "parcial" if placar.lojas_ok else "falha")
    cliente.registrar_execucao(
        "revisao", iniciado_em, status, placar.lojas_ok, placar.lojas_erro,
        [{"loja": k, "data": d, "motivo": m} for k, d, m in placar.falhas],
        resumo,
    )
    return 1 if placar.falhas else 0


if __name__ == "__main__":
    raise SystemExit(main())
