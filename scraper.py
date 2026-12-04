"""
BIP360 → Google Sheets scraper
Roda via GitHub Actions.
Fluxo confirmado no BIP360:
Login → selecionar loja → Relatório Venda de Produto por Operador → pesquisar → exportar XLS → atualizar Google Sheets.
"""

import os
import io
import re
import time
import json
import tempfile
import shutil
import csv
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import xlrd
import openpyxl
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
import gspread
import logging

from banco_coleta import ClienteColeta, chave_no_banco
from valor_produto import ler_valor_por_produto
from google.oauth2.service_account import Credentials

# ── LEITURA DE EXCEL (formato real detectado por assinatura de bytes) ────────
# A partir da versão 1.026.027 do BIP360, alguns relatórios passaram a ser
# exportados como XLSX real (OOXML/ZIP) mantendo o nome/extensão .xls
# histórico. Isso quebra o xlrd, que só lê o formato binário legado
# BIFF/OLE2 e lança "Excel xlsx file; not supported" ao encontrar um ZIP.
# A extensão do arquivo NÃO é confiável — detectamos o formato pelos
# primeiros bytes (assinatura) e escolhemos a biblioteca correta.
XLSX_MAGIC = b"PK\x03\x04"                          # OOXML / ZIP
XLS_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"       # OLE2 / BIFF legado


def _detect_excel_format(file_path: str) -> str:
    """Identifica o formato real do arquivo Excel pelos bytes.

    Retorna "xlsx" ou "xls". Lança ValueError com a assinatura encontrada
    se o arquivo não corresponder a nenhum dos dois formatos conhecidos —
    nunca assume um formato por padrão (erro silencioso é bug).
    """
    with open(file_path, "rb") as f:
        header = f.read(8)

    if header.startswith(XLSX_MAGIC):
        return "xlsx"
    if header.startswith(XLS_MAGIC):
        return "xls"

    raise ValueError(
        f"Formato de arquivo Excel não reconhecido em '{file_path}': "
        f"assinatura de bytes {header!r} não corresponde a XLSX (ZIP) "
        f"nem a XLS legado (OLE2). Arquivo pode estar corrompido, vazio "
        f"ou ser uma página de erro/HTML salva com extensão .xls."
    )


class _OpenpyxlSheetAdapter:
    """Expõe uma planilha do openpyxl com a mesma interface mínima do xlrd
    já usada neste script (.name, .nrows, .ncols, .cell_value(r, c)), para
    que as funções de parsing não precisem ser reescritas por formato."""

    def __init__(self, ws):
        self._ws = ws
        self.name = ws.title
        self.nrows = ws.max_row or 0
        self.ncols = ws.max_column or 0

    def cell_value(self, r: int, c: int):
        value = self._ws.cell(row=r + 1, column=c + 1).value
        return "" if value is None else value


class _OpenpyxlWorkbookAdapter:
    def __init__(self, file_path: str):
        # openpyxl.load_workbook decide o formato pela EXTENSÃO do nome do
        # arquivo quando recebe um caminho (string) — e rejeita qualquer
        # ".xls" mesmo que o conteúdo seja XLSX real (ver
        # openpyxl.reader.excel._validate_archive). Como é exatamente esse
        # o cenário do BIP360, lemos os bytes e passamos um BytesIO: nesse
        # caso openpyxl pula a checagem de extensão e lê o ZIP direto do
        # conteúdo. BytesIO (não um file handle aberto) evita depender do
        # arquivo permanecer aberto durante a leitura lazy do read_only.
        with open(file_path, "rb") as f:
            buffer = io.BytesIO(f.read())
        self._wb = openpyxl.load_workbook(buffer, data_only=True, read_only=True)

    def sheets(self):
        return [_OpenpyxlSheetAdapter(ws) for ws in self._wb.worksheets]


def open_workbook_smart(file_path: str):
    """Abre um arquivo Excel exportado pelo BIP360, escolhendo xlrd ou
    openpyxl a partir do formato real (detectado por bytes, não extensão).

    Retorna um objeto com o mesmo contrato usado neste script em todos os
    pontos de parsing: wb.sheets()[0] -> objeto com .name, .nrows, .ncols
    e .cell_value(r, c).
    """
    fmt = _detect_excel_format(file_path)
    if fmt == "xlsx":
        return _OpenpyxlWorkbookAdapter(file_path)
    return xlrd.open_workbook(file_path)


# ── CONFIG ────────────────────────────────────────────────────────────────────
BIP_LOGIN_URL = "https://itfgestor.com.br/ITFGestor/publico/login.jsf"
REPORT_URL    = "https://itfgestor.com.br/ITFGestor/finRelVendaOperadorPDV2.jsf"
TM_REPORT_URL = "https://itfgestor.com.br/ITFGestor/finRelTicketMedioDiarioPDV2.jsf"

BIP_USER     = os.environ["BIP_USER"]
BIP_PASS     = os.environ["BIP_PASS"]
SHEET_ID     = "1qU8Ny_OqoF4VrI0IU4JuuRvoNnmBOMSf9JkFs1h4PRY"
SHEET_TAB    = "Metas Operacionais"
SHEET_TAB_TM = "Metas TM suporte"
SHEET_TAB_OPERADOR = "Metas Operador suporte"
SHEET_TAB_HIST     = "Historico Vendas"

# ── DATA / PERÍODO ─────────────────────────────────────────────────────────────
# GitHub Actions roda normalmente em UTC. Para D-1 operacional do BIP360,
# a referência correta é o horário do Brasil.
TZ_BR = ZoneInfo("America/Sao_Paulo")


def br_now() -> datetime:
    return datetime.now(TZ_BR)


def get_report_period():
    """Return business D-1 period based on America/Sao_Paulo.

    Exemplo:
    - se for 24/04 23:55 no Brasil, busca até 23/04 23:59:59
    - se for 25/04 00:03 no Brasil, busca até 24/04 23:59:59
    - se for 01/05, busca o mês anterior: 01/04 até 30/04
    """
    now_br = br_now()
    end_dt = now_br - timedelta(days=1)
    start_dt = end_dt.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    return now_br, start_dt, end_dt


def get_report_month_info():
    """Month/year used to write the consolidated D-1 result."""
    _now_br, start_dt, end_dt = get_report_period()
    return end_dt.month, end_dt.year


def get_report_date_strings(include_seconds: bool = True):
    _now_br, start_dt, end_dt = get_report_period()
    if include_seconds:
        start_date = start_dt.strftime("%d/%m/%Y 00:00:00")
        end_date = end_dt.strftime("%d/%m/%Y 23:59:59")
    else:
        start_date = start_dt.strftime("%d/%m/%Y 00:00")
        end_date = end_dt.strftime("%d/%m/%Y 23:59")
    return start_date, end_date

GOOGLE_CREDS = json.loads(os.environ["GOOGLE_CREDENTIALS"])
DEBUG_DIR    = os.environ.get("DEBUG_DIR", "debug")

# ── DEBUG / BLINDAGEM DE DOWNLOAD ─────────────────────────────────────────────
DEBUG_STORES = {
    s.strip().lower()
    for s in os.environ.get("DEBUG_STORES", "mga7,ctba3").split(",")
    if s.strip()
}
DEBUG_ALL = os.environ.get("DEBUG_ALL", "0") == "1"


def is_debug_store(store_key: str) -> bool:
    return DEBUG_ALL or str(store_key or "").lower() in DEBUG_STORES


def ensure_debug_dir():
    os.makedirs(DEBUG_DIR, exist_ok=True)


def clean_xls_files(folder: str):
    """Remove XLS/XLSX files from a folder before a fresh BIP360 export."""
    if not folder or not os.path.isdir(folder):
        return
    for name in os.listdir(folder):
        if name.lower().endswith((".xls", ".xlsx", ".crdownload", ".tmp")):
            try:
                os.remove(os.path.join(folder, name))
            except Exception:
                pass


def copy_xls_debug(file_path: str, store_key: str, suffix: str = "operadores"):
    """Keep a copy of the exact XLS processed by the scraper."""
    try:
        ensure_debug_dir()
        dest = os.path.join(DEBUG_DIR, f"{store_key}_{suffix}.xls")
        shutil.copyfile(file_path, dest)
        print(f"  🧾 Debug XLS saved: {dest}")
    except Exception as e:
        print(f"  ⚠️ Could not save debug XLS for {store_key}: {e}")


def parse_qty_cell(value) -> float:
    """Parse numeric cells from xlrd safely."""
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)

    s = str(value).strip()
    s = s.replace("'", "").replace("’", "").replace("`", "").replace("´", "")
    s = re.sub(r"[^0-9,.\-]", "", s)

    if not s:
        return 0.0

    # Brazilian decimal style: 1.071,00
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")

    return float(s or 0)


def write_operator_parse_debug(store_key: str, rows: list[dict]):
    """Save row-by-row parse diagnostic CSV and print a compact summary."""
    if not is_debug_store(store_key):
        return

    ensure_debug_dir()
    path = os.path.join(DEBUG_DIR, f"{store_key}_parse_linhas.csv")

    try:
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f,
                fieldnames=["row", "operador", "produto", "quantidade", "categoria", "used"],
            )
            writer.writeheader()
            writer.writerows(rows)

        print(f"  🧾 Debug parse CSV saved: {path}")
    except Exception as e:
        print(f"  ⚠️ Could not save parse debug CSV for {store_key}: {e}")

    # Print row-level details in GitHub logs for the target debug stores.
    print(f"  🔎 Parse detail for {store_key}:")
    for r in rows:
        if r.get("used"):
            print(
                f"    row={r['row']} | {r['operador']} | {r['produto']} | "
                f"qtd={r['quantidade']} | cat={r['categoria']}"
            )


def print_operator_category_summary(store_key: str, operators: dict):
    """Print compact per-operator summary for validation."""
    print(f"  🔎 Operator summary for {store_key}:")
    for op, vals in sorted(operators.items(), key=lambda kv: kv[1].get("total", 0), reverse=True):
        print(
            f"    {op}: agua={int(vals.get('agua', 0))}, "
            f"chantilly={int(vals.get('chantilly', 0))}, "
            f"shake={int(vals.get('shake', 0))}, "
            f"milk={int(vals.get('milk', 0))}, "
            f"total={int(vals.get('total', 0))}"
        )



LOJAS = [
    {"bip_name": "CAMPO LARGO 02 - CITY CENTER OUTLET PREMIUM (PR)",  "key": "cl2"},
    {"bip_name": "CURITIBA 03 - SHOPPING ESTAÇÃO CURITIBA (PR)",       "key": "ctba3"},
    {"bip_name": "CURITIBA 05 - JOCKEY PLAZA SHOPPING (PR)",           "key": "ctba5"},
    {"bip_name": "CURITIBA 07 (PR)",                                    "key": "ctba7q"},
    {"bip_name": "CURITIBA 11 - SHOPPING PALLADIUM (PR)",              "key": "ctba11"},
    {"bip_name": "MARINGÁ 03 - SHOPPING AVENIDA CENTER MARINGÁ (PR)", "key": "mga3"},
    {"bip_name": "MARINGÁ 05 - SHOPPING CIDADE MARINGÁ (PR)",         "key": "mga5"},
    {"bip_name": "MARINGÁ 07 - SHOPPING AVENIDA CENTER (PR)",         "key": "mga7"},
    {"bip_name": "MARINGÁ 08 - HAVAN (PR)",                           "key": "mga8"},
    {"bip_name": "SÃO JOSÉ DOS PINHAIS 01 - SHOPPING SÃO JOSÉ (PR)",  "key": "sjp1"},
    # Lojas novas: entram a partir de "abertura" (None = ainda sem data, fica
    # fora). Mesma regra de indicadores_scraper.py.
    {"bip_name": "MARINGÁ 09 - BONIFÁCIO MALL (PR)",                  "key": "mga9",  "abertura": "23/10/2026"},
    {"bip_name": "MARINGÁ 10 - SHOPPING CATUAÍ (PR)",                 "key": "mga10", "abertura": "04/12/2026"},
]

# Loja nova que ainda não aparece no dropdown do BIP360 nos primeiros dias
# depois da abertura vira aviso, não falha (o franqueador demora a cadastrar).
DIAS_TOLERANCIA_LOJA_NOVA = int(os.environ.get("DIAS_TOLERANCIA_LOJA_NOVA", "5"))


def abertura_da_loja(store: dict) -> datetime | None:
    """None = loja antiga (sempre ativa). Sem data = ainda não abriu."""
    if "abertura" not in store:
        return None
    if not store["abertura"]:
        return datetime(9999, 1, 1, tzinfo=TZ_BR)
    return datetime.strptime(store["abertura"], "%d/%m/%Y").replace(tzinfo=TZ_BR)


def loja_aberta_em(store: dict, data_br: str) -> bool:
    """A loja já estava aberta na data 'dd/mm/aaaa'?"""
    abertura = abertura_da_loja(store)
    return abertura is None or datetime.strptime(data_br, "%d/%m/%Y").replace(tzinfo=TZ_BR) >= abertura


def loja_nova_em_tolerancia(store: dict) -> bool:
    abertura = abertura_da_loja(store)
    return abertura is not None and br_now() - abertura <= timedelta(days=DIAS_TOLERANCIA_LOJA_NOVA)

MESES_PT = {
    1: "jan", 2: "fev", 3: "mar", 4: "abr", 5: "mai", 6: "jun",
    7: "jul", 8: "ago", 9: "set", 10: "out", 11: "nov", 12: "dez"
}

STORE_SHEET_ROW = {
    "sjp1": 3,
    "ctba3": 7,
    "ctba5": 11,
    "cl2": 15,
    "ctba7q": 19,
    "ctba11": 23,
    "mga3": 27,
    "mga5": 31,
    "mga7": 35,
    "mga8": 39,
    "mga9": 43,
    "mga10": 47,
}

# Aba "Metas TM suporte"
# Estrutura: cada mês ocupa 2 colunas: Meta TM / Realizado TM.
# Janeiro: B/C, Fevereiro: D/E, Março: F/G, Abril: H/I...
# Aqui usamos coluna inicial do mês como a coluna da META; o REALIZADO é +1.
TM_STORE_SHEET_ROW = {
    "sjp1": 3,
    "ctba3": 4,
    "ctba5": 5,
    "cl2": 6,
    "ctba7q": 7,
    "ctba11": 8,
    "mga3": 9,
    "mga5": 10,
    "mga7": 11,
    "mga8": 12,
    "mga9": 13,
    "mga10": 14,
}


CAT_OFFSET = {"shake": 0, "chantilly": 1, "agua": 2, "milk": 3, "canecake": 4}


# ── HELPERS ───────────────────────────────────────────────────────────────────
def safe_name(text: str) -> str:
    text = str(text)
    text = text.normalize("NFD") if hasattr(text, "normalize") else text
    return re.sub(r"[^a-zA-Z0-9_-]+", "_", str(text)).strip("_").lower()


def slug(text: str) -> str:
    text = str(text)
    text = (
        text.replace("Á", "A").replace("À", "A").replace("Â", "A").replace("Ã", "A")
            .replace("É", "E").replace("Ê", "E")
            .replace("Í", "I")
            .replace("Ó", "O").replace("Ô", "O").replace("Õ", "O")
            .replace("Ú", "U")
            .replace("Ç", "C")
            .replace("á", "a").replace("à", "a").replace("â", "a").replace("ã", "a")
            .replace("é", "e").replace("ê", "e")
            .replace("í", "i")
            .replace("ó", "o").replace("ô", "o").replace("õ", "o")
            .replace("ú", "u")
            .replace("ç", "c")
    )
    return re.sub(r"[^a-zA-Z0-9_-]+", "_", text).strip("_").lower()


def save_debug(page, label: str):
    try:
        os.makedirs(DEBUG_DIR, exist_ok=True)
        base = os.path.join(DEBUG_DIR, slug(label))
        page.screenshot(path=base + ".png", full_page=True, timeout=15000)
        with open(base + ".html", "w", encoding="utf-8") as f:
            f.write(page.content())
        print(f"  🧪 Debug saved: {base}.png and {base}.html")
    except Exception as e:
        print(f"  ⚠️ Could not save debug for {label}: {e}")


def print_page_snapshot(page, label: str):
    try:
        title = page.title()
        url = page.url
        body_text = page.locator("body").inner_text(timeout=5000)
        body_text = re.sub(r"\s+", " ", body_text).strip()
        print(f"  🧭 Snapshot [{label}] title={title!r} url={url!r}")
        print(f"  🧭 Body [{label}] {body_text[:700]}")
    except Exception as e:
        print(f"  ⚠️ Could not print snapshot {label}: {e}")


def wait_bip_idle(page, timeout: int = 45):
    """Wait until PrimeFaces/BIP360 loader disappears and AJAX finishes."""
    deadline = time.time() + timeout
    last_state = None

    while time.time() < deadline:
        try:
            state = page.evaluate(
                """() => {
                    const loader = document.querySelector('#j_idt17, .itf-load, .ui-dialog.itf-load');
                    let loaderVisible = false;

                    if (loader) {
                        const style = window.getComputedStyle(loader);
                        const rect = loader.getBoundingClientRect();
                        loaderVisible =
                            style.display !== 'none' &&
                            style.visibility !== 'hidden' &&
                            rect.width > 0 &&
                            rect.height > 0 &&
                            loader.getAttribute('aria-hidden') !== 'true';
                    }

                    const jqActive = window.jQuery ? window.jQuery.active : 0;

                    return {
                        ready: document.readyState,
                        loaderVisible,
                        jqActive,
                        url: window.location.href
                    };
                }"""
            )
            last_state = state

            if state.get("ready") == "complete" and not state.get("loaderVisible") and int(state.get("jqActive") or 0) == 0:
                return True

        except Exception:
            pass

        time.sleep(0.5)

    print(f"  ⚠️ wait_bip_idle timeout. Last state: {last_state}")
    return False


def wait_active_store(page, bip_name: str, timeout: int = 45) -> bool:
    """Wait until the active store in the top bar matches expected."""
    deadline = time.time() + timeout

    while time.time() < deadline:
        try:
            if active_store_matches(page, bip_name):
                return True
        except Exception:
            pass

        time.sleep(1)

    return False


def fill_text_input(element, value: str):
    """Preenche input PrimeFaces/JSF com eventos de teclado reais."""
    element.click()
    time.sleep(0.2)
    element.press("Control+A")
    time.sleep(0.1)
    element.press("Backspace")
    time.sleep(0.1)
    element.type(value, delay=10)


def normalize_js_text_for_python(s: str) -> str:
    s = str(s or "")
    table = str.maketrans("ÁÀÂÃÉÊÍÓÔÕÚÇáàâãéêíóôõúç", "AAAAEEIOOOUCaaaaeeiooouc")
    return re.sub(r"\s+", " ", s.translate(table)).strip().upper()


def store_code_from_name(name: str) -> str:
    """Return stable store code prefix from BIP name, e.g. CURITIBA 03, MARINGA 08."""
    n = normalize_js_text_for_python(name)
    if "-" in n:
        return n.split("-")[0].strip()
    if "(" in n:
        return n.split("(")[0].strip()
    return n.strip()


def get_active_store_text(page) -> str:
    """Retorna o nome da loja ativa.
    No layout do BIP360 ha dois span.name na topbar:
      [0] = grupo franqueador (ex: 'Grupo CHQ')
      [1] = loja ativa (ex: 'Curitiba 07 (PR)')
    Ignoramos o span do grupo e retornamos o da loja.
    """
    js = """
    () => {
        const spans = Array.from(document.querySelectorAll('.widgets-item span.name'));
        for (let i = spans.length - 1; i >= 0; i--) {
            const txt = (spans[i].innerText || spans[i].textContent || '').replace(/\\s+/g,' ').trim();
            if (txt && !txt.toLowerCase().includes('grupo')) return txt;
        }
        if (spans.length >= 2) return (spans[1].innerText || '').trim();
        if (spans.length === 1) return (spans[0].innerText || '').trim();
        return '';
    }
    """
    try:
        return page.evaluate(js) or ""
    except Exception:
        return ""


def active_store_matches(page, bip_name: str) -> bool:
    expected_full = normalize_js_text_for_python(bip_name)
    expected_code = store_code_from_name(bip_name)
    active_raw = get_active_store_text(page)
    active = normalize_js_text_for_python(active_raw)

    if not active:
        return False

    # Normal cases.
    if expected_code and expected_code in active:
        return True

    if expected_full and expected_full in active:
        return True

    # Some BIP360 labels are shortened, e.g. "CURITIBA 07 (PR)".
    active_code = store_code_from_name(active_raw)
    if active_code and expected_code and active_code == expected_code:
        return True

    # Last fallback: compare first two tokens + number.
    exp_tokens = expected_code.split()
    act_tokens = active_code.split()
    if len(exp_tokens) >= 2 and len(act_tokens) >= 2 and exp_tokens[:2] == act_tokens[:2]:
        return True

    return False


# ── CLASSIFICAÇÃO PRODUTOS ────────────────────────────────────────────────────
import unicodedata
import re

def normalize(text):
    text = text.lower()
    text = unicodedata.normalize('NFD', text)
    text = ''.join(c for c in text if unicodedata.category(c) != 'Mn')
    return text

CANECAKE_SEASONS = ["inverno", "outono", "primavera", "verao", "verão"]
CANECAKE_FLAVORS = ["floresta negra", "merengue limao", "merengue morango", "smores", "s mores", "torta de morango"]

def classify(produto: str) -> str | None:
    p = str(produto or "").strip()
    n = normalize(p)

    # Água
    if "agua" in n:
        return "agua"

    # Chantilly — somente adicionais (Ad Chantilly)
    if "chantilly" in n and re.search(r"\bad\b", n):
        return "chantilly"

    # Shake
    if ("shake mix" in n or "ovomaltine" in n) and ("200" in n or "300" in n):
        return "shake"

    # Milk
    if ("milk shake" in n or "cafe shake" in n) and "500" in n:
        return "milk"

    # Canecake 2026
    # Regras:
    # 1. Deve conter "canecake 2026"
    # 2. Deve conter uma estação do ano
    # 3. Se contiver "ad " no início ou " ad " = é adicional → EXCLUIR
    if "canecake 2026" in n:
        # Excluir adicionais: "ad " no nome
        if re.search(r"\bad\b", n):
            return None
        # Deve ter estação do ano
        has_season = any(s in n for s in CANECAKE_SEASONS)
        if not has_season:
            return None
        return "canecake"

    return None


# ── GOOGLE SHEETS ─────────────────────────────────────────────────────────────
def get_month_start_col(month: int) -> int:
    # 1-indexed: Jan=C=3, Fev=G=7, Mar=K=11...
    # 5 colunas por mês: Shake, Chantilly, Água, MS500, Canecake
    return 3 + (month - 1) * 5


def get_tm_month_meta_col(month: int) -> int:
    """1-indexed column of Meta TM in 'Metas TM suporte'.
    Jan=B=2, Fev=D=4, Mar=F=6, Abr=H=8...
    Realizado TM is meta_col + 1.
    """
    return 2 + (month - 1) * 2


def get_sheet():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(GOOGLE_CREDS, scopes=scopes)
    gc = gspread.authorize(creds)
    return gc.open_by_key(SHEET_ID).worksheet(SHEET_TAB)


def get_sheet_tm():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(GOOGLE_CREDS, scopes=scopes)
    gc = gspread.authorize(creds)
    return gc.open_by_key(SHEET_ID).worksheet(SHEET_TAB_TM)


def get_sheet_operador():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(GOOGLE_CREDS, scopes=scopes)
    gc = gspread.authorize(creds)
    return gc.open_by_key(SHEET_ID).worksheet(SHEET_TAB_OPERADOR)

def get_sheet_hist():
    """Connect to Historico Vendas sheet."""
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(GOOGLE_CREDS, scopes=scopes)
    gc = gspread.authorize(creds)
    return gc.open_by_key(SHEET_ID).worksheet(SHEET_TAB_HIST)


def load_hist_data(ws_hist) -> tuple:
    """Load Historico Vendas sheet into memory.
    Returns (header, data_rows, existing_dates_set).
    All modifications are done in memory; call save_hist_data() to persist.
    """
    all_rows = ws_hist.get_all_values()
    if not all_rows:
        header = ["Loja","Data","Quantidade Shake Mix","Quantidade Chantilly",
                  "Quantidade Água","Quantidade MS 500ml","Canecake"]
        return header, [], set()

    header = all_rows[0]
    data_rows = [list(r) for r in all_rows[1:] if len(r) >= 2 and r[0] and r[1]]
    existing_dates = {(r[0].strip(), r[1].strip()) for r in data_rows}
    return header, data_rows, existing_dates


def save_hist_data(ws_hist, header: list, data_rows: list):
    """Write all historico data to sheet in one batch operation.
    Prunes rows older than D-7 before writing.
    """
    from datetime import date, timedelta

    today = date.today()
    cutoff_date = today - timedelta(days=7)  # D-7 inclusive

    def parse_date(row):
        try:
            d, m, y = str(row[1]).strip().split("/")
            return date(int(y), int(m), int(d))
        except Exception:
            return today  # keep rows with unparseable dates

    kept = [r for r in data_rows if parse_date(r) >= cutoff_date]
    removed = len(data_rows) - len(kept)

    # Sort by loja then date for readability
    # Sort by loja then date (parse date for correct chronological order)
    def sort_key(r):
        try:
            d, m, y = str(r[1]).strip().split("/")
            return (r[0], int(y), int(m), int(d))
        except Exception:
            return (r[0], 0, 0, 0)
    kept.sort(key=sort_key)

    # CORREÇÃO CRÍTICA: get_all_values() devolve tudo como texto. Regravar
    # essas linhas com RAW faz o Sheets armazená-las como string (apóstrofo,
    # ex: '23), e o gráfico "Últimos 7 dias" do dashboard ignora células de
    # texto — só o dia recém-adicionado (int) aparecia. Normalizamos as
    # colunas numéricas (C:G) para int antes de gravar, como já é feito em
    # update_operadores.
    normalized = []
    for r in kept:
        r = list(r) + [""] * (7 - len(r))
        normalized.append([
            str(r[0]).strip(),
            str(r[1]).strip(),
            clean_int_for_sheet(r[2]),
            clean_int_for_sheet(r[3]),
            clean_int_for_sheet(r[4]),
            clean_int_for_sheet(r[5]),
            clean_int_for_sheet(r[6]),
        ])

    final_values = [header] + normalized
    ws_hist.clear()
    if len(final_values) > 1:
        ws_hist.update("A1", final_values, value_input_option="RAW")

    print(f"  Histórico salvo: {len(normalized)} linhas" +
          (f" ({removed} antigas removidas)" if removed else ""))


def add_hist_row(data_rows: list, existing_dates: set,
                 store_key: str, date_str: str, totals: dict) -> bool:
    """Add one day+store row to the in-memory data_rows list.
    Skips if already exists. No API call — call save_hist_data() later.
    date_str = DD/MM/YYYY
    """
    if (store_key, date_str) in existing_dates:
        print(f"  ↷ Histórico {store_key} {date_str} já existe — pulando")
        return False

    new_row = [
        store_key,
        date_str,
        int(totals.get("shake", 0) or 0),
        int(totals.get("chantilly", 0) or 0),
        int(totals.get("agua", 0) or 0),
        int(totals.get("milk", 0) or 0),
        int(totals.get("canecake", 0) or 0),
    ]
    data_rows.append(new_row)
    existing_dates.add((store_key, date_str))
    print(f"  → Histórico {store_key} {date_str}: "
          f"shake={new_row[2]} chant={new_row[3]} agua={new_row[4]} "
          f"milk={new_row[5]} canecake={new_row[6]}")
    return True






def update_realizado(ws_gsheet, store_key: str, totals: dict):
    report_month, report_year = get_report_month_info()
    month_col = get_month_start_col(report_month)
    store_row = STORE_SHEET_ROW[store_key]
    real_row = store_row + 2

    for cat, offset in CAT_OFFSET.items():
        col = month_col + offset
        value = int(totals.get(cat, 0) or 0)
        ws_gsheet.update_cell(real_row, col, value)
        print(f"  → {store_key} {cat}: {value} written to row={real_row} col={col}")


def update_ticket_medio(ws_tm, store_key: str, ticket_medio: float):
    """Write Ticket Médio Realizado in the 'Metas TM suporte' tab."""
    report_month, report_year = get_report_month_info()
    meta_col = get_tm_month_meta_col(report_month)
    realizado_col = meta_col + 1
    row = TM_STORE_SHEET_ROW[store_key]

    # Google Sheets aceita número com ponto como decimal quando enviado pela API.
    value = round(float(ticket_medio or 0), 2)
    ws_tm.update_cell(row, realizado_col, value)
    print(f"  → {store_key} Ticket Médio Realizado: {value:.2f} written to row={row} col={realizado_col}")


# ── BIP360 ────────────────────────────────────────────────────────────────────
def login(page):
    print("Logging in to BIP360...")
    page.goto(BIP_LOGIN_URL, wait_until="load", timeout=45000)
    page.wait_for_load_state("networkidle", timeout=20000)

    page.wait_for_selector('input[type="text"], input[type="email"]', timeout=20000)
    inputs = page.query_selector_all('input[type="text"], input[type="email"]')
    if not inputs:
        raise Exception("Login input not found.")
    inputs[0].fill(BIP_USER)

    page.fill('input[type="password"]', BIP_PASS)

    try:
        page.locator("text=ENTRAR").first.click(timeout=15000)
    except Exception:
        page.click('button:has-text("ENTRAR"), input[value*="ENTRAR"], button:has-text("Entrar")')

    # JSF/PrimeFaces can navigate more than once after login.
    deadline = time.time() + 45
    last_url = ""
    while time.time() < deadline:
        try:
            last_url = page.url
            body = page.locator("body").inner_text(timeout=3000)
            if "publico/login.jsf" not in last_url and "Página Inicial" in body and "Financeiro" in body:
                break
        except Exception:
            pass
        time.sleep(1)

    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass

    if "publico/login.jsf" in page.url:
        save_debug(page, "login_failed_still_on_login")
        raise Exception("Login failed: still on login page.")

    print("Logged in successfully.")
    print_page_snapshot(page, "after_login")


def open_store_dropdown(page) -> str:
    """Retorna o nome da loja ativa ignorando o span do grupo franqueador."""
    js = """
    () => {
        const spans = Array.from(document.querySelectorAll('.widgets-item span.name'));
        for (let i = spans.length - 1; i >= 0; i--) {
            const txt = (spans[i].innerText || spans[i].textContent || '').replace(/\\s+/g,' ').trim();
            if (txt && !txt.toLowerCase().includes('grupo')) return txt;
        }
        if (spans.length >= 2) return (spans[1].innerText || '').trim();
        return spans.length ? (spans[0].innerText || '').trim() : 'not found';
    }
    """
    return page.evaluate(js)


def click_store_item(page, bip_name: str) -> str | None:
    """Select store using the real JSF commandLink from .lista-empresas.

    The HTML shows each store as:
    .lista-empresas li > a.ui-commandlink[id=...] > label

    Instead of clicking a visual container, this calls the same PrimeFaces submit
    that the anchor's onclick uses. This avoids the 5/5 partial selection issue.
    """
    print(f"  Active before selection: {get_active_store_text(page)}")

    expected_code = store_code_from_name(bip_name)

    js = """
    ([targetName, targetCode]) => {
        const normalize = (s) => String(s || '')
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ')
            .trim()
            .toUpperCase();

        const wanted = normalize(targetName);
        const code = normalize(targetCode);

        const lists = Array.from(document.querySelectorAll('.lista-empresas'));
        let anchors = [];

        for (const list of lists) {
            anchors = anchors.concat(Array.from(list.querySelectorAll('li a.ui-commandlink, li a')));
        }

        if (!anchors.length) {
            anchors = Array.from(document.querySelectorAll('a.ui-commandlink, a'));
        }

        const matches = [];

        for (const a of anchors) {
            const label = a.querySelector('label');
            const rawText = (label ? label.innerText : a.innerText || a.textContent || '').replace(/\s+/g, ' ').trim();
            const text = normalize(rawText);

            if (!text) continue;

            if (text === wanted || text.includes(wanted) || text.includes(code)) {
                matches.push({
                    id: a.id || '',
                    rawText,
                    text,
                    onclick: a.getAttribute('onclick') || '',
                    len: rawText.length
                });
            }
        }

        matches.sort((a, b) => a.len - b.len);

        if (!matches.length) {
            return { ok: false, reason: 'not_found', targetName, targetCode };
        }

        const chosen = matches[0];

        if (!chosen.id) {
            return { ok: false, reason: 'no_id', chosen };
        }

        // Most reliable path: reproduce PrimeFaces commandLink submission.
        if (window.PrimeFaces && PrimeFaces.addSubmitParam) {
            const payload = {};
            payload[chosen.id] = chosen.id;
            PrimeFaces.addSubmitParam('topBar', payload).submit('topBar');
            return { ok: true, method: 'PrimeFaces.addSubmitParam', chosen };
        }

        // Fallback: execute the onclick code exactly as defined.
        const el = document.getElementById(chosen.id);
        if (el) {
            el.click();
            return { ok: true, method: 'native_click', chosen };
        }

        return { ok: false, reason: 'element_not_found_after_match', chosen };
    }
    """

    try:
        result = page.evaluate(js, [bip_name, expected_code])
        print(f"  Store submit JS result: {result}")

        if not result or not result.get("ok"):
            return None

        # JSF submit causes a full page reload to dashboard.
        try:
            page.wait_for_load_state("load", timeout=25000)
        except Exception:
            pass

        wait_bip_idle(page, timeout=45)

        if wait_active_store(page, bip_name, timeout=45):
            chosen = result.get("chosen", {})
            return f"jsf_submit: {chosen.get('rawText')}"

        print(f"  Store submit did not confirm change. active={get_active_store_text(page)} expected={bip_name}")
        return None

    except Exception as e:
        print(f"  Store click by JSF submit failed: {e}")
        return None


def select_store(page, bip_name: str):
    page.wait_for_load_state("domcontentloaded", timeout=15000)
    wait_bip_idle(page, timeout=45)
    time.sleep(1)

    before = get_active_store_text(page)
    print(f"  Active store before: {before}")

    if active_store_matches(page, bip_name):
        print(f"  Store already active: {bip_name}")
        return

    # No novo layout do BIP360 a lista de lojas ja esta no DOM — vai direto ao click.
    active_now = open_store_dropdown(page)
    print(f"  Loja ativa atual: {active_now} | Selecionando: {bip_name}")

    last_error = None

    for attempt in range(1, 4):
        print(f"  Tentativa {attempt}/3 de selecionar loja...")

        clicked = click_store_item(page, bip_name)

        if clicked:
            print(f"  Store click result: {clicked}")

            # Aguarda o BIP360 recarregar a pagina apos o PrimeFaces submit
            try:
                page.wait_for_load_state("load", timeout=30000)
            except Exception:
                pass
            wait_bip_idle(page, timeout=45)
            time.sleep(2)

            after = get_active_store_text(page)
            print(f"  Active store after: {after}")

            if active_store_matches(page, bip_name):
                print_page_snapshot(page, f"after_select_{slug(bip_name)}")
                print(f"  Store selected and confirmed: {bip_name}")
                return

            last_error = f"Store selection not confirmed. Expected '{bip_name}', active top bar is '{after}'"
        else:
            last_error = f"Could not click store '{bip_name}'"

        save_debug(page, f"select_attempt_{attempt}_{slug(bip_name)}")
        time.sleep(2)

    save_debug(page, f"could_not_select_store_{slug(bip_name)}")
    print_page_snapshot(page, f"could_not_select_store_{slug(bip_name)}")
    raise Exception(last_error or f"Could not select store '{bip_name}'")


def go_to_report(page):
    """Vai para o relatório correto.

    Caminho confirmado manualmente:
    Financeiro → Relatórios → Venda de Produto por Operador

    No BIP360/JSF, a URL direta só funciona se for no mesmo domínio da sessão.
    Por isso tentamos primeiro a URL exata sem www; se não abrir, usamos menu.
    """
    print("  Opening report page...")

    # Tentativa 1: URL direta no mesmo domínio da sessão, conforme tela manual.
    try:
        page.goto(REPORT_URL, wait_until="load", timeout=30000)
        time.sleep(4)
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass

        body = page.locator("body").inner_text(timeout=5000)
        if "ENTRAR" not in body and ("Relatório de Ranking dos Operadores" in body or "Data Inicial" in body):
            print("  Report page opened by direct URL ✔")
            print_page_snapshot(page, "after_report_direct_url")
            return

        print("  Direct URL did not open report, trying menu...")
    except Exception as e:
        print(f"  Direct URL failed, trying menu: {e}")

    # Tentativa 2: menu real.
    try:
        page.goto("https://itfgestor.com.br/ITFGestor/dashboardPDV2.jsf", wait_until="load", timeout=30000)
        time.sleep(3)

        page.locator("text=Financeiro").first.click(timeout=10000)
        time.sleep(1.5)

        page.locator("text=Relatórios").first.click(timeout=10000)
        time.sleep(1.5)

        page.locator("text=Venda de Produto por Operador").first.click(timeout=10000)
        time.sleep(4)

        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass

        print("  Report page opened by menu ✔")
        print_page_snapshot(page, "after_report_menu")
        return

    except Exception as e:
        save_debug(page, "go_to_report_failed")
        print_page_snapshot(page, "go_to_report_failed")
        raise Exception(f"Erro ao navegar até relatório: {e}")


def set_report_dates(page, start_date: str, end_date: str):
    """Set Data Inicial and Data Final using only visible text inputs.

    PrimeFaces creates hidden/helper inputs for calendars. The old version tried to click
    the first input[type=text], which could be hidden. This version filters visible inputs
    and sets the first two visible date fields.
    """
    print("  Filling visible date fields...")

    result = page.evaluate(
        """([startDate, endDate]) => {
            const isVisible = (el) => {
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style &&
                       style.visibility !== 'hidden' &&
                       style.display !== 'none' &&
                       rect.width > 0 &&
                       rect.height > 0 &&
                       !el.disabled &&
                       !el.readOnly;
            };

            const inputs = Array.from(document.querySelectorAll('input[type="text"]'))
                .filter(isVisible);

            const dateLike = inputs.filter(input => {
                const value = input.value || '';
                const placeholder = input.getAttribute('placeholder') || '';
                const aria = input.getAttribute('aria-label') || '';
                const id = input.id || '';
                const name = input.name || '';
                const blob = `${value} ${placeholder} ${aria} ${id} ${name}`.toLowerCase();

                return blob.includes('data') ||
                       blob.includes('date') ||
                       /\d{2}\/\d{2}\/\d{4}/.test(value) ||
                       inputs.indexOf(input) <= 2;
            });

            const targets = dateLike.length >= 2 ? dateLike.slice(0, 2) : inputs.slice(0, 2);

            if (targets.length < 2) {
                return {
                    ok: false,
                    totalVisible: inputs.length,
                    totalDateLike: dateLike.length,
                    values: inputs.map(i => i.value || '')
                };
            }

            const setValue = (el, value) => {
                el.focus();
                el.value = value;
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
                el.blur();
            };

            setValue(targets[0], startDate);
            setValue(targets[1], endDate);

            return {
                ok: true,
                totalVisible: inputs.length,
                totalDateLike: dateLike.length,
                selected: targets.map(i => ({
                    id: i.id || '',
                    name: i.name || '',
                    value: i.value || '',
                    placeholder: i.getAttribute('placeholder') || ''
                }))
            };
        }""",
        [start_date, end_date]
    )

    print(f"  Date fill result: {result}")

    if not result or not result.get("ok"):
        raise Exception(f"Could not fill date fields. Result: {result}")


def click_pesquisar(page):
    print("  Clicking Pesquisar...")

    # Pelo id, quando a tela tem: com o Índice "Pessoas Atendidas" ou "Ticket
    # Médio", "text=Pesquisar" pega outro elemento e a busca nunca sai (o
    # diagnóstico de 04/10/2026 viu só o POST da troca de Índice). É o mesmo
    # botão que as vendas já acionavam (form:botaoPesquisar no POST).
    # A lista do Índice, recém-escolhida, pode ficar aberta POR CIMA do botão
    # (diagnóstico de 04/10/2026: "comboIndice_panel intercepts pointer
    # events"); aí o clique de mouse não chega. Disparar o click no próprio
    # botão aciona a busca sem tocar na lista (clicar "à força" acertaria um
    # item da lista e trocaria o Índice).
    botao = page.locator('[id="form:botaoPesquisar"]')
    if botao.count() > 0 and botao.first.is_visible():
        try:
            botao.first.click(timeout=5000)
        except Exception as e:
            print(f"  Pesquisar coberto ({type(e).__name__}); acionando o botão direto")
            botao.first.dispatch_event("click")
        return

    # Botão azul "Pesquisar" da tela.
    try:
        page.locator("text=Pesquisar").first.click(timeout=15000)
        return
    except Exception:
        pass

    clicked = page.evaluate(
        """() => {
            const els = Array.from(document.querySelectorAll('button, a, span, div'));
            const visible = (el) => {
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style && style.visibility !== 'hidden' &&
                       style.display !== 'none' &&
                       rect.width > 0 && rect.height > 0;
            };
            const found = els.find(el => visible(el) && (el.innerText || '').trim().includes('Pesquisar'));
            if (found) {
                found.click();
                return found.innerText.trim();
            }
            return null;
        }"""
    )
    if not clicked:
        raise Exception("Pesquisar button not found.")


def click_xls_export(page):
    print("  Looking for XLS export button...")

    wait_bip_idle(page, timeout=45)

    # Make sure the bottom-right XLS icon is in the viewport.
    try:
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        time.sleep(1)
    except Exception:
        pass

    # Main reliable path: click the parent <a> of the xls.png image.
    selectors = [
        'a:has(img[src*="xls"])',
        'a:has(img[src*="excel"])',
        'img[src*="xls"]',
        'img[src*="excel"]',
    ]

    last_error = None

    for selector in selectors:
        try:
            loc = page.locator(selector).last
            if loc.count() == 0:
                continue

            with page.expect_download(timeout=90000) as dl_info:
                loc.click(timeout=15000, force=True)

            download = dl_info.value
            print(f"  XLS downloaded using selector: {selector}")
            return download

        except Exception as e:
            last_error = e
            print(f"  XLS selector failed ({selector}): {e}")

    # JS fallback based on real HTML.
    try:
        with page.expect_download(timeout=90000) as dl_info:
            clicked = page.evaluate(
                """() => {
                    const imgs = Array.from(document.querySelectorAll('img[src*="xls" i], img[src*="excel" i]'));

                    for (const img of imgs) {
                        const a = img.closest('a');
                        if (!a) continue;

                        a.scrollIntoView({block: 'center', inline: 'center'});
                        img.scrollIntoView({block: 'center', inline: 'center'});

                        if (typeof a.click === 'function') {
                            a.click();
                            return {
                                ok: true,
                                method: 'a.click',
                                href: a.getAttribute('href') || '',
                                onclick: a.getAttribute('onclick') || '',
                                img: img.getAttribute('src') || ''
                            };
                        }
                    }

                    return {ok: false, reason: 'xls_img_anchor_not_found'};
                }"""
            )

            print(f"  XLS JS fallback result: {clicked}")

            if not clicked or not clicked.get("ok"):
                raise Exception(f"XLS export button not found. Result: {clicked}")

        return dl_info.value

    except Exception as e:
        last_error = e

    raise Exception(f"XLS export button/download failed. Last error: {last_error}")


def download_xls(page, store: dict, download_dir: str) -> str | None:
    start_date, end_date = get_report_date_strings(include_seconds=True)

    clean_xls_files(download_dir)

    go_to_report(page)

    active_before_report = get_active_store_text(page)
    print(f"  Active store on report page: {active_before_report}")

    if not active_store_matches(page, store["bip_name"]):
        save_debug(page, f"wrong_store_before_report_{store['key']}")
        raise Exception(
            f"Wrong active store before report. Expected={store['bip_name']} Active={active_before_report}"
        )

    print(f"  Setting dates: {start_date} → {end_date}")
    try:
        set_report_dates(page, start_date, end_date)
    except Exception:
        save_debug(page, f"date_fields_not_found_{store['key']}")
        print_page_snapshot(page, f"date_fields_not_found_{store['key']}")
        raise

    time.sleep(0.8)
    click_pesquisar(page)

    # PrimeFaces updates the result table by AJAX. Wait until loader is gone.
    wait_bip_idle(page, timeout=60)

    # Wait for a real result area and XLS button after the search.
    deadline = time.time() + 75
    table_ready = False
    last_state = None

    while time.time() < deadline:
        try:
            state = page.evaluate(
                """() => {
                    const body = document.body.innerText || '';
                    const rows = Array.from(document.querySelectorAll('table tbody tr'));
                    const nonEmptyRows = rows.filter(r => (r.innerText || '').trim().length > 0).length;
                    const hasPagination = body.includes('Página:');
                    const hasNoRecords = body.toLowerCase().includes('nenhum registro');
                    const hasXls = !!document.querySelector('img[src*="xls" i], img[src*="excel" i]');
                    const hasReportTitle = body.includes('Relatório de Ranking dos Operadores');

                    return {nonEmptyRows, hasPagination, hasNoRecords, hasXls, hasReportTitle};
                }"""
            )
            last_state = state

            if state.get("hasReportTitle") and state.get("hasXls") and (state.get("nonEmptyRows", 0) > 0 or state.get("hasNoRecords")):
                table_ready = True
                break

        except Exception:
            pass

        time.sleep(1)

    print(f"  Table ready: {table_ready} | State: {last_state}")

    if not table_ready:
        save_debug(page, f"table_not_ready_before_xls_{store['key']}")
        print_page_snapshot(page, f"table_not_ready_before_xls_{store['key']}")
        raise Exception("Result table/XLS not confirmed before export.")

    wait_bip_idle(page, timeout=30)

    print_page_snapshot(page, f"after_search_{store['key']}")

    clean_xls_files(download_dir)

    try:
        download = click_xls_export(page)
    except Exception:
        save_debug(page, f"xls_button_not_found_{store['key']}")
        print_page_snapshot(page, f"xls_button_not_found_{store['key']}")
        raise

    file_path = os.path.join(download_dir, f"{store['key']}.xls")
    download.save_as(file_path)

    if not os.path.exists(file_path) or os.path.getsize(file_path) == 0:
        raise Exception(f"Downloaded XLS is missing or empty: {file_path}")

    print(f"  Downloaded: {file_path} ({os.path.getsize(file_path)} bytes)")
    copy_xls_debug(file_path, store["key"], "operadores")
    return file_path




def download_xls_daterange(page, store: dict, download_dir: str, day_start: str, day_end: str, suffix: str = "") -> str | None:
    """Download XLS for a specific date range (used for daily historico)."""
    go_to_report(page)

    print(f"  Setting dates: {day_start} → {day_end}")
    try:
        set_report_dates(page, day_start, day_end)
    except Exception:
        save_debug(page, f"hist_date_fields_{store['key']}{suffix}")
        raise

    time.sleep(0.5)
    click_pesquisar(page)

    wait_bip_idle(page, timeout=45)

    # Check if there are results
    state = page.evaluate("""() => {
        const body = document.body.innerText || '';
        const hasXls = !!document.querySelector('img[src*="xls" i]');
        const hasNoRecords = body.toLowerCase().includes('nenhum registro');
        return {hasXls, hasNoRecords};
    }""")

    if state.get("hasNoRecords") and not state.get("hasXls"):
        print(f"  ↷ Sem vendas neste dia")
        return None

    try:
        download = click_xls_export(page)
    except Exception:
        print(f"  ⚠️ XLS não encontrado para {day_start}")
        return None

    file_path = os.path.join(download_dir, f"{store['key']}{suffix}.xls")
    download.save_as(file_path)
    return file_path


# ── Atendimentos por operador (índice "Pessoas Atendidas") ────────────────────
# Base do % de uso do Totem no sistema novo (gatilho da supermeta a partir de
# out/2026). Só vai para o banco: a planilha não muda. É o MESMO relatório do
# ranking, trocando o seletor "Índice" (docs/bip360-integration-guide.md 9.1):
#   - trocar o Índice NÃO refaz a busca: é obrigatório clicar em Pesquisar;
#   - sem isso o export sai com o cabeçalho novo e valores vazios — por isso o
#     parser recusa coluna de pessoas vazia em vez de gravar zero.

ROTULO_INDICE_PESSOAS = "Pessoas Atendidas"


def selecionar_indice(page, rotulo: str) -> None:
    """Escolhe o item do seletor "Índice" (PrimeFaces selectOneMenu) cujo texto
    contém `rotulo`. Levanta exceção se não achar ou se a escolha não pegar."""
    alvo = page.evaluate(
        r"""(rotulo) => {
            const norm = (t) => (t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
            for (const sel of document.querySelectorAll('select')) {
                const opt = Array.from(sel.options).find(o => norm(o.text).includes(norm(rotulo)));
                if (opt) return {id: sel.id, value: opt.value, text: opt.text.trim()};
            }
            return null;
        }""",
        rotulo,
    )
    if not alvo:
        raise Exception(f'Seletor "Índice" com a opção "{rotulo}" não encontrado na tela.')
    _escolher_opcao(page, alvo)


def selecionar_no_campo(page, campo: str, opcao: str) -> None:
    """Escolhe `opcao` no seletor (PrimeFaces selectOneMenu) do campo cujo
    rótulo é `campo` — "Tipo Venda", "Variável"... Pelo rótulo, e não pela
    primeira lista que tiver a opção: "Totem" pode existir em outras listas."""
    alvo = page.evaluate(
        r"""([campo, opcao]) => {
            const norm = (t) => (t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
            const rotulos = Array.from(document.querySelectorAll('label, span, div'))
                .filter(el => el.children.length === 0 && norm(el.innerText).replace(/\s*\*$/, '') === norm(campo));
            for (const rot of rotulos) {
                let caixa = rot.parentElement;
                for (let i = 0; i < 4 && caixa; i++, caixa = caixa.parentElement) {
                    const sel = caixa.querySelector('select');
                    if (!sel) continue;
                    const opt = Array.from(sel.options).find(o => norm(o.text) === norm(opcao))
                             || Array.from(sel.options).find(o => norm(o.text).includes(norm(opcao)));
                    if (opt) return {id: sel.id, value: opt.value, text: opt.text.trim()};
                    break;
                }
            }
            return null;
        }""",
        [campo, opcao],
    )
    if not alvo:
        raise Exception(f'Campo "{campo}" com a opção "{opcao}" não encontrado na tela.')
    _escolher_opcao(page, alvo)


def _escolher_opcao(page, alvo: dict) -> None:
    """Abre o selectOneMenu e clica no item; se não der, troca o select oculto.
    Confere que a escolha pegou."""
    container = alvo["id"][:-len("_input")] if alvo["id"].endswith("_input") else alvo["id"]
    escolhido = False
    try:
        page.locator(f'[id="{container}"]').click(timeout=10000)
        page.locator(f'[id="{container}_panel"] li[data-label="{alvo["text"]}"]').click(timeout=10000)
        escolhido = True
    except Exception as e:
        print(f"  ⚠️ Índice pelo menu falhou ({e}); tentando pelo select oculto")
    if not escolhido:
        page.select_option(f'[id="{alvo["id"]}"]', alvo["value"])
        page.evaluate(
            """(id) => {
                const el = document.getElementById(id);
                el.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            alvo["id"],
        )
    wait_bip_idle(page, timeout=30)

    atual = page.evaluate(
        """(id) => {
            const el = document.getElementById(id);
            return el && el.selectedIndex >= 0 ? el.options[el.selectedIndex].text.trim() : null;
        }""",
        alvo["id"],
    )
    if atual != alvo["text"]:
        raise Exception(f'Seleção não mudou: esperado "{alvo["text"]}", está "{atual}".')
    print(f"  Selecionado: {atual}")


# ── Uso do Totem pelo Relatório de Venda (04/10/2026) ──────────────────────────
# Financeiro › Relatório de Venda, Tipo Faturamento, Variável "Qtd. Pessoas
# Atendidas", Agrupamento Diário: uma linha por franquia e uma coluna por dia.
# Sem filtro dá os clientes da loja (= "pessoas" dos indicadores, conferido
# SJP 1 01–02/10/2026: 126 e 111); com Tipo Venda = Totem, os do Totem.
# Substitui o ranking com o Índice "Pessoas Atendidas", que respondia
# "nenhum registro" para o coletor.

RELATORIO_VENDA_URL = "https://itfgestor.com.br/ITFGestor/finRelVendaPDV2.jsf"


def ler_pessoas_por_dia(page, store: dict, dias: list[str], tipo_venda: str | None) -> dict[str, int]:
    """Clientes atendidos por dia ("dd/mm/aaaa" → pessoas) da loja ativa, de
    min(dias) a max(dias). `tipo_venda`: None = todos, "Totem" = só o Totem."""
    ordenados = sorted(dias, key=lambda d: d[6:10] + d[3:5] + d[0:2])
    page.goto(RELATORIO_VENDA_URL, wait_until="load", timeout=30000)
    wait_bip_idle(page, timeout=45)
    selecionar_no_campo(page, "Variável", "Qtd. Pessoas Atendidas")
    selecionar_no_campo(page, "Agrupamento", "Diário")
    if tipo_venda:
        selecionar_no_campo(page, "Tipo Venda", tipo_venda)
    set_report_dates(page, f"{ordenados[0]} 00:00", f"{ordenados[-1]} 23:59")
    time.sleep(0.5)
    click_pesquisar(page)
    wait_bip_idle(page, timeout=45)

    tabela: dict = {}
    deadline = time.time() + 75
    while time.time() < deadline:
        tabela = page.evaluate(r"""() => {
            const body = (document.body.innerText || '').toLowerCase();
            for (const t of document.querySelectorAll('table')) {
                const cab = Array.from(t.querySelectorAll('thead th')).map(th => (th.innerText || '').trim());
                if (!cab.some(c => /^\d{2}\/\d{2}\/\d{4}/.test(c))) continue;
                const linhas = Array.from(t.querySelectorAll('tbody tr'))
                    .map(tr => Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || '').trim()))
                    .filter(l => l.length === cab.length);
                return {cab, linhas, nenhum: false};
            }
            return {cab: [], linhas: [], nenhum: body.includes('nenhum registro')};
        }""")
        if tabela.get("cab") or tabela.get("nenhum"):
            break
        time.sleep(1)
    rotulo = tipo_venda or "todos"
    print(f"  Relatório de Venda ({rotulo}) {ordenados[0]}–{ordenados[-1]}: "
          f"{len(tabela.get('linhas') or [])} linha(s), nenhum_registro={tabela.get('nenhum')}")
    if not tabela.get("cab"):
        if tabela.get("nenhum"):
            return {}
        save_debug(page, f"relatorio_venda_{store['key']}_{rotulo}")
        print_page_snapshot(page, f"relatorio_venda_{store['key']}_{rotulo}")
        raise Exception(f"Relatório de Venda ({rotulo}) não ficou pronto.")

    cab, linhas = tabela["cab"], tabela["linhas"]
    i_franquia = next((i for i, c in enumerate(cab) if normalize(c).strip() == "franquia"), None)
    dados = [l for l in linhas if i_franquia is not None and normalize(l[i_franquia]).strip()]
    if len(dados) != 1:
        raise Exception(f"Relatório de Venda ({rotulo}): esperada 1 franquia, vieram {len(dados)}.")
    linha = dados[0]
    mesma = lambda t: re.sub(r"\s+", " ", normalize(t)).strip()
    if mesma(linha[i_franquia]) != mesma(store["bip_name"]):
        raise Exception(
            f"Relatório de Venda ({rotulo}) é de \"{linha[i_franquia]}\", esperado \"{store['bip_name']}\"."
        )
    resultado: dict[str, int] = {}
    for i, c in enumerate(cab):
        m = re.match(r"^(\d{2}/\d{2}/\d{4})", c)
        if not m:
            continue
        bruto = linha[i]
        texto = re.sub(r"[^0-9,.-]", "", bruto).replace(".", "").replace(",", ".")
        valor = float(texto) if texto else 0.0
        if valor < 0 or valor != int(valor):
            raise Exception(f'Pessoas inválido em {m.group(1)} ({rotulo}): {bruto!r}.')
        resultado[m.group(1)] = int(valor)
    return resultado


def coletar_totem(page, store: dict, cliente, dias: list[str]) -> None:
    """Clientes da loja e do Totem nos `dias`, para o banco (% de uso do Totem).
    Uma busca por mês: em 04/10/2026 a busca de 27/09 a 03/10 trouxe só os
    dias de outubro."""
    totais: dict[str, int] = {}
    totem: dict[str, int] = {}
    for mes in sorted({d[3:10] for d in dias}):
        do_mes = [d for d in dias if d[3:10] == mes]
        totais.update(ler_pessoas_por_dia(page, store, do_mes, None))
        totem.update(ler_pessoas_por_dia(page, store, do_mes, "Totem"))
    com_venda = [d for d in dias if totais.get(d, 0) > 0]
    # O filtro que não pega devolve o total de novo: 100% em todo dia seria
    # Totem liberado por engano.
    if com_venda and all(totem.get(d, 0) == totais[d] for d in com_venda):
        raise Exception(f"Filtro Totem não aplicado: os números são iguais ao total em {com_venda}.")
    for d in dias:
        cliente.enviar_totem(store["key"], d, totem.get(d, 0), totais.get(d, 0))


def download_indice_dia(page, store: dict, download_dir: str, day_start: str,
                        day_end: str, rotulo_indice: str, suffix: str = "") -> str | None:
    """Exporta o ranking de UM dia com o Índice `rotulo_indice` ("Pessoas
    Atendidas", "Valor"). None = "nenhum registro" (dia sem venda)."""
    go_to_report(page)
    # O Índice ANTES das datas: trocá-lo re-renderiza o formulário e as datas
    # voltam ao padrão.
    selecionar_indice(page, rotulo_indice)
    set_report_dates(page, day_start, day_end)
    time.sleep(0.5)
    click_pesquisar(page)  # obrigatório depois de trocar o Índice
    wait_bip_idle(page, timeout=45)

    # Como em download_xls: a tabela demora a vir depois do Pesquisar, e com
    # este Índice o export é XLSX (ícone pode ser "excel"). Em 04/10/2026 uma
    # olhada só, logo após o Pesquisar, via a tabela vazia — "sem venda" errado.
    deadline = time.time() + 75
    state: dict = {}
    while time.time() < deadline:
        state = page.evaluate("""() => {
            const body = document.body.innerText || '';
            const valor = (id) => { const el = document.getElementById(id); return el ? el.value : null; };
            const linhas = Array.from(document.querySelectorAll('table tbody tr'))
                .map(r => (r.innerText || '').trim())
                .filter(t => t.length > 0 && !/nenhum registro/i.test(t)).length;
            return {
                linhas,
                hasXls: !!document.querySelector('img[src*="xls" i], img[src*="excel" i]'),
                hasNoRecords: body.toLowerCase().includes('nenhum registro'),
                inicio: valor('form:inputDataInicial_input'),
                fim: valor('form:inputDataFinal_input'),
            };
        }""")
        if state.get("hasXls") and state.get("linhas", 0) > 0:
            break
        time.sleep(1)
    print(f"  {rotulo_indice}: busca de {state.get('inicio')!r} a {state.get('fim')!r} | "
          f"linhas={state.get('linhas')} xls={state.get('hasXls')} "
          f"nenhum_registro={state.get('hasNoRecords')}")
    if state.get("inicio") is not None and str(state["inicio"])[:10] != day_start[:10]:
        raise Exception(
            f"Busca de {rotulo_indice} saiu com a data {state['inicio']!r}, esperado {day_start[:10]}."
        )
    if not (state.get("hasXls") and state.get("linhas", 0) > 0):
        save_debug(page, f"{slug(rotulo_indice)}_sem_tabela_{store['key']}{suffix}")
        print_page_snapshot(page, f"{slug(rotulo_indice)}_sem_tabela_{store['key']}{suffix}")
        if state.get("hasNoRecords"):
            return None  # o banco recusa lista vazia em dia com venda; tenta de novo amanhã
        raise Exception(f"Tabela de {rotulo_indice} não ficou pronta: {state}")

    download = click_xls_export(page)
    file_path = os.path.join(download_dir, f"{store['key']}{suffix}_{slug(rotulo_indice)}.xls")
    download.save_as(file_path)
    if not os.path.exists(file_path) or os.path.getsize(file_path) == 0:
        raise Exception(f"XLS de {rotulo_indice} vazio: {file_path}")
    return file_path


def parse_atendimentos_xls(file_path: str) -> dict[str, int]:
    """Operador → pessoas atendidas. Recusa (exceção) arquivo sem a coluna de
    pessoas ou com ela vazia: é o sintoma de exportar sem clicar em Pesquisar."""
    wb = open_workbook_smart(file_path)
    ws = wb.sheets()[0]

    header_row = col_op = col_pessoas = None
    for r in range(min(12, ws.nrows)):
        vals = [normalize(str(ws.cell_value(r, c))).strip() for c in range(ws.ncols)]
        for c, val in enumerate(vals):
            if val == "operador":
                col_op = c
            if "pessoas" in val:
                col_pessoas = c
        if col_op is not None and col_pessoas is not None:
            header_row = r
            break
        col_op = col_pessoas = None
    if header_row is None:
        raise Exception(f"Cabeçalho Operador/Pessoas não encontrado em {file_path}.")

    resultado: dict[str, int] = {}
    vazias = 0
    for r in range(header_row + 1, ws.nrows):
        nome_bruto = str(ws.cell_value(r, col_op)).strip()
        # Linha de totais ("Total" ou "Totais") não é operador.
        if not nome_bruto or re.match(r"^tota(l|is)\b", normalize(nome_bruto).strip()):
            continue
        bruto = ws.cell_value(r, col_pessoas)
        if bruto in ("", None):
            vazias += 1
            continue
        if isinstance(bruto, (int, float)):
            pessoas = float(bruto)
        else:
            texto = re.sub(r"[^0-9,.-]", "", str(bruto)).replace(".", "").replace(",", ".")
            pessoas = float(texto or "nan")
        if pessoas != pessoas or pessoas < 0 or pessoas != int(pessoas):
            raise Exception(f'Pessoas inválido para "{nome_bruto}": {bruto!r} em {file_path}.')
        nome = normalize_operator_name(nome_bruto)
        resultado[nome] = resultado.get(nome, 0) + int(pessoas)

    if vazias and not resultado:
        raise Exception(
            f"Coluna de pessoas vazia em {vazias} linha(s) de {file_path} — "
            "export sem Pesquisar depois de trocar o Índice?"
        )
    return resultado


def parse_valor_xls(file_path: str) -> dict[str, float]:
    """Operador → receita (R$) do dia: o Índice "Valor" vem por produto e soma
    por operador. Recusa arquivo sem a coluna ou com ela vazia, como o de pessoas."""
    wb = open_workbook_smart(file_path)
    ws = wb.sheets()[0]

    header_row = col_op = col_valor = None
    for r in range(min(12, ws.nrows)):
        vals = [normalize(str(ws.cell_value(r, c))).strip() for c in range(ws.ncols)]
        if "operador" in vals and "valor" in vals:
            header_row, col_op, col_valor = r, vals.index("operador"), vals.index("valor")
            break
    if header_row is None:
        raise Exception(f"Cabeçalho Operador/Valor não encontrado em {file_path}.")

    resultado: dict[str, float] = {}
    vazias = 0
    for r in range(header_row + 1, ws.nrows):
        nome_bruto = str(ws.cell_value(r, col_op)).strip()
        if not nome_bruto or re.match(r"^tota(l|is)\b", normalize(nome_bruto).strip()):
            continue
        bruto = ws.cell_value(r, col_valor)
        if bruto in ("", None):
            vazias += 1
            continue
        if isinstance(bruto, (int, float)):
            valor = float(bruto)
        else:
            texto = re.sub(r"[^0-9,.-]", "", str(bruto)).replace(".", "").replace(",", ".")
            valor = float(texto or "nan")
        if valor != valor or valor < 0:
            raise Exception(f'Valor inválido para "{nome_bruto}": {bruto!r} em {file_path}.')
        nome = normalize_operator_name(nome_bruto)
        resultado[nome] = resultado.get(nome, 0.0) + valor

    if vazias and not resultado:
        raise Exception(
            f"Coluna de valor vazia em {vazias} linha(s) de {file_path} — "
            "export sem Pesquisar depois de trocar o Índice?"
        )
    return {nome: round(v, 2) for nome, v in resultado.items()}


# Receita e clientes por operador (ticket médio por operador no painel). Duas
# buscas por dia e loja: no máximo este tanto de dias por loja numa execução,
# os mais recentes primeiro — o resto fica para a seguinte (o banco diz o que
# falta), sem estourar o tempo do job.
MAX_DIAS_OPERADORES = 3


def enviar_valor_por_produto(cliente, store: dict, dia: str, arquivo_valor: str | None,
                             receita_do_dia: float | None = None) -> bool:
    """Manda ao banco as linhas operador + produto + valor do arquivo do Índice
    "Valor" (o mesmo da receita por operador). É a base para achar a venda a
    preço simbólico (R$ 0,01 / R$ 0,02 — voucher; André, 04/12/2026).

    Nunca derruba a coleta: falha vira aviso, o dia fica sem "valor_produto"
    no banco e a próxima execução tenta de novo. O aviso não mostra valor de
    venda (repositório público)."""
    try:
        linhas = (ler_valor_por_produto(open_workbook_smart(arquivo_valor).sheets()[0])
                  if arquivo_valor else [])
        # As duas leituras do mesmo arquivo têm de dar a mesma receita: se não
        # derem, esta leitura perdeu ou dobrou linha e o dia não é gravado.
        if receita_do_dia is not None and abs(sum(l.valor for l in linhas) - receita_do_dia) > 0.005:
            raise Exception("a soma por produto não bate com a receita por operador do mesmo arquivo")
    except Exception as e:
        print(f"  ⚠️ [banco] valor por produto {store['key']} {dia} não lido: {e} — tenta de novo amanhã")
        return False
    return cliente.enviar_valor_produto(store["key"], dia, [l.para_o_banco() for l in linhas])


# Dias que já têm operadores no banco e ainda não têm o valor por produto: uma
# busca por dia e loja (só o Índice Valor), no máximo este tanto por execução.
MAX_DIAS_VALOR_PRODUTO = 2


def coletar_valor_produto(page, store: dict, cliente, dias: list[str], download_dir: str) -> None:
    """Valor por produto dos dias em `dias`, os mais recentes primeiro."""
    def chave(d: str) -> str:
        return d[6:10] + d[3:5] + d[0:2]

    for d in sorted(dias, key=chave, reverse=True)[:MAX_DIAS_VALOR_PRODUTO]:
        arquivo_valor = download_indice_dia(page, store, download_dir, f"{d} 00:00:00",
                                            f"{d} 23:59:59", "Valor",
                                            "_vp" + d[:5].replace("/", ""))
        enviar_valor_por_produto(cliente, store, d, arquivo_valor)


def coletar_operadores(page, store: dict, cliente, dias: list[str], download_dir: str) -> list[str]:
    """Clientes (Índice Pessoas Atendidas) e receita (Índice Valor) de cada
    operador em cada dia, para o banco. Do mesmo arquivo do Valor sai o valor
    por produto. Devolve os dias em que o valor por produto foi gravado."""
    def chave(d: str) -> str:
        return d[6:10] + d[3:5] + d[0:2]

    com_valor_produto: list[str] = []
    for d in sorted(dias, key=chave, reverse=True)[:MAX_DIAS_OPERADORES]:
        ini, fim = f"{d} 00:00:00", f"{d} 23:59:59"
        sufixo = "_" + d[:5].replace("/", "")
        arquivo_pessoas = download_indice_dia(page, store, download_dir, ini, fim,
                                              ROTULO_INDICE_PESSOAS, sufixo)
        arquivo_valor = download_indice_dia(page, store, download_dir, ini, fim, "Valor", sufixo)
        if (arquivo_pessoas is None) != (arquivo_valor is None):
            raise Exception(f"{d}: um Índice veio vazio e o outro não "
                            f"(pessoas={arquivo_pessoas}, valor={arquivo_valor}).")
        pessoas = parse_atendimentos_xls(arquivo_pessoas) if arquivo_pessoas else {}
        receita = parse_valor_xls(arquivo_valor) if arquivo_valor else {}
        operadores = [
            {"nome": nome, "pessoas": int(pessoas.get(nome, 0)),
             "receita": float(receita.get(nome, 0.0))}
            for nome in sorted(set(pessoas) | set(receita))
        ]
        print(f"  Operadores {d}: {len(operadores)} operador(es), "
              f"{sum(pessoas.values())} cliente(s), R$ {sum(receita.values()):.2f}")
        cliente.enviar_operadores(store["key"], d, operadores)
        if enviar_valor_por_produto(cliente, store, d, arquivo_valor, sum(receita.values())):
            com_valor_produto.append(d)
    return com_valor_produto


def go_to_tm_report(page):
    """Open Ticket Médio Diário report."""
    print("  Opening Ticket Médio Diário report...")

    try:
        page.goto(TM_REPORT_URL, wait_until="load", timeout=30000)
        time.sleep(4)
        wait_bip_idle(page, timeout=45)

        body = page.locator("body").inner_text(timeout=5000)
        if "Relatório de Ticket Médio Diário" in body or "Ticket Médio Líquido" in body:
            print("  TM report page opened by direct URL ✔")
            print_page_snapshot(page, "after_tm_report_direct_url")
            return

        print("  TM direct URL did not open report, trying menu...")
    except Exception as e:
        print(f"  TM direct URL failed, trying menu: {e}")

    try:
        page.goto("https://itfgestor.com.br/ITFGestor/dashboardPDV2.jsf", wait_until="load", timeout=30000)
        wait_bip_idle(page, timeout=45)
        time.sleep(2)

        page.locator("text=Financeiro").first.click(timeout=10000)
        time.sleep(1.2)
        page.locator("text=Relatórios").first.click(timeout=10000)
        time.sleep(1.2)
        page.locator("text=Ticket Médio Diário").first.click(timeout=10000)
        time.sleep(4)

        wait_bip_idle(page, timeout=45)
        print("  TM report page opened by menu ✔")
        print_page_snapshot(page, "after_tm_report_menu")
        return

    except Exception as e:
        save_debug(page, "go_to_tm_report_failed")
        print_page_snapshot(page, "go_to_tm_report_failed")
        raise Exception(f"Erro ao navegar até relatório de Ticket Médio Diário: {e}")


def set_tm_report_dates(page, start_date: str, end_date: str):
    """Set TM report dates. This report usually uses dd/mm/yyyy HH:MM."""
    print("  Filling TM date fields...")

    result = page.evaluate(
        """([startDate, endDate]) => {
            const isVisible = (el) => {
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style &&
                       style.visibility !== 'hidden' &&
                       style.display !== 'none' &&
                       rect.width > 0 &&
                       rect.height > 0 &&
                       !el.disabled &&
                       !el.readOnly;
            };

            const inputs = Array.from(document.querySelectorAll('input[type="text"]')).filter(isVisible);
            const dateLike = inputs.filter(input => {
                const value = input.value || '';
                const id = input.id || '';
                const name = input.name || '';
                const blob = `${value} ${id} ${name}`.toLowerCase();
                return blob.includes('data') || blob.includes('date') || /\\d{2}\\/\\d{2}\\/\\d{4}/.test(value);
            });

            const targets = dateLike.length >= 2 ? dateLike.slice(0, 2) : inputs.slice(0, 2);

            if (targets.length < 2) {
                return { ok:false, visible: inputs.length, dateLike: dateLike.length };
            }

            const setValue = (el, value) => {
                el.focus();
                el.value = value;
                el.dispatchEvent(new Event('input', { bubbles:true }));
                el.dispatchEvent(new Event('change', { bubbles:true }));
                el.blur();
            };

            setValue(targets[0], startDate);
            setValue(targets[1], endDate);

            return {
                ok:true,
                selected: targets.map(i => ({id:i.id || '', name:i.name || '', value:i.value || ''}))
            };
        }""",
        [start_date, end_date]
    )

    print(f"  TM date fill result: {result}")

    if not result or not result.get("ok"):
        raise Exception(f"Could not fill TM date fields. Result: {result}")


def wait_tm_table_ready(page):
    """Wait until the TM table/footer is loaded."""
    wait_bip_idle(page, timeout=60)

    deadline = time.time() + 60
    while time.time() < deadline:
        try:
            state = page.evaluate(
                """() => {
                    const body = document.body.innerText || '';
                    const hasTotals = body.includes('Totais');
                    const hasTicket = body.includes('Ticket Médio Líquido');
                    const hasXls = !!document.querySelector('img[src*="xls" i], img[src*="excel" i]');
                    return {hasTotals, hasTicket, hasXls};
                }"""
            )
            if state.get("hasTotals") and state.get("hasTicket"):
                return True
            if state.get("hasXls") and state.get("hasTicket"):
                return True
        except Exception:
            pass
        time.sleep(1)

    return False


def download_tm_xls(page, store: dict, download_dir: str) -> str:
    """Download Ticket Médio Diário XLS for the selected store."""
    # Ticket Médio Diário usa minuto, sem segundos, conforme tela do BIP360.
    start_date, end_date = get_report_date_strings(include_seconds=False)

    go_to_tm_report(page)

    print(f"  Setting TM dates: {start_date} → {end_date}")
    try:
        set_tm_report_dates(page, start_date, end_date)
    except Exception:
        save_debug(page, f"tm_date_fields_not_found_{store['key']}")
        print_page_snapshot(page, f"tm_date_fields_not_found_{store['key']}")
        raise

    time.sleep(0.8)
    click_pesquisar(page)

    table_ready = wait_tm_table_ready(page)
    if not table_ready:
        print("  ⚠️ TM table not fully confirmed; trying XLS anyway.")

    print_page_snapshot(page, f"after_tm_search_{store['key']}")

    try:
        download = click_xls_export(page)
    except Exception:
        save_debug(page, f"tm_xls_button_not_found_{store['key']}")
        print_page_snapshot(page, f"tm_xls_button_not_found_{store['key']}")
        raise

    file_path = os.path.join(download_dir, f"{store['key']}_tm.xls")
    download.save_as(file_path)
    print(f"  TM downloaded: {file_path}")
    return file_path


def parse_ticket_medio_xls(file_path: str) -> float:
    """Parse Ticket Médio Líquido from the Totais row of Ticket Médio Diário XLS.

    Expected columns in report:
    Data | Pessoas Atendidas | Ticket Médio Líquido (R$) | Venda em Itens | Ticket Médio por Produto | Receitas...
    We locate the column by header and then read the row containing 'Totais'.
    """
    wb = open_workbook_smart(file_path)
    ws = wb.sheets()[0]

    header_row = None
    col_tm = None

    for r in range(min(12, ws.nrows)):
        vals = [str(ws.cell_value(r, c)).strip().lower() for c in range(ws.ncols)]
        for c, val in enumerate(vals):
            if "ticket" in val and "médio" in val and "líquido" in val:
                col_tm = c
                header_row = r
                break
            # fallback without accents
            if "ticket" in val and "medio" in val and "liquido" in val:
                col_tm = c
                header_row = r
                break
        if col_tm is not None:
            break

    # Fallback from screen: Ticket Médio Líquido is the third data column, index 2.
    if col_tm is None:
        col_tm = 2

    total_row = None
    for r in range(ws.nrows):
        row_text = " ".join(str(ws.cell_value(r, c)).strip().lower() for c in range(ws.ncols))
        if "totais" in row_text or "total" in row_text:
            total_row = r

    if total_row is None:
        # fallback: last non-empty row
        for r in range(ws.nrows - 1, -1, -1):
            if any(str(ws.cell_value(r, c)).strip() for c in range(ws.ncols)):
                total_row = r
                break

    if total_row is None:
        raise Exception("Could not locate Totais row in TM XLS.")

    raw = ws.cell_value(total_row, col_tm)

    if isinstance(raw, (int, float)):
        return float(raw)

    s = str(raw or "").strip()
    s = re.sub(r"[^0-9,.-]", "", s)
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    return float(s or 0)



def normalize_operator_name(name: str) -> str:
    name = str(name or "").strip()
    name = re.sub(r"\s+", " ", name)
    return name or "Operador"


def parse_xls_by_operator(file_path: str, store_key: str = "",
                          linhas: list[dict] | None = None) -> tuple[dict, dict]:
    """Parse Venda de Produto por Operador XLS.

    `linhas`, se informada, recebe TODAS as linhas do relatório (operador,
    produto, quantidade), classificadas ou não — o banco do sistema novo
    classifica pelas regras cadastradas. Linha repetida no mesmo XLS entra uma
    vez só, pelo mesmo critério do total abaixo.

    Returns:
      totals: {shake, chantilly, agua, milk}
      operators: {
        "OPERADOR": {shake, chantilly, agua, milk, total}
      }

    Blindagem:
      - loga linha a linha para DEBUG_STORES;
      - salva CSV de diagnóstico;
      - evita linhas idênticas duplicadas dentro do mesmo XLS.
    """
    totals = {"shake": 0, "chantilly": 0, "agua": 0, "milk": 0, "canecake": 0}
    operators = {}
    debug_rows = []
    seen_rows = set()
    vistas_linhas = set()
    skipped_duplicates = 0
    parse_errors = 0

    wb = open_workbook_smart(file_path)
    ws = wb.sheets()[0]

    print(f"  XLS info: sheet={ws.name!r}, rows={ws.nrows}, cols={ws.ncols}")

    header_row = None
    col_operador = None
    col_produto = None
    col_quantidade = None

    # Locate headers flexibly.
    for r in range(min(20, ws.nrows)):
        row_vals = [str(ws.cell_value(r, c)).strip().lower() for c in range(ws.ncols)]

        for c, val in enumerate(row_vals):
            val_norm = (
                val.replace("á", "a").replace("à", "a").replace("ã", "a")
                   .replace("é", "e").replace("ê", "e")
                   .replace("í", "i")
                   .replace("ó", "o").replace("ô", "o").replace("õ", "o")
                   .replace("ú", "u")
                   .replace("ç", "c")
            )

            if val_norm == "operador" or "operador" in val_norm:
                col_operador = c
            if val_norm == "produto" or "produto" in val_norm:
                col_produto = c

            # Relatório confirmado: Rank | Operador | Produto | Quantidade.
            # Usa a coluna cujo cabeçalho é exatamente "Quantidade" ou "Qtd".
            if val_norm in ("quantidade", "qtd"):
                col_quantidade = c

        if col_operador is not None and col_produto is not None and col_quantidade is not None:
            header_row = r
            break

    # Fallback based on screen/report structure:
    # Rank | Operador | Produto | Quantidade
    if col_operador is None:
        col_operador = 1
    if col_produto is None:
        col_produto = 2
    if col_quantidade is None:
        col_quantidade = 3

    print(
        f"  XLS columns: header_row={header_row}, "
        f"operador={col_operador}, produto={col_produto}, quantidade={col_quantidade}"
    )

    start_row = (header_row + 1) if header_row is not None else 1

    for r in range(start_row, ws.nrows):
        try:
            operador = normalize_operator_name(ws.cell_value(r, col_operador))
            produto = str(ws.cell_value(r, col_produto)).strip()

            if not produto or produto.lower() in ("produto", "total", "totais"):
                continue

            raw_qty = ws.cell_value(r, col_quantidade)
            qty = parse_qty_cell(raw_qty)

            if qty <= 0:
                continue

            if linhas is not None:
                chave_linha = (operador.strip().lower(), produto.strip().lower(), round(float(qty), 4))
                if chave_linha not in vistas_linhas:
                    vistas_linhas.add(chave_linha)
                    linhas.append({"operador": operador, "produto": produto,
                                   "quantidade": round(float(qty), 3)})

            cat = classify(produto)

            used = bool(cat)
            debug_rows.append({
                "row": r + 1,
                "operador": operador,
                "produto": produto,
                "quantidade": qty,
                "categoria": cat or "",
                "used": used,
            })

            if not cat:
                continue

            # Evita contar a mesma linha do mesmo XLS duas vezes se o arquivo vier com duplicidade interna.
            # A chave inclui linha lógica completa.
            row_key = (
                operador.strip().lower(),
                produto.strip().lower(),
                round(float(qty), 4),
                cat,
            )

            if row_key in seen_rows:
                skipped_duplicates += 1
                print(f"  ⚠️ Duplicate XLS row skipped: {operador} | {produto} | {qty} | {cat}")
                continue

            seen_rows.add(row_key)

            if operador not in operators:
                operators[operador] = {"shake": 0, "chantilly": 0, "agua": 0, "milk": 0, "canecake": 0, "total": 0}

            operators[operador][cat] += qty
            operators[operador]["total"] += qty
            totals[cat] += qty

        except Exception as e:
            parse_errors += 1
            print(f"  ⚠️ Parse row error at Excel row {r + 1}: {e}")
            continue

    totals = {k: int(round(v)) for k, v in totals.items()}

    for op in operators:
        for cat in ["shake", "chantilly", "agua", "milk", "total"]:
            operators[op][cat] = int(round(operators[op].get(cat, 0) or 0))

    if skipped_duplicates:
        print(f"  ⚠️ Duplicate XLS rows skipped: {skipped_duplicates}")

    if parse_errors:
        print(f"  ⚠️ Parse row errors: {parse_errors}")

    write_operator_parse_debug(store_key, debug_rows)

    if is_debug_store(store_key):
        print_operator_category_summary(store_key, operators)

    return totals, operators



def clean_int_for_sheet(value):
    """Return clean integer for Google Sheets, avoiding apostrophe/text values."""
    try:
        if value is None:
            return 0
        if isinstance(value, str):
            value = value.strip().replace("'", "").replace(".", "").replace(",", ".")
        return int(round(float(value or 0)))
    except Exception:
        return 0



def canon_month_key(value: str) -> str:
    """Normalize month keys so 'abr-2026' and 'abr.-2026' are treated as the same."""
    s = str(value or "").strip().lower()
    s = (
        s.replace(".", "")
         .replace(" ", "")
         .replace("ç", "c")
         .replace("á", "a").replace("à", "a").replace("ã", "a")
         .replace("é", "e").replace("ê", "e")
         .replace("í", "i")
         .replace("ó", "o").replace("ô", "o").replace("õ", "o")
         .replace("ú", "u")
    )
    return s


def canon_store_key(value: str) -> str:
    """Normalize store keys for comparisons."""
    return str(value or "").strip().lower().replace(" ", "")


def update_operadores(ws_op, store_key: str, operators: dict):
    """Rewrite rows for current month + store in 'Metas Operador suporte'.

    Sheet columns:
      A Mês | B Loja | C Operador | D Água | E Chantilly | F Shake Mix | G Milk Shake | H Total
    """
    report_month, report_year = get_report_month_info()
    month_key = f"{MESES_PT[report_month]}-{report_year}"

    header = ["Mês", "Loja", "Operador", "Água", "Chantilly", "Shake Mix", "Milk Shake", "Total"]

    existing = ws_op.get_all_values()

    # Keep rows that are not the current month/store.
    kept = []
    if existing:
        data_rows = existing[1:] if existing[0] else existing
        for row in data_rows:
            row = row + [""] * (8 - len(row))
            if not row[0] and not row[1] and not row[2]:
                continue
            # Remove any existing rows for the same month + store before rewriting.
            # This also removes rows formatted by Google Sheets as "abr.-2026".
            if canon_month_key(row[0]) == canon_month_key(month_key) and canon_store_key(row[1]) == canon_store_key(store_key):
                continue
            # IMPORTANTE:
            # get_all_values() sempre retorna texto. Se regravarmos essas linhas como vieram,
            # as colunas numéricas D:H voltam como texto/apóstrofo no Google Sheets.
            # Por isso, ao preservar linhas de outras lojas, reconvertemos D:H para int.
            kept.append([
                str(row[0]).strip(),
                str(row[1]).strip(),
                str(row[2]).strip(),
                clean_int_for_sheet(row[3]),
                clean_int_for_sheet(row[4]),
                clean_int_for_sheet(row[5]),
                clean_int_for_sheet(row[6]),
                clean_int_for_sheet(row[7]),
            ])

    new_rows = []
    for operador, vals in sorted(operators.items(), key=lambda kv: kv[1].get("total", 0), reverse=True):
        new_rows.append([
            month_key,
            store_key,
            operador,
            clean_int_for_sheet(vals.get("agua", 0)),
            clean_int_for_sheet(vals.get("chantilly", 0)),
            clean_int_for_sheet(vals.get("shake", 0)),
            clean_int_for_sheet(vals.get("milk", 0)),
            clean_int_for_sheet(vals.get("total", 0)),
        ])

    final_values = [header] + kept + new_rows

    # Auditoria rápida de tipo: colunas D:H precisam chegar como int, não string.
    numeric_type_errors = []
    for idx, row in enumerate(final_values[1:], start=2):
        for col_idx in range(3, 8):
            if not isinstance(row[col_idx], int):
                numeric_type_errors.append((idx, col_idx + 1, row[col_idx], type(row[col_idx]).__name__))
    if numeric_type_errors:
        print(f"  ⚠️ Numeric type warning before Sheets update: {numeric_type_errors[:10]}")

    ws_op.clear()
    ws_op.update("A1", final_values, value_input_option="RAW")

    print(f"  → {store_key} operadores: {len(new_rows)} rows written to '{SHEET_TAB_OPERADOR}' for {month_key}")


def parse_xls(file_path: str) -> dict:
    totals = {"shake": 0, "chantilly": 0, "agua": 0, "milk": 0, "canecake": 0}

    try:
        wb = open_workbook_smart(file_path)
        ws = wb.sheets()[0]

        # Relatório esperado:
        # Operador | Produto | Quantidade (às vezes com colunas extras)
        # Vamos localizar colunas por cabeçalho quando possível.
        header_row = None
        col_produto = None
        col_quantidade = None

        for r in range(min(10, ws.nrows)):
            row_vals = [str(ws.cell_value(r, c)).strip().lower() for c in range(ws.ncols)]
            for c, val in enumerate(row_vals):
                if "produto" in val:
                    col_produto = c
                if "quantidade" in val or "qtd" in val:
                    col_quantidade = c
            if col_produto is not None and col_quantidade is not None:
                header_row = r
                break

        # Fallback baseado na versão original: produto col 2, quantidade col 3.
        if col_produto is None:
            col_produto = 2
        if col_quantidade is None:
            col_quantidade = 3
        start_row = (header_row + 1) if header_row is not None else 1

        for r in range(start_row, ws.nrows):
            produto = str(ws.cell_value(r, col_produto)).strip()
            if not produto:
                continue

            raw_qty = ws.cell_value(r, col_quantidade)
            try:
                qty = float(raw_qty or 0)
            except Exception:
                qty = float(str(raw_qty).replace(".", "").replace(",", ".") or 0)

            cat = classify(produto)
            if cat:
                totals[cat] += qty

    except Exception as e:
        print(f"  ⚠️  Error parsing {file_path}: {e}")

    return {k: int(v) for k, v in totals.items()}


# ── PROCESSAMENTO DE UMA LOJA ─────────────────────────────────────────────────
def process_store(page, store, tmpdir, ws_gsheet, ws_op, ws_tm,
                  hist_days, hist_data_rows, existing_hist_dates,
                  cliente=None, presentes_banco=None, presentes_atendimentos=None,
                  presentes_operadores=None, presentes_valor_produto=None):
    """
    Processa uma loja já com browser/página abertos:
      1. login + seleção de loja
      2. metas do mês (realizado) + operadores
      3. histórico diário D-1..D-7 (idempotente: pula datas já gravadas)
      3b. atendimentos por operador dos dias que faltam no banco (só banco)
      4. ticket médio mensal

    Levanta exceção se o essencial (login/seleção/metas do mês) falhar,
    para acionar o retry. Falhas isoladas de dias do histórico não
    abortam a loja — ficam pendentes para a próxima execução.
    """
    login(page)
    select_store(page, store["bip_name"])

    # ── Metas do mês (acumulado) — sempre recoletado ──
    file_path = download_xls(page, store, tmpdir)
    if not file_path or not os.path.exists(file_path):
        raise Exception("No XLS file downloaded.")

    totals, operators = parse_xls_by_operator(file_path, store["key"])
    print(f"  Totals: {totals}")
    print(f"  Operators parsed: {len(operators)}")

    update_realizado(ws_gsheet, store["key"], totals)
    update_operadores(ws_op, store["key"], operators)

    # ── Histórico diário: coleta só as datas ainda ausentes ──
    # Escrita dupla (banco_coleta.py): um dia que já está na planilha mas
    # falta no banco também é baixado — só para o banco, limitado por loja
    # para não estourar o tempo do workflow. Sem COLETA_TOKEN, nada muda.
    hist_pending = 0
    backfill_banco = cliente.backfill_max_por_loja if cliente else 0
    for hist_date in hist_days:
        ja_na_planilha = (store["key"], hist_date) in existing_hist_dates
        falta_no_banco = (
            presentes_banco is not None
            and (chave_no_banco(store["key"]), hist_date) not in presentes_banco
        )
        if ja_na_planilha and not (falta_no_banco and backfill_banco > 0):
            print(f"  ↷ {store['key']} {hist_date} já existe")
            continue
        if ja_na_planilha:
            backfill_banco -= 1
            print(f"  ↻ {store['key']} {hist_date} já está na planilha; falta no banco")
        hd, hm, hy = hist_date.split("/")
        day_start = f"{hd}/{hm}/{hy} 00:00:00"
        day_end   = f"{hd}/{hm}/{hy} 23:59:59"
        print(f"  📅 Baixando histórico {store['key']} {hist_date}...")
        try:
            hist_file = download_xls_daterange(
                page, store, tmpdir, day_start, day_end, suffix=f"_hist_{hd}{hm}"
            )
            hist_linhas: list[dict] = []
            if hist_file and os.path.exists(hist_file):
                _, hist_ops = parse_xls_by_operator(hist_file, linhas=hist_linhas)
                hist_totals = {
                    cat: sum(op.get(cat, 0) for op in hist_ops.values())
                    for cat in ["shake", "chantilly", "agua", "milk", "canecake"]
                }
                if not ja_na_planilha:
                    add_hist_row(hist_data_rows, existing_hist_dates,
                                 store["key"], hist_date, hist_totals)
            else:
                # Sem vendas nesse dia — grava zeros para não retentar
                hist_ops = {}
                if not ja_na_planilha:
                    add_hist_row(hist_data_rows, existing_hist_dates,
                                 store["key"], hist_date,
                                 {"shake": 0, "chantilly": 0, "agua": 0, "milk": 0, "canecake": 0})
            if cliente is not None:
                cliente.enviar_vendas(store["key"], hist_date, hist_ops, hist_linhas)
        except Exception as he:
            if ja_na_planilha:
                # Dia buscado só para o banco: a planilha já está completa, então
                # não é pendência e não deixa o workflow vermelho.
                print(f"  ⚠️ [banco] {hist_date} não recoletado: {he} — tenta de novo amanhã")
            else:
                hist_pending += 1
                print(f"  ⚠️ Histórico {hist_date} falhou: {he}")

    # ── Uso do Totem (só banco): clientes da loja e do Totem por dia ──
    # Nunca derruba a loja nem a planilha: falha vira aviso e os dias ficam
    # para a próxima execução (o banco diz o que já tem).
    if cliente is not None and presentes_atendimentos is not None:
        faltando = [d for d in hist_days
                    if (chave_no_banco(store["key"]), d) not in presentes_atendimentos]
        if faltando:
            try:
                coletar_totem(page, store, cliente, faltando)
            except Exception as ae:
                print(f"  ⚠️ [banco] Totem {store['key']} {faltando} não coletado: {ae}")
                save_debug(page, f"totem_{store['key']}")

    # ── Receita e clientes por operador (só banco) ──
    # Como o Totem: falha vira aviso, a loja e a planilha seguem.
    com_valor_produto: list[str] = []
    if cliente is not None and presentes_operadores is not None:
        faltando = [d for d in hist_days
                    if (chave_no_banco(store["key"]), d) not in presentes_operadores]
        if faltando:
            try:
                com_valor_produto = coletar_operadores(page, store, cliente, faltando, tmpdir)
            except Exception as oe:
                print(f"  ⚠️ [banco] operadores {store['key']} {faltando} não coletado: {oe}")
                save_debug(page, f"operadores_{store['key']}")

    # ── Valor por produto (só banco): venda a preço simbólico / voucher ──
    # O dia novo já foi junto com os operadores (mesmo arquivo). Aqui entram
    # os dias que têm operadores e ainda não têm o valor por produto.
    if cliente is not None and presentes_valor_produto is not None:
        faltando = [d for d in hist_days
                    if (chave_no_banco(store["key"]), d) not in presentes_valor_produto
                    and d not in com_valor_produto]
        if faltando:
            try:
                coletar_valor_produto(page, store, cliente, faltando, tmpdir)
            except Exception as ve:
                print(f"  ⚠️ [banco] valor por produto {store['key']} {faltando} não coletado: {ve}")
                save_debug(page, f"valor_produto_{store['key']}")

    # ── Ticket Médio mensal ──
    tm_file_path = download_tm_xls(page, store, tmpdir)
    tm_value = parse_ticket_medio_xls(tm_file_path)
    print(f"  Ticket Médio Realizado: {tm_value:.2f}")
    update_ticket_medio(ws_tm, store["key"], tm_value)

    return hist_pending


# ── MAIN ──────────────────────────────────────────────────────────────────────
def main():
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s [%(name)s] %(message)s",
    )
    iniciado_em = br_now().isoformat()
    print(f"=== BIP360 Scraper — {br_now().strftime('%d/%m/%Y %H:%M')} BRT ===")
    cliente = ClienteColeta.do_ambiente()

    ws_gsheet = get_sheet()
    ws_tm = get_sheet_tm()
    ws_op = get_sheet_operador()
    ws_hist = get_sheet_hist()
    report_month, report_year = get_report_month_info()
    start_date_dbg, end_date_dbg = get_report_date_strings(include_seconds=True)
    print(f"Google Sheets connected. Report month: {MESES_PT[report_month]}-{report_year}")
    print(f"Report period D-1 (BRT): {start_date_dbg} → {end_date_dbg}")

    # Load entire historico into memory — single API read
    hist_header, hist_data_rows, existing_hist_dates = load_hist_data(ws_hist)
    print(f"Histórico: {len(hist_data_rows)} linhas existentes, {len(existing_hist_dates)} combinações loja+data")

    # Build list of last 7 days (D-1 to D-7) in DD/MM/YYYY
    from datetime import timedelta
    now_brt = br_now()
    hist_days = [(now_brt - timedelta(days=i)).strftime("%d/%m/%Y") for i in range(1, 8)]
    print(f"Dias a verificar: {hist_days}")
    presentes_banco = cliente.dias_presentes("vendas", hist_days) if cliente else None
    presentes_atendimentos = cliente.dias_presentes("atendimentos", hist_days) if cliente else None
    presentes_operadores = cliente.dias_presentes("operadores", hist_days) if cliente else None
    presentes_valor_produto = cliente.dias_presentes("valor_produto", hist_days) if cliente else None

    ok_stores = []
    failed_stores = []          # lojas cujo essencial falhou mesmo após retry
    hist_pending_total = 0

    with tempfile.TemporaryDirectory() as tmpdir:
        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True)

            for store in LOJAS:
                _, _, fim_relatorio = get_report_period()
                if not loja_aberta_em(store, fim_relatorio.strftime("%d/%m/%Y")):
                    print(f"\n--- {store['key'].upper()} : ainda não abriu; fora da coleta ---")
                    continue
                print(f"\n--- {store['key'].upper()} : {store['bip_name']} ---")
                dias_da_loja = [d for d in hist_days if loja_aberta_em(store, d)]

                store_done = False
                last_error = None

                for attempt in (1, 2):
                    if attempt == 2:
                        print(f"  ↻ Retry (sessão nova) para {store['key']}...")

                    context = None
                    page = None
                    try:
                        context = browser.new_context(
                            accept_downloads=True,
                            viewport={"width": 1600, "height": 1000},
                        )
                        page = context.new_page()
                        page.set_default_timeout(30000)

                        hist_pending = process_store(
                            page, store, tmpdir, ws_gsheet, ws_op, ws_tm,
                            dias_da_loja, hist_data_rows, existing_hist_dates,
                            cliente, presentes_banco, presentes_atendimentos,
                            presentes_operadores, presentes_valor_produto,
                        )
                        hist_pending_total += hist_pending
                        ok_stores.append(store["key"])
                        store_done = True

                    except PlaywrightTimeout as e:
                        last_error = f"Timeout: {e}"
                        print(f"  ⚠️  Timeout for {store['key']}: {e}")
                        if page:
                            save_debug(page, f"timeout_{store['key']}_try{attempt}")
                    except Exception as e:
                        last_error = str(e)
                        print(f"  ⚠️  Error for {store['key']}: {e}")
                        if page:
                            save_debug(page, f"error_{store['key']}_try{attempt}")
                    finally:
                        if context:
                            context.close()

                    if store_done:
                        break

                if (not store_done and str(last_error or "").startswith(("Could not click store", "Could not select store"))
                        and loja_nova_em_tolerancia(store)):
                    print(f"  ⚠️ [loja nova] {store['key']} ainda não aparece no BIP360; "
                          f"aviso só até {DIAS_TOLERANCIA_LOJA_NOVA} dia(s) após a abertura.")
                elif not store_done:
                    failed_stores.append((store["key"], last_error))

            browser.close()

    # Persist all historico changes in one batch write (prune + save)
    save_error = None
    try:
        save_hist_data(ws_hist, hist_header, hist_data_rows)
    except Exception as pe:
        save_error = str(pe)
        print(f"  ⚠️ Save historico falhou: {pe}")

    # ── Resumo ──
    print(f"\n=== Done! Lojas OK: {len(ok_stores)}/{len(LOJAS)} "
          f"| Lojas com falha: {len(failed_stores)} "
          f"| Dias de histórico pendentes: {hist_pending_total} ===")
    for key, err in failed_stores:
        print(f"  ✗ LOJA PENDENTE: {key} ({err})")

    if cliente is not None:
        status = "sucesso" if not (failed_stores or save_error or hist_pending_total) else (
            "parcial" if ok_stores else "falha")
        cliente.registrar_execucao(
            "metas", iniciado_em, status, len(ok_stores), len(failed_stores),
            [{"loja": key, "motivo": str(err)[:200]} for key, err in failed_stores],
            f"histórico pendente: {hist_pending_total}; erro ao salvar: {save_error or 'nenhum'}",
        )

    # Exit code: qualquer loja essencial falha, histórico pendente ou erro de
    # escrita deixa o workflow vermelho para o watchdog reprocessar.
    if failed_stores or save_error or hist_pending_total:
        raise RuntimeError(
            f"{len(failed_stores)} loja(s) sem dados, "
            f"{hist_pending_total} dia(s) de histórico pendente(s)"
            f"{', erro ao salvar histórico' if save_error else ''}. "
            f"O watchdog irá reprocessar."
        )


if __name__ == "__main__":
    main()
